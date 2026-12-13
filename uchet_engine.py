# -*- coding: utf-8 -*-
"""
Модуль 26: uchet_engine.py (Версия 1.0)
Движок складского учёта материалов ERP (MySQL `CCALC`):
  - Базовое ядро учёта (замена УЧЕТ.mdb):
      * `ACC_WAREHOUSES`      — склады (длинномер, штучка, обрезки, алюминий, сторонние);
      * `ACC_LOCATIONS`       — ячейки адресного хранения (с штрих-кодами под ТСД);
      * `ACC_COUNTERPARTIES`  — поставщики и контрагенты (с ext_1c_guid);
      * `ACC_DOCS`            — шапки накладных (приход, цех/сводная, на сторону, инв, перемещение);
      * `ACC_DOC_ITEMS`       — строки накладных (MATART, qty, price, vat_coef, price_vat, line_sum, location_id);
      * `ACC_INVENTORY_CUTOFF`— точки отсчёта инвентаризации (аналог `даты инвентар`).
  - Заложенная инфраструктура развития:
      * `ACC_REMNANTS`        — склад деловых обрезков длинномера (под интеграцию с «Раскроем» и ТСД);
      * `ACC_DOC_FILES`       — привязка сканов бумажных накладных (архив в ERP_SCANS/YYYY/MM + SHA-256);
      * `SUPPLIER_NOM_MAP`    — словарь соответствий артикулов поставщиков / 1С → CCALC.NOM;
      * `ACC_TSD_TASKS`       — очередь заданий для терминалов сбора данных (ТСД).
  - Одноразовая/повторная миграция истории за 2026 год (с 01.01.2026) напрямую из `УЧЕТ.mdb`
    или из Excel-выгрузок (`даты инвентар.xlsx`, `ПРИХОД накладные.xlsx`, `ПРИХОД.xlsx`).
  - Оборотная ведомость остатков («Начало / Приход / Расход / Остаток» в кол-ве и рублях),
    отчёт движения по артикулу («Что и когда»), проверка наличия по Сводной (`stage_2 = 1`)
    и списание сводной в цех одной накладной `9-<№> / 0` (`stage_3 = 1`).
"""

import hashlib
import os
import re
import shutil
from datetime import date, datetime
from pathlib import Path

import config_db
from config_db import (
    SRC_DB,
    connect_db,
    parse_db_date,
    format_date_obj,
    is_non_zero_flag,
    clean_str,
)
from sync_bus import (
    bump_sync_state,
    acquire_named_lock,
    release_named_lock,
    get_current_user_name,
)

UCHET_DOC_LOCK = "erp_uchet_doc_lock"
UCHET_IMPORT_LOCK = "erp_uchet_import_lock"

# Типы документов и их русские подписи
DOC_TYPE_META = [
    ("IN",       "приход",     "Приход от поставщика",  +1),
    ("OUT_SHOP", "цех",        "Списание в цех",        -1),
    ("OUT_EXT",  "на сторону", "Отгрузка на сторону",   -1),
    ("INV",      "инв",        "Инвентаризация",        +1),
    ("ALUM_IN",  "алюм склад", "Алюминий (склад)",      +1),
    ("ALUM_OUT", "алюм цех",   "Алюминий (цех)",        -1),
    ("MOVE",     "перемещ",    "Перемещение",            0),
    ("ADJ",      "корр",       "Корректировка остатка",  0),
]

DOC_TYPE_TO_VID = {code: vid for code, vid, _lbl, _sgn in DOC_TYPE_META}
DOC_TYPE_TO_LABEL = {code: lbl for code, _vid, lbl, _sgn in DOC_TYPE_META}
DOC_TYPE_SIGN = {code: sgn for code, _vid, _lbl, sgn in DOC_TYPE_META}
VID_TO_DOC_TYPE = {vid.lower(): code for code, vid, _lbl, _sgn in DOC_TYPE_META}

DEFAULT_WAREHOUSES = [
    ("LONG",     "Склад длинномера",          "LONG"),
    ("PIECE",    "Склад штучного материала",  "PIECE"),
    ("REMNANT",  "Склад обрезков длинномера", "REMNANT"),
    ("ALUM",     "Склад алюминия",            "ALUM"),
    ("EXTERNAL", "Сторонние / Ламинация",     "EXTERNAL"),
]

REMNANT_STATUS_LABELS = {
    "AVAILABLE": "Доступен",
    "RESERVED":  "В резерве",
    "USED":      "Использован",
    "SCRAPPED":  "Списан в отход",
}

_SCHEMA_ENSURED = False


# ================= ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ =================
def _to_float(val, default=0.0):
    if val is None:
        return default
    try:
        s = str(val).replace("\xa0", "").replace(" ", "").replace(",", ".").strip()
        if not s or s.lower() in ("none", "nan", "\\n"):
            return default
        return float(s)
    except (ValueError, TypeError):
        return default


def _norm_spaces(text):
    return re.sub(r"\s+", " ", clean_str(text).lower()).strip()


def _is_dlinnomer_edizm(edizm):
    e = _norm_spaces(edizm).replace(" ", "")
    if not e:
        return False
    tokens = ("м/п", "м.п", "мп", "м.кв", "м/кв", "мкв", "м²", "м2", "кв.м", "квм")
    if any(t in e for t in tokens):
        return True
    return e in ("м", "м.")


def _find_col(cols, exact_candidates, substr_candidates=()):
    cmap = {c.strip().lower(): c for c in cols}
    for cand in exact_candidates:
        if cand.lower() in cmap:
            return cmap[cand.lower()]
    for c in cols:
        cl = c.strip().lower()
        if any(sub.lower() in cl for sub in substr_candidates):
            return c
    return None


def get_scans_root_dir() -> Path:
    """Возвращает каталог хранения сканов накладных (сетевая папка или локальная папка проекта)."""
    custom = getattr(config_db, "SCANS_DIR", None)
    if custom:
        return Path(custom)
    acc_dir = Path(config_db.ACCESS_DIR)
    if acc_dir.exists():
        return acc_dir / "ERP_SCANS"
    return Path(config_db.get_app_path("ERP_SCANS"))


def classify_legacy_vid(vid_raw: str, comment_raw: str = "", doc_key: str = "") -> str:
    """Преобразует поле `вид` из Access (`*ПРИХОД накладные`) в нормализованный `doc_type`."""
    v = _norm_spaces(vid_raw)
    c = _norm_spaces(comment_raw)
    k = clean_str(doc_key)

    if v in VID_TO_DOC_TYPE:
        return VID_TO_DOC_TYPE[v]
    if "инв" in v or "остатки на" in c or "срез" in c:
        return "INV"
    if "алюм" in v and "цех" in v:
        return "ALUM_OUT"
    if "алюм" in v:
        return "ALUM_IN"
    if "сторон" in v or "ламинац" in c:
        return "OUT_EXT"
    if "цех" in v or re.match(r"^9-\d+\s*/\s*0$", k):
        return "OUT_SHOP"
    if "перемещ" in v:
        return "MOVE"
    if "корр" in v:
        return "ADJ"
    return "IN"


def parse_svod_num_from_key(doc_key: str):
    """Извлекает номер сводной из ключа вида `9-1584 / 0` или `9-1584/0` (возвращает int или None)."""
    s = clean_str(doc_key)
    m = re.match(r"^9-(\d+)\s*/\s*0$", s)
    if m:
        n = int(m.group(1))
        return n if n > 0 else None
    return None


def _parse_time_str(val) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M:%S")
    s = clean_str(val)
    if not s:
        return ""
    m = re.search(r"(\d{1,2}:\d{2}(?::\d{2})?)", s)
    if m:
        parts = m.group(1).split(":")
        if len(parts) == 2:
            return f"{int(parts[0]):02d}:{int(parts[1]):02d}:00"
        return f"{int(parts[0]):02d}:{int(parts[1]):02d}:{int(parts[2]):02d}"
    return s[:16]


def _make_new_doc_key(dt_now=None) -> str:
    now = dt_now or datetime.now()
    return now.strftime("%d.%m.%Y %H:%M:%S")


# ================= DDL И ИНИЦИАЛИЗАЦИЯ СХЕМЫ БД =================
def ensure_uchet_schema(conn=None, force: bool = False):
    """Создаёт все таблицы модуля «Учет» (базовые + развитие: WMS, обрезки, сканы, 1С, ТСД)."""
    global _SCHEMA_ENSURED
    if _SCHEMA_ENSURED and not force:
        return

    own = conn is None
    if own:
        conn = connect_db(SRC_DB)
    try:
        with conn.cursor(buffered=True) as cur:
            # 1. Склады
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_WAREHOUSES` (
                    `id` INT AUTO_INCREMENT PRIMARY KEY,
                    `code` VARCHAR(32) NOT NULL,
                    `name` VARCHAR(120) NOT NULL,
                    `wh_type` VARCHAR(24) NOT NULL DEFAULT 'PIECE',
                    `is_active` TINYINT(1) NOT NULL DEFAULT 1,
                    UNIQUE KEY `uq_acc_wh_code` (`code`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 2. Адресные ячейки хранения (под WMS и ТСД)
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_LOCATIONS` (
                    `id` INT AUTO_INCREMENT PRIMARY KEY,
                    `warehouse_id` INT NOT NULL,
                    `loc_code` VARCHAR(64) NOT NULL,
                    `zone` VARCHAR(32) DEFAULT '',
                    `rack` VARCHAR(32) DEFAULT '',
                    `shelf` VARCHAR(32) DEFAULT '',
                    `cell` VARCHAR(32) DEFAULT '',
                    `barcode` VARCHAR(64) DEFAULT '',
                    `is_default` TINYINT(1) NOT NULL DEFAULT 0,
                    `is_active` TINYINT(1) NOT NULL DEFAULT 1,
                    `comment` VARCHAR(255) DEFAULT '',
                    UNIQUE KEY `uq_acc_loc_code` (`warehouse_id`, `loc_code`),
                    KEY `idx_acc_loc_barcode` (`barcode`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 3. Контрагенты / поставщики (с привязкой к 1С)
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_COUNTERPARTIES` (
                    `id` INT AUTO_INCREMENT PRIMARY KEY,
                    `name` VARCHAR(160) NOT NULL,
                    `inn` VARCHAR(20) DEFAULT '',
                    `kpp` VARCHAR(20) DEFAULT '',
                    `ext_1c_guid` VARCHAR(64) DEFAULT '',
                    `is_supplier` TINYINT(1) NOT NULL DEFAULT 1,
                    `comment` VARCHAR(255) DEFAULT '',
                    UNIQUE KEY `uq_acc_cp_name` (`name`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 4. Шапки документов (замена *ПРИХОД накладные)
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_DOCS` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `legacy_doc_key` VARCHAR(100) DEFAULT NULL,
                    `doc_type` VARCHAR(24) NOT NULL DEFAULT 'IN',
                    `legacy_vid` VARCHAR(48) DEFAULT '',
                    `doc_num` VARCHAR(100) NOT NULL DEFAULT '',
                    `doc_date` DATE NOT NULL,
                    `doc_time` VARCHAR(16) DEFAULT '',
                    `is_posted` TINYINT(1) NOT NULL DEFAULT 1,
                    `svod_num` INT DEFAULT NULL,
                    `warehouse_id` INT DEFAULT NULL,
                    `target_warehouse_id` INT DEFAULT NULL,
                    `counterparty_id` INT DEFAULT NULL,
                    `supplier_name` VARCHAR(160) DEFAULT '',
                    `comment` VARCHAR(500) DEFAULT '',
                    `source_type` VARCHAR(24) NOT NULL DEFAULT 'MANUAL',
                    `ext_1c_guid` VARCHAR(64) DEFAULT '',
                    `sync_1c_status` VARCHAR(24) DEFAULT '',
                    `sync_1c_at` DATETIME DEFAULT NULL,
                    `created_by` VARCHAR(64) DEFAULT '',
                    `updated_by` VARCHAR(64) DEFAULT '',
                    `created_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    `updated_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    UNIQUE KEY `uq_acc_docs_legacy_key` (`legacy_doc_key`),
                    KEY `idx_acc_docs_date_post` (`doc_date`, `is_posted`),
                    KEY `idx_acc_docs_type` (`doc_type`),
                    KEY `idx_acc_docs_svod` (`svod_num`),
                    KEY `idx_acc_docs_supplier` (`supplier_name`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 5. Строки документов (замена *ПРИХОД)
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_DOC_ITEMS` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `doc_id` BIGINT NOT NULL,
                    `line_no` INT NOT NULL DEFAULT 1,
                    `legacy_row_num` BIGINT DEFAULT NULL,
                    `matart` VARCHAR(150) NOT NULL,
                    `qty` DECIMAL(18,5) NOT NULL DEFAULT 0.00000,
                    `edizm` VARCHAR(30) DEFAULT '',
                    `price` DECIMAL(18,4) NOT NULL DEFAULT 0.0000,
                    `vat_coef` DECIMAL(8,4) NOT NULL DEFAULT 1.0000,
                    `price_vat` DECIMAL(18,4) NOT NULL DEFAULT 0.0000,
                    `line_sum` DECIMAL(18,2) NOT NULL DEFAULT 0.00,
                    `currency` VARCHAR(20) NOT NULL DEFAULT 'руб.',
                    `item_vid` VARCHAR(48) DEFAULT '',
                    `location_id` INT DEFAULT NULL,
                    `target_location_id` INT DEFAULT NULL,
                    `supplier_art` VARCHAR(150) DEFAULT '',
                    `supplier_name` VARCHAR(300) DEFAULT '',
                    `qty_doc` DECIMAL(18,5) DEFAULT NULL,
                    `coef` DECIMAL(12,4) NOT NULL DEFAULT 1.0000,
                    `lot_code` VARCHAR(64) DEFAULT '',
                    `remnant_id` BIGINT DEFAULT NULL,
                    KEY `idx_acc_items_doc` (`doc_id`),
                    KEY `idx_acc_items_matart` (`matart`),
                    KEY `idx_acc_items_loc` (`location_id`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 6. Точка отсчёта инвентаризации (замена `даты инвентар`)
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_INVENTORY_CUTOFF` (
                    `id` INT AUTO_INCREMENT PRIMARY KEY,
                    `warehouse_id` INT DEFAULT NULL,
                    `cutoff_date` DATE NOT NULL,
                    `inv_doc_id` BIGINT DEFAULT NULL,
                    `legacy_inv_key` VARCHAR(100) DEFAULT '',
                    `is_active` TINYINT(1) NOT NULL DEFAULT 1,
                    `comment` VARCHAR(255) DEFAULT '',
                    `created_by` VARCHAR(64) DEFAULT '',
                    `created_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    KEY `idx_acc_inv_active` (`is_active`, `cutoff_date`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 7. Склад деловых обрезков длинномера (под «Раскрой» и ТСД)
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_REMNANTS` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `barcode` VARCHAR(64) NOT NULL,
                    `matart` VARCHAR(150) NOT NULL,
                    `matname` VARCHAR(300) DEFAULT '',
                    `matcolor` VARCHAR(120) DEFAULT '',
                    `profiltype` INT DEFAULT NULL,
                    `length_mm` DOUBLE NOT NULL DEFAULT 0,
                    `qty` INT NOT NULL DEFAULT 1,
                    `location_id` INT DEFAULT NULL,
                    `status` VARCHAR(20) NOT NULL DEFAULT 'AVAILABLE',
                    `created_raskroi_num` INT DEFAULT NULL,
                    `used_raskroi_num` INT DEFAULT NULL,
                    `comment` VARCHAR(255) DEFAULT '',
                    `created_by` VARCHAR(64) DEFAULT '',
                    `created_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    `used_at` DATETIME DEFAULT NULL,
                    UNIQUE KEY `uq_acc_rem_barcode` (`barcode`),
                    KEY `idx_acc_rem_lookup` (`status`, `matart`, `matcolor`, `length_mm`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 8. Прикреплённые сканы бумажных накладных
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_DOC_FILES` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `doc_id` BIGINT NOT NULL,
                    `rel_path` VARCHAR(400) NOT NULL,
                    `orig_name` VARCHAR(255) NOT NULL,
                    `file_size` BIGINT NOT NULL DEFAULT 0,
                    `page_count` INT NOT NULL DEFAULT 1,
                    `sha256` VARCHAR(64) DEFAULT '',
                    `ocr_status` VARCHAR(24) NOT NULL DEFAULT 'NONE',
                    `uploaded_by` VARCHAR(64) DEFAULT '',
                    `uploaded_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    KEY `idx_acc_files_doc` (`doc_id`),
                    KEY `idx_acc_files_sha` (`sha256`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 9. Словарь сопоставления артикулов поставщиков / 1С → CCALC.NOM
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`SUPPLIER_NOM_MAP` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `counterparty_id` INT DEFAULT NULL,
                    `supplier_name` VARCHAR(160) DEFAULT '',
                    `ext_code` VARCHAR(150) DEFAULT '',
                    `ext_name_norm` VARCHAR(300) DEFAULT '',
                    `nom_matart` VARCHAR(150) NOT NULL,
                    `coef_to_stock` DECIMAL(12,4) NOT NULL DEFAULT 1.0000,
                    `comment` VARCHAR(255) DEFAULT '',
                    `updated_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    KEY `idx_sup_map_code` (`ext_code`),
                    KEY `idx_sup_map_matart` (`nom_matart`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # 10. Очередь заданий для терминалов сбора данных (ТСД)
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ACC_TSD_TASKS` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `task_type` VARCHAR(32) NOT NULL,
                    `ref_doc_id` BIGINT DEFAULT NULL,
                    `svod_num` INT DEFAULT NULL,
                    `status` VARCHAR(24) NOT NULL DEFAULT 'NEW',
                    `assigned_to` VARCHAR(64) DEFAULT '',
                    `payload_json` TEXT DEFAULT NULL,
                    `created_by` VARCHAR(64) DEFAULT '',
                    `created_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    `updated_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    KEY `idx_tsd_status` (`status`, `task_type`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # Стартовые склады и ячейки по умолчанию
            cur.executemany(
                f"INSERT IGNORE INTO `{SRC_DB}`.`ACC_WAREHOUSES` (`code`, `name`, `wh_type`) VALUES (%s, %s, %s)",
                DEFAULT_WAREHOUSES,
            )
            cur.execute(f"SELECT `id`, `code` FROM `{SRC_DB}`.`ACC_WAREHOUSES`")
            wh_rows = cur.fetchall()
            for wh_id, wh_code in wh_rows:
                cur.execute(
                    f"""
                    INSERT IGNORE INTO `{SRC_DB}`.`ACC_LOCATIONS`
                        (`warehouse_id`, `loc_code`, `zone`, `barcode`, `is_default`, `comment`)
                    VALUES (%s, %s, %s, %s, 1, 'Ячейка по умолчанию (без адреса)')
                    """,
                    (wh_id, f"{wh_code}-BASE", wh_code, f"LOC:{wh_code}-BASE"),
                )

            # Гарантируем столбцы этапов в LIST1
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'LIST1'")
            if cur.fetchone():
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                ex_l1 = {r[0].lower() for r in cur.fetchall()}
                for cname, cdef in (("stage_2", "TINYINT(1) DEFAULT 0"), ("stage_3", "TINYINT(1) DEFAULT 0")):
                    if cname not in ex_l1:
                        try:
                            cur.execute(f"ALTER TABLE `{SRC_DB}`.`LIST1` ADD COLUMN `{cname}` {cdef}")
                        except Exception:
                            pass

        if own:
            conn.commit()
        _SCHEMA_ENSURED = True
    finally:
        if own and conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= СПРАВОЧНИКИ: СКЛАДЫ, ЯЧЕЙКИ, ПОСТАВЩИКИ, NOM =================
def fetch_warehouses(conn=None):
    own = conn is None
    if own:
        conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`ACC_WAREHOUSES` WHERE `is_active` = 1 ORDER BY `id` ASC")
            return cur.fetchall()
    finally:
        if own and conn:
            conn.close()


def fetch_locations(warehouse_id=None, conn=None):
    own = conn is None
    if own:
        conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            if warehouse_id is not None:
                cur.execute(
                    f"""
                    SELECT l.*, w.`code` AS wh_code, w.`name` AS wh_name
                    FROM `{SRC_DB}`.`ACC_LOCATIONS` l
                    JOIN `{SRC_DB}`.`ACC_WAREHOUSES` w ON w.`id` = l.`warehouse_id`
                    WHERE l.`is_active` = 1 AND l.`warehouse_id` = %s
                    ORDER BY l.`is_default` DESC, l.`loc_code` ASC
                    """,
                    (int(warehouse_id),),
                )
            else:
                cur.execute(f"""
                    SELECT l.*, w.`code` AS wh_code, w.`name` AS wh_name
                    FROM `{SRC_DB}`.`ACC_LOCATIONS` l
                    JOIN `{SRC_DB}`.`ACC_WAREHOUSES` w ON w.`id` = l.`warehouse_id`
                    WHERE l.`is_active` = 1
                    ORDER BY w.`id` ASC, l.`is_default` DESC, l.`loc_code` ASC
                """)
            return cur.fetchall()
    finally:
        if own and conn:
            conn.close()


def add_location(warehouse_id: int, loc_code: str, zone: str = "", rack: str = "",
                 shelf: str = "", cell: str = "", comment: str = ""):
    code = clean_str(loc_code).upper()
    if not code:
        raise ValueError("Укажите код ячейки (например, ДЛ-А01-П2).")
    barcode = f"LOC:{code}"
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor() as cur:
            cur.execute(
                f"""
                INSERT INTO `{SRC_DB}`.`ACC_LOCATIONS`
                    (`warehouse_id`, `loc_code`, `zone`, `rack`, `shelf`, `cell`, `barcode`, `is_default`, `comment`)
                VALUES (%s, %s, %s, %s, %s, %s, %s, 0, %s)
                ON DUPLICATE KEY UPDATE
                    `zone` = VALUES(`zone`), `rack` = VALUES(`rack`),
                    `shelf` = VALUES(`shelf`), `cell` = VALUES(`cell`),
                    `comment` = VALUES(`comment`), `is_active` = 1
                """,
                (int(warehouse_id), code, clean_str(zone), clean_str(rack),
                 clean_str(shelf), clean_str(cell), barcode, clean_str(comment)),
            )
        bump_sync_state(["UCHET"], note=f"Ячейка {code}", conn=conn)
        conn.commit()
    finally:
        conn.close()


def fetch_counterparties(conn=None):
    own = conn is None
    if own:
        conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`ACC_COUNTERPARTIES` ORDER BY `name` ASC")
            return cur.fetchall()
    finally:
        if own and conn:
            conn.close()


def _ensure_counterparty_id(cur, supplier_name: str):
    sname = clean_str(supplier_name)[:160]
    if not sname:
        return None
    cur.execute(f"SELECT `id` FROM `{SRC_DB}`.`ACC_COUNTERPARTIES` WHERE `name` = %s", (sname,))
    row = cur.fetchone()
    if row:
        return int(row[0] if not isinstance(row, dict) else row["id"])
    cur.execute(
        f"INSERT INTO `{SRC_DB}`.`ACC_COUNTERPARTIES` (`name`, `is_supplier`) VALUES (%s, 1)",
        (sname,),
    )
    return int(cur.lastrowid)


def fetch_nom_catalog(search_text="", only_star=False, conn=None):
    """Загружает справочник номенклатуры CCALC.NOM (с ценой, цветом, е.и., артикулом 1С)."""
    own = conn is None
    if own:
        conn = connect_db(SRC_DB)
    try:
        with conn.cursor(buffered=True) as cur_m:
            cur_m.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`NOM`")
            ncols = [r[0] for r in cur_m.fetchall()]

        c_art = _find_col(ncols, ["MATART"], ["matart"]) or "MATART"
        c_name = _find_col(ncols, ["MATNAME"], ["matname"]) or "MATNAME"
        c_ei = _find_col(ncols, ["е_и", "EDIZM", "ед_изм"], ["е_и", "edizm"])
        c_col = _find_col(ncols, ["цвет", "MATCOLOR", "COLOR"], ["цвет", "color"])
        c_art1c = _find_col(ncols, ["Артикул", "ART_1C"], ["артикул"])
        c_cena2 = _find_col(ncols, ["CENA2", "цена2", "CENA", "цена"], ["cena2", "cena", "цен"])
        c_bar = _find_col(ncols, ["BAR", "BARCODE"], ["bar"])

        s_ei = f"MAX(NULLIF(TRIM(`{c_ei}`), ''))" if c_ei else "''"
        s_col = f"MAX(NULLIF(TRIM(`{c_col}`), ''))" if c_col else "''"
        s_a1c = f"MAX(NULLIF(TRIM(`{c_art1c}`), ''))" if c_art1c else "''"
        s_c2 = f"MAX(COALESCE(`{c_cena2}`, 0))" if c_cena2 else "0"
        s_bar = f"MAX(NULLIF(TRIM(CAST(`{c_bar}` AS CHAR)), ''))" if c_bar else "''"

        where = [f"`{c_art}` IS NOT NULL AND TRIM(`{c_art}`) != ''"]
        params = []
        if only_star:
            where.append(f"LEFT(LTRIM(COALESCE(`{c_name}`, '')), 1) = '*'")
        q = clean_str(search_text).lower()
        if q:
            conds = [
                f"LOWER(COALESCE(`{c_art}`, '')) LIKE %s",
                f"LOWER(COALESCE(`{c_name}`, '')) LIKE %s",
            ]
            params.extend([f"%{q}%", f"%{q}%"])
            if c_art1c:
                conds.append(f"LOWER(COALESCE(`{c_art1c}`, '')) LIKE %s")
                params.append(f"%{q}%")
            where.append("(" + " OR ".join(conds) + ")")

        sql = f"""
            SELECT
                TRIM(`{c_art}`) AS matart,
                MAX(NULLIF(TRIM(`{c_name}`), '')) AS matname,
                {s_ei} AS edizm,
                {s_col} AS matcolor,
                {s_a1c} AS art_1c,
                {s_c2} AS cena2,
                {s_bar} AS bar_code
            FROM `{SRC_DB}`.`NOM`
            WHERE {' AND '.join(where)}
            GROUP BY TRIM(`{c_art}`)
            ORDER BY matname ASC, matart ASC
        """
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(sql, tuple(params))
            out = []
            for r in cur.fetchall():
                art = clean_str(r.get("matart"))
                if not art:
                    continue
                ei = clean_str(r.get("edizm"))
                out.append({
                    "matart": art,
                    "matname": clean_str(r.get("matname")) or art,
                    "edizm": ei,
                    "matcolor": clean_str(r.get("matcolor")),
                    "art_1c": clean_str(r.get("art_1c")),
                    "cena2": _to_float(r.get("cena2"), 0.0),
                    "bar_code": clean_str(r.get("bar_code")),
                    "group": "DLINNOMER" if _is_dlinnomer_edizm(ei) else "SHTUCHKA",
                })
            return out
    finally:
        if own and conn:
            conn.close()


# ================= ТОЧКА ОТСЧЁТА ИНВЕНТАРИЗАЦИИ (`даты инвентар`) =================
def get_active_inventory_cutoff(conn=None):
    """Возвращает активную точку отсчёта инвентаризации или None."""
    own = conn is None
    if own:
        conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"""
                SELECT c.*, d.`doc_num`, d.`legacy_doc_key`, d.`doc_date` AS inv_doc_date, d.`comment` AS inv_comment
                FROM `{SRC_DB}`.`ACC_INVENTORY_CUTOFF` c
                LEFT JOIN `{SRC_DB}`.`ACC_DOCS` d ON d.`id` = c.`inv_doc_id`
                WHERE c.`is_active` = 1
                ORDER BY c.`id` DESC
                LIMIT 1
            """)
            return cur.fetchone()
    finally:
        if own and conn:
            conn.close()


def set_inventory_cutoff(cutoff_date, inv_doc_id=None, comment=""):
    dt = parse_db_date(cutoff_date)
    if dt is None:
        raise ValueError("Некорректная дата начала отсчёта инвентаризации.")
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(buffered=True) as cur:
            legacy_key = ""
            if inv_doc_id is not None:
                cur.execute(
                    f"SELECT `legacy_doc_key`, `doc_num` FROM `{SRC_DB}`.`ACC_DOCS` WHERE `id` = %s",
                    (int(inv_doc_id),),
                )
                row = cur.fetchone()
                if row:
                    legacy_key = clean_str(row[0]) or clean_str(row[1])
            cur.execute(f"UPDATE `{SRC_DB}`.`ACC_INVENTORY_CUTOFF` SET `is_active` = 0 WHERE `is_active` = 1")
            cur.execute(
                f"""
                INSERT INTO `{SRC_DB}`.`ACC_INVENTORY_CUTOFF`
                    (`cutoff_date`, `inv_doc_id`, `legacy_inv_key`, `is_active`, `comment`, `created_by`)
                VALUES (%s, %s, %s, 1, %s, %s)
                """,
                (dt, int(inv_doc_id) if inv_doc_id else None, legacy_key, clean_str(comment), get_current_user_name()),
            )
        bump_sync_state(["UCHET"], note=f"Точка инвентаризации: {format_date_obj(dt)}", conn=conn)
        conn.commit()
    finally:
        conn.close()


# ================= МИГРАЦИЯ ИСТОРИИ ЗА 2026 ГОД (УЧЕТ.mdb ИЛИ EXCEL) =================
def _open_access_conn(mdb_path: Path):
    import pyodbc
    drivers = [
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};",
        r"DRIVER={Microsoft Access Driver (*.mdb)};",
    ]
    last_err = None
    for driver in drivers:
        try:
            return pyodbc.connect(f"{driver}DBQ={mdb_path};", autocommit=True)
        except pyodbc.Error as e:
            last_err = e
    raise RuntimeError(f"Не удалось открыть {mdb_path.name} через ODBC Access: {last_err}")


def _find_access_table_name(acc_conn, candidates):
    cur = acc_conn.cursor()
    try:
        tables = [row.table_name for row in cur.tables(tableType="TABLE")]
    finally:
        cur.close()
    tmap = {t.strip().lower(): t for t in tables}
    for cand in candidates:
        if cand.lower() in tmap:
            return tmap[cand.lower()]
    for t in tables:
        tl = t.strip().lower().lstrip("*").strip()
        for cand in candidates:
            if tl == cand.lower().lstrip("*").strip():
                return t
    return None


def _import_uchet_records_to_mysql(inv_rows, hdr_rows, pos_rows, min_date=date(2026, 1, 1),
                                   overwrite_existing=False, progress_cb=None):
    """
    Общее ядро импорта записей (как из УЧЕТ.mdb, так и из Excel-выгрузок) в ACC_DOCS / ACC_DOC_ITEMS / ACC_INVENTORY_CUTOFF.
    Переносит документы за doc_date >= min_date (+ активную инвентаризацию из `даты инвентар`).
    """
    conn = connect_db(SRC_DB)
    conn.autocommit = False
    got_lock = False
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(buffered=True) as cur_l:
            got_lock = acquire_named_lock(cur_l, UCHET_IMPORT_LOCK, 10)
        if not got_lock:
            raise RuntimeError("Другой компьютер сейчас выполняет импорт учёта. Повторите через несколько секунд.")

        # 1. Разбор активной инвентаризации из `даты инвентар`
        inv_key_active = ""
        inv_cutoff_date = None
        for r in (inv_rows or []):
            ik = clean_str(r.get("инв"))
            dt_st = parse_db_date(r.get("начала"))
            if ik or dt_st:
                inv_key_active = ik
                inv_cutoff_date = dt_st
                break

        # 2. Фильтрация шапок за min_date (+ активная инв)
        filtered_hdrs = {}
        for r in (hdr_rows or []):
            dkey = clean_str(r.get("заявка"))
            if not dkey:
                continue
            dt = parse_db_date(r.get("дата"))
            is_active_inv = bool(inv_key_active and dkey == inv_key_active)
            if not is_active_inv:
                if dt is None or (min_date is not None and dt < min_date):
                    continue
            if dt is None:
                dt = inv_cutoff_date or min_date or date.today()
            filtered_hdrs[dkey] = {
                "legacy_doc_key": dkey,
                "doc_date": dt,
                "doc_time": _parse_time_str(r.get("время")),
                "is_posted": 1 if is_non_zero_flag(r.get("проведен")) else 0,
                "supplier_name": clean_str(r.get("поставщик"))[:160],
                "comment": clean_str(r.get("коментарии"))[:500],
                "legacy_vid": clean_str(r.get("вид"))[:48],
            }

        if progress_cb:
            progress_cb(f"Отобрано накладных с {format_date_obj(min_date)}: {len(filtered_hdrs)} шт.")

        # 3. Группировка строк `*ПРИХОД` по накладной
        items_by_key = {}
        for r in (pos_rows or []):
            dkey = clean_str(r.get("накладная"))
            if not dkey or dkey not in filtered_hdrs:
                continue
            matart = clean_str(r.get("MATART"))
            if not matart:
                continue
            qty = _to_float(r.get("кол-во"), 0.0)
            price = _to_float(r.get("CENA"), 0.0)
            vat = _to_float(r.get("ндс"), 1.0)
            if vat <= 0:
                vat = 1.0
            price_vat = round(price * vat, 4)
            line_sum = round(price_vat * qty, 2)
            row_num_raw = r.get("номер")
            try:
                row_num = int(round(float(str(row_num_raw).replace(",", ".")))) if row_num_raw not in (None, "") else None
            except ValueError:
                row_num = None
            items_by_key.setdefault(dkey, []).append({
                "legacy_row_num": row_num,
                "matart": matart[:150],
                "qty": round(qty, 5),
                "price": round(price, 4),
                "vat_coef": round(vat, 4),
                "price_vat": price_vat,
                "line_sum": line_sum,
                "currency": clean_str(r.get("валюта"))[:20] or "руб.",
                "item_vid": clean_str(r.get("вид"))[:48],
            })

        # Кэш е.и. из NOM и дефолтных складов
        nom_ei_map = {}
        try:
            for nm in fetch_nom_catalog(conn=conn):
                nom_ei_map[nm["matart"].lower()] = nm["edizm"]
        except Exception:
            pass

        with conn.cursor(buffered=True) as cur:
            cur.execute(f"SELECT `code`, `id` FROM `{SRC_DB}`.`ACC_WAREHOUSES`")
            wh_by_code = {str(r[0]).upper(): int(r[1]) for r in cur.fetchall()}

            cur.execute(f"SELECT `warehouse_id`, `id` FROM `{SRC_DB}`.`ACC_LOCATIONS` WHERE `is_default` = 1")
            def_loc_by_wh = {int(r[0]): int(r[1]) for r in cur.fetchall()}

            cur.execute(
                f"SELECT `legacy_doc_key`, `id` FROM `{SRC_DB}`.`ACC_DOCS` WHERE `legacy_doc_key` IS NOT NULL"
            )
            existing_docs = {clean_str(r[0]): int(r[1]) for r in cur.fetchall()}

            docs_inserted = 0
            docs_updated = 0
            docs_skipped = 0
            items_inserted = 0
            active_inv_doc_id = None

            user_tag = get_current_user_name()
            total_h = len(filtered_hdrs)

            for idx_h, (dkey, hdr) in enumerate(filtered_hdrs.items(), start=1):
                if progress_cb and (idx_h % 200 == 0 or idx_h == total_h):
                    progress_cb(f"Запись в MySQL: {idx_h} из {total_h} накладных...")

                doc_type = classify_legacy_vid(hdr["legacy_vid"], hdr["comment"], dkey)
                if inv_key_active and dkey == inv_key_active:
                    doc_type = "INV"
                svod_num = parse_svod_num_from_key(dkey)
                cp_id = _ensure_counterparty_id(cur, hdr["supplier_name"]) if hdr["supplier_name"] else None

                wh_code = "ALUM" if doc_type in ("ALUM_IN", "ALUM_OUT") else (
                    "EXTERNAL" if doc_type == "OUT_EXT" else "PIECE"
                )
                wh_id = wh_by_code.get(wh_code)

                if dkey in existing_docs:
                    doc_id = existing_docs[dkey]
                    if inv_key_active and dkey == inv_key_active:
                        active_inv_doc_id = doc_id
                    if not overwrite_existing:
                        docs_skipped += 1
                        continue
                    cur.execute(
                        f"""
                        UPDATE `{SRC_DB}`.`ACC_DOCS`
                        SET `doc_type` = %s, `legacy_vid` = %s, `doc_num` = %s,
                            `doc_date` = %s, `doc_time` = %s, `is_posted` = %s,
                            `svod_num` = %s, `warehouse_id` = %s, `counterparty_id` = %s,
                            `supplier_name` = %s, `comment` = %s, `updated_by` = %s
                        WHERE `id` = %s
                        """,
                        (
                            doc_type, hdr["legacy_vid"], dkey[:100],
                            hdr["doc_date"], hdr["doc_time"], hdr["is_posted"],
                            svod_num, wh_id, cp_id,
                            hdr["supplier_name"], hdr["comment"], user_tag,
                            doc_id,
                        ),
                    )
                    cur.execute(f"DELETE FROM `{SRC_DB}`.`ACC_DOC_ITEMS` WHERE `doc_id` = %s", (doc_id,))
                    docs_updated += 1
                else:
                    cur.execute(
                        f"""
                        INSERT INTO `{SRC_DB}`.`ACC_DOCS`
                            (`legacy_doc_key`, `doc_type`, `legacy_vid`, `doc_num`,
                             `doc_date`, `doc_time`, `is_posted`, `svod_num`,
                             `warehouse_id`, `counterparty_id`, `supplier_name`,
                             `comment`, `source_type`, `created_by`, `updated_by`)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, 'ACCESS', %s, %s)
                        """,
                        (
                            dkey, doc_type, hdr["legacy_vid"], dkey[:100],
                            hdr["doc_date"], hdr["doc_time"], hdr["is_posted"], svod_num,
                            wh_id, cp_id, hdr["supplier_name"],
                            hdr["comment"], user_tag, user_tag,
                        ),
                    )
                    doc_id = int(cur.lastrowid)
                    existing_docs[dkey] = doc_id
                    docs_inserted += 1
                    if inv_key_active and dkey == inv_key_active:
                        active_inv_doc_id = doc_id

                doc_items = items_by_key.get(dkey) or []
                if doc_items:
                    rows_ins = []
                    for lno, it in enumerate(doc_items, start=1):
                        ei = nom_ei_map.get(it["matart"].lower(), "")
                        item_wh = wh_by_code.get("LONG" if _is_dlinnomer_edizm(ei) else "PIECE", wh_id)
                        loc_id = def_loc_by_wh.get(item_wh)
                        rows_ins.append((
                            doc_id, lno, it["legacy_row_num"], it["matart"],
                            it["qty"], ei[:30], it["price"], it["vat_coef"],
                            it["price_vat"], it["line_sum"], it["currency"],
                            it["item_vid"], loc_id,
                        ))
                    cur.executemany(
                        f"""
                        INSERT INTO `{SRC_DB}`.`ACC_DOC_ITEMS`
                            (`doc_id`, `line_no`, `legacy_row_num`, `matart`,
                             `qty`, `edizm`, `price`, `vat_coef`,
                             `price_vat`, `line_sum`, `currency`, `item_vid`, `location_id`)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                        """,
                        rows_ins,
                    )
                    items_inserted += len(rows_ins)

            # Обновляем точку отсчёта инвентаризации из `даты инвентар`
            if inv_cutoff_date is not None:
                if active_inv_doc_id is None and inv_key_active in existing_docs:
                    active_inv_doc_id = existing_docs[inv_key_active]
                cur.execute(f"UPDATE `{SRC_DB}`.`ACC_INVENTORY_CUTOFF` SET `is_active` = 0 WHERE `is_active` = 1")
                cur.execute(
                    f"""
                    INSERT INTO `{SRC_DB}`.`ACC_INVENTORY_CUTOFF`
                        (`cutoff_date`, `inv_doc_id`, `legacy_inv_key`, `is_active`, `comment`, `created_by`)
                    VALUES (%s, %s, %s, 1, %s, %s)
                    """,
                    (
                        inv_cutoff_date, active_inv_doc_id, inv_key_active,
                        f"Импорт из УЧЕТ.mdb (инв: {inv_key_active})", user_tag,
                    ),
                )

        bump_sync_state(
            ["UCHET"],
            note=f"Импорт УЧЕТ (+{docs_inserted} накл., +{items_inserted} стр.)",
            conn=conn,
        )
        conn.commit()
        return {
            "docs_inserted": docs_inserted,
            "docs_updated": docs_updated,
            "docs_skipped": docs_skipped,
            "items_inserted": items_inserted,
            "inv_cutoff_date": format_date_obj(inv_cutoff_date) if inv_cutoff_date else "",
            "inv_key": inv_key_active,
        }
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        if got_lock:
            release_named_lock(conn, UCHET_IMPORT_LOCK)
        conn.close()


def import_uchet_from_access(min_date=date(2026, 1, 1), overwrite_existing=False, progress_cb=None):
    """Читает `УЧЕТ.mdb` (`даты инвентар`, `*ПРИХОД накладные`, `*ПРИХОД`) и переносит историю с min_date в MySQL."""
    mdb_path = Path(config_db.ACCESS_DIR) / "УЧЕТ.mdb"
    if not mdb_path.exists():
        raise FileNotFoundError(f"Файл УЧЕТ.mdb не найден: {mdb_path}")

    if progress_cb:
        progress_cb(f"Подключение к {mdb_path}...")

    acc_conn = _open_access_conn(mdb_path)
    try:
        tbl_inv = _find_access_table_name(acc_conn, ["даты инвентар", "даты инвентаризации"])
        tbl_hdr = _find_access_table_name(acc_conn, ["*ПРИХОД накладные", "ПРИХОД накладные"])
        tbl_pos = _find_access_table_name(acc_conn, ["*ПРИХОД", "ПРИХОД"])
        if not tbl_hdr or not tbl_pos:
            raise RuntimeError(
                f"В {mdb_path.name} не найдены обязательные таблицы (*ПРИХОД накладные={tbl_hdr}, *ПРИХОД={tbl_pos})."
            )

        def _read_tbl(tname, where_sql="", params=()):
            if not tname:
                return []
            c = acc_conn.cursor()
            try:
                c.execute(f"SELECT * FROM [{tname}] {where_sql}", params)
                cols = [d[0] for d in c.description]
                return [dict(zip(cols, row)) for row in c.fetchall()]
            finally:
                c.close()

        if progress_cb:
            progress_cb(f"Чтение [{tbl_inv or 'нет'}] и [{tbl_hdr}]...")
        inv_rows = _read_tbl(tbl_inv) if tbl_inv else []
        hdr_rows = _read_tbl(tbl_hdr)

        # Собираем ключи накладных >= min_date (чтобы отсечь строки *ПРИХОД до 2026 сразу)
        inv_key_act = clean_str(inv_rows[0].get("инв")) if inv_rows else ""
        allowed_keys = set()
        for r in hdr_rows:
            dk = clean_str(r.get("заявка"))
            dt = parse_db_date(r.get("дата"))
            if dk and ((inv_key_act and dk == inv_key_act) or (dt is not None and (min_date is None or dt >= min_date))):
                allowed_keys.add(dk)

        if progress_cb:
            progress_cb(f"Чтение [{tbl_pos}] (фильтр по {len(allowed_keys)} накладным)...")
        pos_rows = []
        c_pos = acc_conn.cursor()
        try:
            c_pos.execute(f"SELECT * FROM [{tbl_pos}]")
            pcols = [d[0] for d in c_pos.description]
            idx_nakl = next((i for i, cn in enumerate(pcols) if cn.strip().lower() == "накладная"), None)
            while True:
                chunk = c_pos.fetchmany(5000)
                if not chunk:
                    break
                for row in chunk:
                    if idx_nakl is not None:
                        dk = clean_str(row[idx_nakl])
                        if dk not in allowed_keys:
                            continue
                    pos_rows.append(dict(zip(pcols, row)))
        finally:
            c_pos.close()
    finally:
        try:
            acc_conn.close()
        except Exception:
            pass

    return _import_uchet_records_to_mysql(
        inv_rows=inv_rows,
        hdr_rows=hdr_rows,
        pos_rows=pos_rows,
        min_date=min_date,
        overwrite_existing=overwrite_existing,
        progress_cb=progress_cb,
    )


def import_uchet_from_excel_files(hdr_xlsx, pos_xlsx, inv_xlsx=None, min_date=date(2026, 1, 1),
                                  overwrite_existing=False, progress_cb=None):
    """Резервный импорт истории 2026 из выгрузок Excel (для ноутбука без 32-bit ODBC Access)."""
    import openpyxl

    def _read_xlsx(path):
        if not path or not os.path.isfile(path):
            return []
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        try:
            ws = wb.active
            it = ws.iter_rows(values_only=True)
            headers = [clean_str(h) for h in next(it, ())]
            return [dict(zip(headers, row)) for row in it if any(v is not None for v in row)]
        finally:
            wb.close()

    if progress_cb:
        progress_cb("Чтение Excel-файлов выгрузки УЧЕТ...")
    inv_rows = _read_xlsx(inv_xlsx) if inv_xlsx else []
    hdr_rows = _read_xlsx(hdr_xlsx)
    pos_rows = _read_xlsx(pos_xlsx)
    return _import_uchet_records_to_mysql(
        inv_rows=inv_rows,
        hdr_rows=hdr_rows,
        pos_rows=pos_rows,
        min_date=min_date,
        overwrite_existing=overwrite_existing,
        progress_cb=progress_cb,
    )


# ================= ЖУРНАЛ ДОКУМЕНТОВ И CRUD НАКЛАДНОЙ =================
def fetch_documents(date_from=None, date_to=None, doc_type=None, supplier="",
                    search="", posted_filter="ALL", limit=2000):
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        where = ["1=1"]
        params = []
        if date_from:
            where.append("d.`doc_date` >= %s")
            params.append(date_from)
        if date_to:
            where.append("d.`doc_date` <= %s")
            params.append(date_to)
        if doc_type and doc_type != "ALL":
            where.append("d.`doc_type` = %s")
            params.append(doc_type)
        if supplier and supplier != "Все":
            where.append("d.`supplier_name` = %s")
            params.append(supplier)
        if posted_filter == "POSTED":
            where.append("d.`is_posted` = 1")
        elif posted_filter == "DRAFT":
            where.append("d.`is_posted` = 0")
        q = clean_str(search).lower()
        if q:
            where.append(
                "(LOWER(COALESCE(d.`doc_num`, '')) LIKE %s "
                "OR LOWER(COALESCE(d.`legacy_doc_key`, '')) LIKE %s "
                "OR LOWER(COALESCE(d.`supplier_name`, '')) LIKE %s "
                "OR LOWER(COALESCE(d.`comment`, '')) LIKE %s "
                "OR CAST(COALESCE(d.`svod_num`, '') AS CHAR) LIKE %s)"
            )
            params.extend([f"%{q}%"] * 5)

        sql = f"""
            SELECT
                d.*,
                COALESCE(agg.lines_cnt, 0) AS lines_cnt,
                COALESCE(agg.total_sum, 0) AS total_sum,
                COALESCE(fagg.files_cnt, 0) AS files_cnt
            FROM `{SRC_DB}`.`ACC_DOCS` d
            LEFT JOIN (
                SELECT `doc_id`, COUNT(*) AS lines_cnt, SUM(`line_sum`) AS total_sum
                FROM `{SRC_DB}`.`ACC_DOC_ITEMS`
                GROUP BY `doc_id`
            ) agg ON agg.`doc_id` = d.`id`
            LEFT JOIN (
                SELECT `doc_id`, COUNT(*) AS files_cnt
                FROM `{SRC_DB}`.`ACC_DOC_FILES`
                GROUP BY `doc_id`
            ) fagg ON fagg.`doc_id` = d.`id`
            WHERE {' AND '.join(where)}
            ORDER BY d.`doc_date` DESC, d.`id` DESC
            LIMIT %s
        """
        params.append(int(limit))
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(sql, tuple(params))
            return cur.fetchall()
    finally:
        conn.close()


def fetch_document_with_items(doc_id: int):
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`ACC_DOCS` WHERE `id` = %s", (int(doc_id),))
            doc = cur.fetchone()
            if not doc:
                return None

            nom_map = {n["matart"].lower(): n for n in fetch_nom_catalog(conn=conn)}
            cur.execute(
                f"""
                SELECT i.*, l.`loc_code`
                FROM `{SRC_DB}`.`ACC_DOC_ITEMS` i
                LEFT JOIN `{SRC_DB}`.`ACC_LOCATIONS` l ON l.`id` = i.`location_id`
                WHERE i.`doc_id` = %s
                ORDER BY i.`line_no` ASC, i.`id` ASC
                """,
                (int(doc_id),),
            )
            items = []
            for r in cur.fetchall():
                art = clean_str(r.get("matart"))
                nm = nom_map.get(art.lower(), {})
                r["matname"] = nm.get("matname", art)
                r["matcolor"] = nm.get("matcolor", "")
                r["edizm"] = clean_str(r.get("edizm")) or nm.get("edizm", "")
                r["art_1c"] = nm.get("art_1c", "")
                r["cena2"] = nm.get("cena2", 0.0)
                items.append(r)

            cur.execute(
                f"SELECT * FROM `{SRC_DB}`.`ACC_DOC_FILES` WHERE `doc_id` = %s ORDER BY `id` ASC",
                (int(doc_id),),
            )
            files = cur.fetchall()

        return {"doc": doc, "items": items, "files": files}
    finally:
        conn.close()


def save_document(doc_data: dict, items_list: list):
    """Создаёт или обновляет документ ACC_DOCS и его строки ACC_DOC_ITEMS под GET_LOCK."""
    doc_id = doc_data.get("id")
    doc_type = clean_str(doc_data.get("doc_type") or "IN").upper()
    doc_date = parse_db_date(doc_data.get("doc_date")) or date.today()
    doc_time = _parse_time_str(doc_data.get("doc_time")) or datetime.now().strftime("%H:%M:%S")
    doc_num = clean_str(doc_data.get("doc_num")) or _make_new_doc_key()
    legacy_key = clean_str(doc_data.get("legacy_doc_key")) or doc_num
    legacy_vid = clean_str(doc_data.get("legacy_vid")) or DOC_TYPE_TO_VID.get(doc_type, "приход")
    is_posted = 1 if doc_data.get("is_posted", True) else 0
    supplier_name = clean_str(doc_data.get("supplier_name"))[:160]
    comment = clean_str(doc_data.get("comment"))[:500]
    svod_num = doc_data.get("svod_num")
    if svod_num in ("", None):
        svod_num = parse_svod_num_from_key(doc_num)
    else:
        svod_num = int(svod_num)
    source_type = clean_str(doc_data.get("source_type") or "MANUAL").upper()
    user_tag = get_current_user_name()

    conn = connect_db(SRC_DB)
    conn.autocommit = False
    got_lock = False
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(buffered=True) as cur_l:
            got_lock = acquire_named_lock(cur_l, UCHET_DOC_LOCK, 10)
        if not got_lock:
            raise RuntimeError("Другой пользователь сохраняет документ учёта. Повторите через пару секунд.")

        with conn.cursor(buffered=True) as cur:
            cp_id = _ensure_counterparty_id(cur, supplier_name) if supplier_name else None
            wh_id = doc_data.get("warehouse_id")
            if wh_id is None:
                cur.execute(f"SELECT `id` FROM `{SRC_DB}`.`ACC_WAREHOUSES` WHERE `code` = 'PIECE' LIMIT 1")
                rw = cur.fetchone()
                wh_id = int(rw[0]) if rw else None

            if doc_id:
                cur.execute(
                    f"""
                    UPDATE `{SRC_DB}`.`ACC_DOCS`
                    SET `doc_type` = %s, `legacy_vid` = %s, `doc_num` = %s,
                        `doc_date` = %s, `doc_time` = %s, `is_posted` = %s,
                        `svod_num` = %s, `warehouse_id` = %s, `counterparty_id` = %s,
                        `supplier_name` = %s, `comment` = %s, `updated_by` = %s
                    WHERE `id` = %s
                    """,
                    (
                        doc_type, legacy_vid, doc_num[:100],
                        doc_date, doc_time, is_posted,
                        svod_num, wh_id, cp_id,
                        supplier_name, comment, user_tag,
                        int(doc_id),
                    ),
                )
                doc_id = int(doc_id)
                cur.execute(f"DELETE FROM `{SRC_DB}`.`ACC_DOC_ITEMS` WHERE `doc_id` = %s", (doc_id,))
            else:
                # Защита от совпадения legacy_doc_key при быстром создании 2 документов в 1 секунду
                cur.execute(f"SELECT 1 FROM `{SRC_DB}`.`ACC_DOCS` WHERE `legacy_doc_key` = %s", (legacy_key,))
                if cur.fetchone():
                    legacy_key = f"{legacy_key} #{datetime.now().microsecond // 1000:03d}"
                cur.execute(
                    f"""
                    INSERT INTO `{SRC_DB}`.`ACC_DOCS`
                        (`legacy_doc_key`, `doc_type`, `legacy_vid`, `doc_num`,
                         `doc_date`, `doc_time`, `is_posted`, `svod_num`,
                         `warehouse_id`, `counterparty_id`, `supplier_name`,
                         `comment`, `source_type`, `created_by`, `updated_by`)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """,
                    (
                        legacy_key[:100], doc_type, legacy_vid, doc_num[:100],
                        doc_date, doc_time, is_posted, svod_num,
                        wh_id, cp_id, supplier_name,
                        comment, source_type, user_tag, user_tag,
                    ),
                )
                doc_id = int(cur.lastrowid)

            rows_ins = []
            for idx, it in enumerate(items_list or [], start=1):
                art = clean_str(it.get("matart"))
                if not art:
                    continue
                qty = _to_float(it.get("qty"), 0.0)
                price = _to_float(it.get("price"), 0.0)
                vat = _to_float(it.get("vat_coef"), 1.0)
                if vat <= 0:
                    vat = 1.0
                price_vat = round(price * vat, 4)
                line_sum = round(price_vat * qty, 2)
                rows_ins.append((
                    doc_id, idx, art[:150], round(qty, 5),
                    clean_str(it.get("edizm"))[:30],
                    round(price, 4), round(vat, 4), price_vat, line_sum,
                    clean_str(it.get("currency") or "руб.")[:20],
                    clean_str(it.get("item_vid") or legacy_vid)[:48],
                    it.get("location_id"),
                    clean_str(it.get("supplier_art"))[:150],
                    clean_str(it.get("supplier_name"))[:300],
                    _to_float(it.get("coef"), 1.0) or 1.0,
                ))

            if rows_ins:
                cur.executemany(
                    f"""
                    INSERT INTO `{SRC_DB}`.`ACC_DOC_ITEMS`
                        (`doc_id`, `line_no`, `matart`, `qty`, `edizm`,
                         `price`, `vat_coef`, `price_vat`, `line_sum`,
                         `currency`, `item_vid`, `location_id`,
                         `supplier_art`, `supplier_name`, `coef`)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """,
                    rows_ins,
                )

        bump_sync_state(["UCHET"], note=f"Накладная {doc_num} ({legacy_vid})", conn=conn)
        conn.commit()
        return doc_id
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        if got_lock:
            release_named_lock(conn, UCHET_DOC_LOCK)
        conn.close()


def set_document_posted(doc_id: int, is_posted: bool):
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor() as cur:
            cur.execute(
                f"UPDATE `{SRC_DB}`.`ACC_DOCS` SET `is_posted` = %s, `updated_by` = %s WHERE `id` = %s",
                (1 if is_posted else 0, get_current_user_name(), int(doc_id)),
            )
        bump_sync_state(["UCHET"], note=f"Проведение док. #{doc_id} -> {int(bool(is_posted))}", conn=conn)
        conn.commit()
    finally:
        conn.close()


def delete_document(doc_id: int):
    conn = connect_db(SRC_DB)
    conn.autocommit = False
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(buffered=True) as cur:
            cur.execute(
                f"SELECT 1 FROM `{SRC_DB}`.`ACC_INVENTORY_CUTOFF` WHERE `inv_doc_id` = %s AND `is_active` = 1",
                (int(doc_id),),
            )
            if cur.fetchone():
                raise RuntimeError("Нельзя удалить документ, который является активной точкой инвентаризации.")
            cur.execute(f"DELETE FROM `{SRC_DB}`.`ACC_DOC_ITEMS` WHERE `doc_id` = %s", (int(doc_id),))
            cur.execute(f"DELETE FROM `{SRC_DB}`.`ACC_DOC_FILES` WHERE `doc_id` = %s", (int(doc_id),))
            cur.execute(f"DELETE FROM `{SRC_DB}`.`ACC_DOCS` WHERE `id` = %s", (int(doc_id),))
        bump_sync_state(["UCHET"], note=f"Удалена накладная #{doc_id}", conn=conn)
        conn.commit()
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        conn.close()


# ================= РАСЧЁТ ОСТАТКОВ (ВЫВОД ОСТАТКИ) И «ЧТО И КОГДА» =================
def fetch_stock_balance(date_from=None, date_to=None, search="", group_filter="ALL",
                        only_nonzero=False, only_negative=False, only_star_nom=False,
                        include_999=True):
    """
    Оборотная ведомость остатков (1-в-1 с `вывод остатки.pdf`):
      MATART, MATNAME, Цвет, Ед., Цена (CENA2), Начало, Нач руб, Приход, Приход руб,
      Расход, Расход руб, Остаток, Ост руб, Ячейка.
    Отсчёт ведётся от активной точки `ACC_INVENTORY_CUTOFF`.
    """
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        cutoff = get_active_inventory_cutoff(conn=conn)
        cutoff_dt = parse_db_date(cutoff.get("cutoff_date")) if cutoff else date(2026, 1, 1)
        inv_doc_id = int(cutoff["inv_doc_id"]) if (cutoff and cutoff.get("inv_doc_id")) else None

        eff_from = parse_db_date(date_from) or cutoff_dt
        eff_to = parse_db_date(date_to)

        nom_list = fetch_nom_catalog(only_star=False, conn=conn)
        nom_map = {n["matart"].lower(): n for n in nom_list}

        # Последняя известная цена прихода (с НДС) по каждому MATART как резерв, если CENA2=0
        last_price_map = {}
        # Последняя ячейка по каждому MATART
        last_loc_map = {}

        # Собираем движения по проведённым документам
        where_parts = ["d.`is_posted` = 1"]
        params = []
        if inv_doc_id is not None:
            where_parts.append("(d.`id` = %s OR (d.`doc_type` != 'INV' AND d.`doc_date` >= %s))")
            params.extend([inv_doc_id, cutoff_dt])
        else:
            where_parts.append("(d.`doc_date` >= %s)")
            params.append(cutoff_dt)

        if eff_to is not None:
            if inv_doc_id is not None:
                where_parts.append("(d.`id` = %s OR d.`doc_date` <= %s)")
                params.extend([inv_doc_id, eff_to])
            else:
                where_parts.append("d.`doc_date` <= %s")
                params.append(eff_to)

        if not include_999:
            where_parts.append("COALESCE(d.`svod_num`, 0) != 999")

        sql = f"""
            SELECT
                i.`matart`,
                i.`qty`,
                i.`price_vat`,
                i.`edizm`,
                d.`id` AS doc_id,
                d.`doc_date`,
                d.`doc_type`,
                l.`loc_code`
            FROM `{SRC_DB}`.`ACC_DOC_ITEMS` i
            INNER JOIN `{SRC_DB}`.`ACC_DOCS` d ON d.`id` = i.`doc_id`
            LEFT JOIN `{SRC_DB}`.`ACC_LOCATIONS` l ON l.`id` = i.`location_id`
            WHERE {' AND '.join(where_parts)}
            ORDER BY d.`doc_date` ASC, d.`id` ASC
        """

        agg = {}
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(sql, tuple(params))
            for r in cur.fetchall():
                art_raw = clean_str(r.get("matart"))
                if not art_raw:
                    continue
                ak = art_raw.lower()
                qty = _to_float(r.get("qty"), 0.0)
                pv = _to_float(r.get("price_vat"), 0.0)
                if pv > 0:
                    last_price_map[ak] = pv
                loc_c = clean_str(r.get("loc_code"))
                if loc_c:
                    last_loc_map[ak] = loc_c

                rec = agg.setdefault(ak, {
                    "matart": art_raw,
                    "edizm": clean_str(r.get("edizm")),
                    "start_qty": 0.0,
                    "in_qty": 0.0,
                    "out_qty": 0.0,
                })
                did = int(r["doc_id"])
                ddt = parse_db_date(r.get("doc_date"))

                # Строки стартовой инвентаризации или движения до выбранного eff_from → в «Начало»
                if (inv_doc_id is not None and did == inv_doc_id) or (ddt is not None and ddt < eff_from):
                    rec["start_qty"] += qty
                else:
                    if qty >= 0:
                        rec["in_qty"] += qty
                    else:
                        rec["out_qty"] += qty

        # Объединяем ключи из NOM (если нужны все) и agg
        all_keys = set(agg.keys())
        if not only_nonzero and not only_negative:
            all_keys |= set(nom_map.keys())

        q = clean_str(search).lower()
        rows_out = []

        for ak in all_keys:
            nm = nom_map.get(ak)
            mv = agg.get(ak)

            matart = (nm["matart"] if nm else mv["matart"])
            matname = (nm["matname"] if nm else matart)
            if only_star_nom and not matname.startswith("*"):
                continue

            edizm = (nm["edizm"] if nm and nm.get("edizm") else (mv["edizm"] if mv else ""))
            grp = "DLINNOMER" if _is_dlinnomer_edizm(edizm) else "SHTUCHKA"
            if group_filter in ("DLINNOMER", "SHTUCHKA") and grp != group_filter:
                continue

            matcolor = nm["matcolor"] if nm else ""
            art_1c = nm["art_1c"] if nm else ""

            start_q = round(mv["start_qty"], 4) if mv else 0.0
            in_q = round(mv["in_qty"], 4) if mv else 0.0
            out_q = round(mv["out_qty"], 4) if mv else 0.0
            end_q = round(start_q + in_q + out_q, 4)

            if only_negative and end_q >= -1e-6:
                continue
            if only_nonzero and abs(start_q) < 1e-6 and abs(in_q) < 1e-6 and abs(out_q) < 1e-6 and abs(end_q) < 1e-6:
                continue

            if q:
                hay = f"{matart} {matname} {matcolor} {art_1c}".lower()
                if q not in hay:
                    continue

            cena2 = (nm["cena2"] if (nm and nm["cena2"] > 0) else last_price_map.get(ak, 0.0))

            rows_out.append({
                "matart": matart,
                "matname": matname,
                "matcolor": matcolor,
                "edizm": edizm,
                "art_1c": art_1c,
                "group": grp,
                "cena2": round(cena2, 2),
                "start_qty": start_q,
                "start_sum": round(start_q * cena2, 2),
                "in_qty": in_q,
                "in_sum": round(in_q * cena2, 2),
                "out_qty": out_q,
                "out_sum": round(out_q * cena2, 2),
                "end_qty": end_q,
                "end_sum": round(end_q * cena2, 2),
                "loc_code": last_loc_map.get(ak, ""),
            })

        rows_out.sort(key=lambda x: (x["matname"].lower(), x["matart"].lower()))
        return {
            "rows": rows_out,
            "cutoff_date": cutoff_dt,
            "inv_doc_id": inv_doc_id,
            "inv_key": clean_str(cutoff.get("legacy_inv_key")) if cutoff else "",
        }
    finally:
        conn.close()


def fetch_stock_map_for_matarts(matarts=None, include_999=False):
    """Быстрый расчёт текущих остатков {matart_lower: float} для интеграции со «Сводной»."""
    bal = fetch_stock_balance(
        only_nonzero=True,
        include_999=include_999,
    )
    want = {clean_str(m).lower() for m in (matarts or []) if clean_str(m)}
    res = {}
    for r in bal["rows"]:
        k = r["matart"].lower()
        if not want or k in want:
            res[k] = float(r["end_qty"])
    return res


def fetch_item_movements(matart="", supplier="", doc_type="ALL", date_from=None, date_to=None,
                         only_posted=True, limit=3000):
    """Отчёт движения «Что и когда» (1-в-1 с `что и когда.pdf`)."""
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        nom_map = {n["matart"].lower(): n for n in fetch_nom_catalog(conn=conn)}

        where = ["1=1"]
        params = []
        if only_posted:
            where.append("d.`is_posted` = 1")
        if date_from:
            where.append("d.`doc_date` >= %s")
            params.append(date_from)
        if date_to:
            where.append("d.`doc_date` <= %s")
            params.append(date_to)
        if doc_type and doc_type != "ALL":
            where.append("d.`doc_type` = %s")
            params.append(doc_type)
        if supplier and supplier != "Все":
            where.append("d.`supplier_name` = %s")
            params.append(supplier)

        m_q = clean_str(matart).lower()
        if m_q:
            matching_arts = [
                k for k, nm in nom_map.items()
                if m_q in k or m_q in nm["matname"].lower() or m_q in nm["art_1c"].lower()
            ]
            if matching_arts and len(matching_arts) <= 80:
                ph = ", ".join(["%s"] * len(matching_arts))
                where.append(f"(LOWER(i.`matart`) LIKE %s OR LOWER(i.`matart`) IN ({ph}))")
                params.extend([f"%{m_q}%"] + matching_arts)
            else:
                where.append("LOWER(i.`matart`) LIKE %s")
                params.append(f"%{m_q}%")

        sql = f"""
            SELECT
                d.`id` AS doc_id,
                d.`doc_date`,
                d.`doc_num`,
                d.`legacy_doc_key`,
                d.`doc_type`,
                d.`legacy_vid`,
                d.`is_posted`,
                d.`supplier_name`,
                d.`comment`,
                i.`matart`,
                i.`edizm`,
                i.`vat_coef`,
                i.`price`,
                i.`price_vat`,
                i.`qty`,
                i.`line_sum`
            FROM `{SRC_DB}`.`ACC_DOC_ITEMS` i
            INNER JOIN `{SRC_DB}`.`ACC_DOCS` d ON d.`id` = i.`doc_id`
            WHERE {' AND '.join(where)}
            ORDER BY d.`doc_date` DESC, d.`id` DESC, i.`line_no` ASC
            LIMIT %s
        """
        params.append(int(limit))
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(sql, tuple(params))
            rows = []
            for r in cur.fetchall():
                art = clean_str(r.get("matart"))
                nm = nom_map.get(art.lower(), {})
                r["matname"] = nm.get("matname", art)
                r["edizm"] = clean_str(r.get("edizm")) or nm.get("edizm", "")
                r["doc_key_disp"] = clean_str(r.get("doc_num")) or clean_str(r.get("legacy_doc_key"))
                r["vid_disp"] = clean_str(r.get("legacy_vid")) or DOC_TYPE_TO_VID.get(r.get("doc_type"), "")
                rows.append(r)
            return rows
    finally:
        conn.close()


# ================= ИНТЕГРАЦИЯ СО «СВОДНОЙ»: ПРОВЕРКА НАЛИЧИЯ И СПИСАНИЕ В ЦЕХ =================
def check_svod_availability(svod_num: int, mark_stage2: bool = False):
    """
    Обновляет `CCALC.SVOD.OSTATOK_1C` актуальными остатками из `Учета`, возвращает статистику дефицита.
    При `mark_stage2=True` выставляет этап [3] Наличие (`LIST1.stage_2 = 1`) для заказов сводной.
    """
    target = int(svod_num)
    stock_map = fetch_stock_map_for_matarts(include_999=False)

    conn = connect_db(SRC_DB)
    conn.autocommit = False
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(
                f"SELECT `id`, `MATART`, `MATNAME`, `EDIZM`, `KOLVO` FROM `{SRC_DB}`.`SVOD` WHERE `SVOD_NUM` = %s",
                (target,),
            )
            sv_rows = cur.fetchall()
            if not sv_rows:
                raise RuntimeError(f"Сводная № {target} пуста или не найдена в CCALC.SVOD.")

            deficit_items = []
            updates = []
            for r in sv_rows:
                art = clean_str(r.get("MATART"))
                need = _to_float(r.get("KOLVO"), 0.0)
                ost = round(stock_map.get(art.lower(), 0.0), 4)
                updates.append((ost, int(r["id"])))
                if ost + 1e-6 < need:
                    deficit_items.append({
                        "matart": art,
                        "matname": clean_str(r.get("MATNAME")),
                        "edizm": clean_str(r.get("EDIZM")),
                        "need": round(need, 2),
                        "stock": round(ost, 2),
                        "shortage": round(need - ost, 2),
                    })

            cur.executemany(
                f"UPDATE `{SRC_DB}`.`SVOD` SET `OSTATOK_1C` = %s WHERE `id` = %s",
                updates,
            )

            if mark_stage2:
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                cols = [x["Field"] for x in cur.fetchall()]
                zay_col = _find_col(cols, ["заявка", "Заявка"], ["заявк"]) or "заявка"
                cur.execute(
                    f"UPDATE `{SRC_DB}`.`LIST1` SET `stage_2` = 1 WHERE `{zay_col}` = %s",
                    (target,),
                )

        bump_sync_state(["SVOD", "ORDERS"], note=f"Проверка наличия Сводная № {target}", conn=conn)
        conn.commit()
        return {
            "svod_num": target,
            "total_items": len(sv_rows),
            "deficit_cnt": len(deficit_items),
            "deficit_items": deficit_items,
            "stage2_marked": bool(mark_stage2),
        }
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        conn.close()


def writeoff_svod_to_shop(svod_num: int, doc_date=None):
    """
    Списывает Сводную № svod_num в цех одной накладной (`9-<№> / 0`, `doc_type='OUT_SHOP'`).
    Если накладная для этой сводной уже существует — обновляет её состав из `CCALC.SVOD`.
    Устанавливает в `LIST1` этап [4] Списан (`stage_3 = 1`) и уведомляет все ПК через sync_bus.
    """
    target = int(svod_num)
    dt = parse_db_date(doc_date) or date.today()
    legacy_key = f"9-{target} / 0"

    conn = connect_db(SRC_DB)
    conn.autocommit = False
    got_lock = False
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(buffered=True) as cur_l:
            got_lock = acquire_named_lock(cur_l, UCHET_DOC_LOCK, 10)
        if not got_lock:
            raise RuntimeError("Другой пользователь сейчас проводит накладную. Повторите через пару секунд.")

        nom_map = {n["matart"].lower(): n for n in fetch_nom_catalog(conn=conn)}

        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(
                f"SELECT `MATART`, `MATNAME`, `EDIZM`, `KOLVO` FROM `{SRC_DB}`.`SVOD` "
                f"WHERE `SVOD_NUM` = %s ORDER BY `MATNAME` ASC",
                (target,),
            )
            sv_rows = cur.fetchall()
            if not sv_rows:
                raise RuntimeError(f"В CCALC.SVOD нет позиций по Сводной № {target}.")

            cur.execute(
                f"SELECT `id` FROM `{SRC_DB}`.`ACC_DOCS` "
                f"WHERE `svod_num` = %s AND `doc_type` = 'OUT_SHOP' LIMIT 1",
                (target,),
            )
            ex = cur.fetchone()
            doc_id = int(ex["id"]) if ex else None

            cur.execute(f"SELECT `code`, `id` FROM `{SRC_DB}`.`ACC_WAREHOUSES`")
            wh_by_code = {str(r["code"]).upper(): int(r["id"]) for r in cur.fetchall()}
            cur.execute(f"SELECT `warehouse_id`, `id` FROM `{SRC_DB}`.`ACC_LOCATIONS` WHERE `is_default` = 1")
            def_loc_by_wh = {int(r["warehouse_id"]): int(r["id"]) for r in cur.fetchall()}

            user_tag = get_current_user_name()
            now_t = datetime.now().strftime("%H:%M:%S")

            if doc_id is not None:
                cur.execute(
                    f"""
                    UPDATE `{SRC_DB}`.`ACC_DOCS`
                    SET `doc_date` = %s, `doc_time` = %s, `is_posted` = 1,
                        `comment` = %s, `updated_by` = %s
                    WHERE `id` = %s
                    """,
                    (dt, now_t, f"Списание по Сводной № {target}", user_tag, doc_id),
                )
                cur.execute(f"DELETE FROM `{SRC_DB}`.`ACC_DOC_ITEMS` WHERE `doc_id` = %s", (doc_id,))
            else:
                cur.execute(
                    f"""
                    INSERT INTO `{SRC_DB}`.`ACC_DOCS`
                        (`legacy_doc_key`, `doc_type`, `legacy_vid`, `doc_num`,
                         `doc_date`, `doc_time`, `is_posted`, `svod_num`,
                         `warehouse_id`, `comment`, `source_type`, `created_by`, `updated_by`)
                    VALUES (%s, 'OUT_SHOP', 'цех', %s, %s, %s, 1, %s, %s, %s, 'SVOD', %s, %s)
                    """,
                    (
                        legacy_key, legacy_key, dt, now_t, target,
                        wh_by_code.get("PIECE"), f"Списание по Сводной № {target}",
                        user_tag, user_tag,
                    ),
                )
                doc_id = int(cur.lastrowid)

            rows_ins = []
            total_sum = 0.0
            for idx, sr in enumerate(sv_rows, start=1):
                art = clean_str(sr.get("MATART"))
                kol = abs(_to_float(sr.get("KOLVO"), 0.0))
                if not art or kol <= 0:
                    continue
                qty = -round(kol, 5)
                nm = nom_map.get(art.lower(), {})
                ei = clean_str(sr.get("EDIZM")) or nm.get("edizm", "")
                price = round(_to_float(nm.get("cena2"), 0.0), 4)
                lsum = round(price * qty, 2)
                total_sum += lsum
                wh_i = wh_by_code.get("LONG" if _is_dlinnomer_edizm(ei) else "PIECE")
                rows_ins.append((
                    doc_id, idx, art[:150], qty, ei[:30],
                    price, 1.0, price, lsum, "руб.", "цех", def_loc_by_wh.get(wh_i),
                ))

            if rows_ins:
                cur.executemany(
                    f"""
                    INSERT INTO `{SRC_DB}`.`ACC_DOC_ITEMS`
                        (`doc_id`, `line_no`, `matart`, `qty`, `edizm`,
                         `price`, `vat_coef`, `price_vat`, `line_sum`,
                         `currency`, `item_vid`, `location_id`)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """,
                    rows_ins,
                )

            # Отмечаем этап [4] Списан (`stage_3 = 1`) в CCALC.LIST1
            cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
            l1_cols = [x["Field"] for x in cur.fetchall()]
            zay_col = _find_col(l1_cols, ["заявка", "Заявка"], ["заявк"]) or "заявка"
            cur.execute(
                f"UPDATE `{SRC_DB}`.`LIST1` SET `stage_3` = 1 WHERE `{zay_col}` = %s",
                (target,),
            )

        bump_sync_state(
            ["UCHET", "SVOD", "ORDERS"],
            note=f"Списана в цех Сводная № {target} ({len(rows_ins)} поз.)",
            conn=conn,
        )
        conn.commit()
        return {
            "doc_id": doc_id,
            "doc_num": legacy_key,
            "items_cnt": len(rows_ins),
            "total_sum": round(total_sum, 2),
        }
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        if got_lock:
            release_named_lock(conn, UCHET_DOC_LOCK)
        conn.close()


# ================= ПРИКРЕПЛЕНИЕ И ХРАНЕНИЕ СКАНОВ НАКЛАДНЫХ =================
def attach_file_to_doc(doc_id: int, src_filepath: str):
    """Копирует скан/PDF накладной в архив `ERP_SCANS/YYYY/MM/` и привязывает к `ACC_DOC_FILES` с проверкой SHA-256."""
    src_p = Path(src_filepath)
    if not src_p.is_file():
        raise FileNotFoundError(f"Файл не найден: {src_filepath}")

    data = src_p.read_bytes()
    sha = hashlib.sha256(data).hexdigest()

    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        dup_info = None
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(
                f"""
                SELECT f.`id`, f.`doc_id`, d.`doc_num`, d.`doc_date`, d.`supplier_name`
                FROM `{SRC_DB}`.`ACC_DOC_FILES` f
                LEFT JOIN `{SRC_DB}`.`ACC_DOCS` d ON d.`id` = f.`doc_id`
                WHERE f.`sha256` = %s
                LIMIT 1
                """,
                (sha,),
            )
            dup_info = cur.fetchone()

        now = datetime.now()
        scans_root = get_scans_root_dir()
        sub_dir = Path(f"{now:%Y}") / f"{now:%m}"
        target_dir = scans_root / sub_dir
        target_dir.mkdir(parents=True, exist_ok=True)

        ext = src_p.suffix.lower() or ".bin"
        dst_name = f"doc_{int(doc_id)}_{now:%Y%m%d_%H%M%S}_{sha[:6]}{ext}"
        dst_path = target_dir / dst_name
        shutil.copy2(str(src_p), str(dst_path))
        rel_path = str((sub_dir / dst_name).as_posix())

        with conn.cursor() as cur:
            cur.execute(
                f"""
                INSERT INTO `{SRC_DB}`.`ACC_DOC_FILES`
                    (`doc_id`, `rel_path`, `orig_name`, `file_size`, `sha256`, `uploaded_by`)
                VALUES (%s, %s, %s, %s, %s, %s)
                """,
                (int(doc_id), rel_path, src_p.name[:255], len(data), sha, get_current_user_name()),
            )
            file_id = int(cur.lastrowid)
        bump_sync_state(["UCHET"], note=f"Прикреплён скан к док. #{doc_id}", conn=conn)
        conn.commit()
        return {"file_id": file_id, "abs_path": str(dst_path), "rel_path": rel_path, "duplicate_of": dup_info}
    finally:
        conn.close()


def resolve_doc_file_path(rel_path: str) -> str:
    return str(get_scans_root_dir() / Path(rel_path))


def delete_doc_file(file_id: int):
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor() as cur:
            cur.execute(f"DELETE FROM `{SRC_DB}`.`ACC_DOC_FILES` WHERE `id` = %s", (int(file_id),))
        bump_sync_state(["UCHET"], note=f"Удалена ссылка на скан #{file_id}", conn=conn)
        conn.commit()
    finally:
        conn.close()


# ================= СКЛАД ДЕЛОВЫХ ОБРЕЗКОВ (`ACC_REMNANTS`) =================
def fetch_remnants(status_filter="AVAILABLE", search="", min_length_mm=0.0):
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        where = ["1=1"]
        params = []
        if status_filter and status_filter != "ALL":
            where.append("r.`status` = %s")
            params.append(status_filter)
        if min_length_mm and float(min_length_mm) > 0:
            where.append("r.`length_mm` >= %s")
            params.append(float(min_length_mm))
        q = clean_str(search).lower()
        if q:
            where.append(
                "(LOWER(r.`matart`) LIKE %s OR LOWER(r.`matname`) LIKE %s "
                "OR LOWER(r.`matcolor`) LIKE %s OR LOWER(r.`barcode`) LIKE %s)"
            )
            params.extend([f"%{q}%"] * 4)

        sql = f"""
            SELECT r.*, l.`loc_code`
            FROM `{SRC_DB}`.`ACC_REMNANTS` r
            LEFT JOIN `{SRC_DB}`.`ACC_LOCATIONS` l ON l.`id` = r.`location_id`
            WHERE {' AND '.join(where)}
            ORDER BY r.`matart` ASC, r.`matcolor` ASC, r.`length_mm` DESC
        """
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(sql, tuple(params))
            return cur.fetchall()
    finally:
        conn.close()


def add_remnant(matart: str, matname: str, matcolor: str, length_mm: float, qty: int = 1,
                location_id=None, profiltype=None, created_raskroi_num=None, comment: str = ""):
    art = clean_str(matart)
    if not art:
        raise ValueError("Укажите артикул профиля.")
    l_mm = float(length_mm)
    if l_mm <= 0:
        raise ValueError("Длина обрезка должна быть больше 0 мм.")
    q_int = max(1, int(qty))

    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(buffered=True) as cur:
            cur.execute(f"SELECT COALESCE(MAX(`id`), 0) + 1 FROM `{SRC_DB}`.`ACC_REMNANTS`")
            nxt = int(cur.fetchone()[0])
            barcode = f"REM-{nxt:06d}"
            cur.execute(
                f"""
                INSERT INTO `{SRC_DB}`.`ACC_REMNANTS`
                    (`barcode`, `matart`, `matname`, `matcolor`, `profiltype`,
                     `length_mm`, `qty`, `location_id`, `status`,
                     `created_raskroi_num`, `comment`, `created_by`)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, 'AVAILABLE', %s, %s, %s)
                """,
                (
                    barcode, art[:150], clean_str(matname)[:300], clean_str(matcolor)[:120],
                    int(profiltype) if profiltype else None,
                    round(l_mm, 1), q_int, int(location_id) if location_id else None,
                    int(created_raskroi_num) if created_raskroi_num else None,
                    clean_str(comment)[:255], get_current_user_name(),
                ),
            )
            rem_id = int(cur.lastrowid)
        bump_sync_state(["UCHET"], note=f"Обрезок {barcode} ({art} {l_mm:.0f} мм)", conn=conn)
        conn.commit()
        return {"id": rem_id, "barcode": barcode}
    finally:
        conn.close()


def update_remnant_status(remnant_id: int, new_status: str, used_raskroi_num=None):
    st = clean_str(new_status).upper()
    if st not in REMNANT_STATUS_LABELS:
        raise ValueError(f"Неизвестный статус обрезка: {new_status}")
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor() as cur:
            if st in ("USED", "SCRAPPED"):
                cur.execute(
                    f"UPDATE `{SRC_DB}`.`ACC_REMNANTS` SET `status` = %s, `used_raskroi_num` = %s, `used_at` = NOW() WHERE `id` = %s",
                    (st, int(used_raskroi_num) if used_raskroi_num else None, int(remnant_id)),
                )
            else:
                cur.execute(
                    f"UPDATE `{SRC_DB}`.`ACC_REMNANTS` SET `status` = %s, `used_at` = NULL WHERE `id` = %s",
                    (st, int(remnant_id)),
                )
        bump_sync_state(["UCHET"], note=f"Статус обрезка #{remnant_id} -> {st}", conn=conn)
        conn.commit()
    finally:
        conn.close()


# ================= СЛОВАРЬ СООТВЕТСТВИЙ ПОСТАВЩИКОВ / 1С И ЭКСПОРТ/ИМПОРТ EXCEL =================
def fetch_supplier_nom_map(search=""):
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        where = ["1=1"]
        params = []
        q = clean_str(search).lower()
        if q:
            where.append(
                "(LOWER(`supplier_name`) LIKE %s OR LOWER(`ext_code`) LIKE %s "
                "OR LOWER(`ext_name_norm`) LIKE %s OR LOWER(`nom_matart`) LIKE %s)"
            )
            params.extend([f"%{q}%"] * 4)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(
                f"SELECT * FROM `{SRC_DB}`.`SUPPLIER_NOM_MAP` WHERE {' AND '.join(where)} ORDER BY `supplier_name`, `ext_code`",
                tuple(params),
            )
            return cur.fetchall()
    finally:
        conn.close()


def save_supplier_nom_map(supplier_name: str, ext_code: str, ext_name: str, nom_matart: str, coef: float = 1.0):
    art = clean_str(nom_matart)
    if not art:
        raise ValueError("Укажите MATART из CCALC.NOM.")
    conn = connect_db(SRC_DB)
    try:
        ensure_uchet_schema(conn)
        with conn.cursor(buffered=True) as cur:
            cp_id = _ensure_counterparty_id(cur, supplier_name) if supplier_name else None
            cur.execute(
                f"""
                INSERT INTO `{SRC_DB}`.`SUPPLIER_NOM_MAP`
                    (`counterparty_id`, `supplier_name`, `ext_code`, `ext_name_norm`, `nom_matart`, `coef_to_stock`)
                VALUES (%s, %s, %s, %s, %s, %s)
                """,
                (cp_id, clean_str(supplier_name)[:160], clean_str(ext_code)[:150],
                 _norm_spaces(ext_name)[:300], art[:150], round(float(coef or 1.0), 4)),
            )
        bump_sync_state(["UCHET"], note=f"Соответствие {ext_code} -> {art}", conn=conn)
        conn.commit()
    finally:
        conn.close()


def export_stock_balance_to_excel(balance_rows, filepath, title_note=""):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Остатки склада"

    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    neg_fill = PatternFill("solid", fgColor="FEE2E2")
    tot_fill = PatternFill("solid", fgColor="E2E8F0")
    tot_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = [
        "MATART", "Наименование", "Цвет", "Ед.", "Артикул 1С", "Цена",
        "Начало", "Нач, руб", "Приход", "Приход, руб",
        "Расход", "Расход, руб", "Остаток", "Ост, руб", "Ячейка",
    ]
    widths = [18, 42, 16, 8, 18, 11, 11, 13, 11, 13, 11, 13, 11, 13, 14]

    for ci, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=ci, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 24

    for ri, r in enumerate(balance_rows, start=2):
        vals = [
            r["matart"], r["matname"], r["matcolor"], r["edizm"], r["art_1c"],
            r["cena2"], r["start_qty"], r["start_sum"], r["in_qty"], r["in_sum"],
            r["out_qty"], r["out_sum"], r["end_qty"], r["end_sum"], r["loc_code"],
        ]
        is_neg = float(r.get("end_qty") or 0) < -1e-6
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=ri, column=ci, value=v)
            c.font = body_font
            c.border = border
            if is_neg:
                c.fill = neg_fill
            if ci >= 6 and ci <= 14:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right")

    tot_r = len(balance_rows) + 2
    ws.cell(row=tot_r, column=2, value=f"ИТОГО ({len(balance_rows)} поз.) {title_note}".strip())
    for ci in range(1, len(headers) + 1):
        c = ws.cell(row=tot_r, column=ci)
        c.fill = tot_fill
        c.font = tot_font
        c.border = border
        if ci in (8, 10, 12, 14) and balance_rows:
            col_l = get_column_letter(ci)
            c.value = f"=SUM({col_l}2:{col_l}{tot_r - 1})"
            c.number_format = "#,##0.00"
            c.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "C2"
    wb.save(filepath)


def export_movements_to_excel(move_rows, filepath):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Что и когда"

    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = [
        "Поставщик", "Дата", "Накладная", "MATART", "Наименование",
        "НДС", "Цена", "Ц с НДС", "Кол-во", "Сумма", "Комментарий", "Вид",
    ]
    widths = [20, 12, 22, 18, 40, 8, 11, 11, 11, 13, 28, 14]
    for ci, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=ci, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 24

    for ri, r in enumerate(move_rows, start=2):
        vals = [
            clean_str(r.get("supplier_name")),
            format_date_obj(parse_db_date(r.get("doc_date"))),
            clean_str(r.get("doc_key_disp")),
            clean_str(r.get("matart")),
            clean_str(r.get("matname")),
            _to_float(r.get("vat_coef"), 1.0),
            _to_float(r.get("price"), 0.0),
            _to_float(r.get("price_vat"), 0.0),
            _to_float(r.get("qty"), 0.0),
            _to_float(r.get("line_sum"), 0.0),
            clean_str(r.get("comment")),
            clean_str(r.get("vid_disp")),
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=ri, column=ci, value=v)
            c.font = body_font
            c.border = border
            if ci in (6, 7, 8, 9, 10):
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "A2"
    wb.save(filepath)


def parse_1c_excel_invoice(filepath: str):
    """
    Читает Excel-файл накладной/остатков из 1С или от поставщика и сопоставляет строки
    с `CCALC.NOM` (по MATART, Артикул 1С и словарю SUPPLIER_NOM_MAP).
    """
    import openpyxl

    wb = openpyxl.load_workbook(str(filepath), read_only=True, data_only=True)
    try:
        ws = wb.active
        all_rows = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()

    if not all_rows:
        return []

    hdr_idx = None
    col_map = {}
    for ri, row in enumerate(all_rows[:25]):
        lows = [_norm_spaces(x) for x in row]
        c_art = next((i for i, t in enumerate(lows) if any(k in t for k in ("matart", "артикул", "код"))), None)
        c_name = next((i for i, t in enumerate(lows) if any(k in t for k in ("наименован", "товар", "номенклат", "matname"))), None)
        c_qty = next((i for i, t in enumerate(lows) if any(k in t for k in ("кол-во", "количеств", "остаток", "qty"))), None)
        c_price = next((i for i, t in enumerate(lows) if "цен" in t or "price" in t), None)
        if c_qty is not None and (c_art is not None or c_name is not None):
            hdr_idx = ri
            col_map = {"art": c_art, "name": c_name, "qty": c_qty, "price": c_price}
            break

    if hdr_idx is None:
        raise ValueError("Не удалось определить строку заголовков таблицы (нужны колонки Артикул/Наименование и Кол-во).")

    nom_list = fetch_nom_catalog()
    by_matart = {n["matart"].lower(): n for n in nom_list}
    by_art1c = {n["art_1c"].lower(): n for n in nom_list if n.get("art_1c")}
    sup_map_rows = fetch_supplier_nom_map()
    by_ext_code = {clean_str(r.get("ext_code")).lower(): r for r in sup_map_rows if clean_str(r.get("ext_code"))}

    parsed = []
    for row in all_rows[hdr_idx + 1:]:
        def _cell(k):
            idx = col_map.get(k)
            return row[idx] if (idx is not None and idx < len(row)) else None

        ext_art = clean_str(_cell("art"))
        ext_name = clean_str(_cell("name"))
        qty = _to_float(_cell("qty"), 0.0)
        price = _to_float(_cell("price"), 0.0)
        if not ext_art and not ext_name:
            continue
        if abs(qty) < 1e-9:
            continue

        matched_nom = None
        coef = 1.0
        if ext_art.lower() in by_matart:
            matched_nom = by_matart[ext_art.lower()]
        elif ext_art.lower() in by_art1c:
            matched_nom = by_art1c[ext_art.lower()]
        elif ext_art.lower() in by_ext_code:
            sm = by_ext_code[ext_art.lower()]
            matched_nom = by_matart.get(clean_str(sm.get("nom_matart")).lower())
            coef = _to_float(sm.get("coef_to_stock"), 1.0) or 1.0

        parsed.append({
            "supplier_art": ext_art,
            "supplier_name": ext_name,
            "matart": matched_nom["matart"] if matched_nom else "",
            "matname": matched_nom["matname"] if matched_nom else ext_name,
            "edizm": matched_nom["edizm"] if matched_nom else "",
            "qty": round(qty * coef, 4),
            "price": round(price / coef if (coef and coef != 1.0 and price > 0) else price, 4),
            "vat_coef": 1.0,
            "coef": coef,
            "matched": matched_nom is not None,
        })
    return parsed
