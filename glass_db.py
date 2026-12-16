# -*- coding: utf-8 -*-
"""
Модуль 15: glass_db.py (Версия 6.4 — выбор по Заявка № из LIST1 + RASKROI по убыванию)
Слой БД для раскроя стекла, сэндвича и дистанционных рамок:
- Справочники CCALC.GLASS_MATERIALS и CCALC.GLASS_FORMULAS (CRUD + импорт Excel)
- Дополнение таблицы раскроя ПВХ CCALC.RASKROI (GLASS_SAVED, GLASS_METHODS_JSON, GLASS_SAVED_AT)
- Таблицы выгрузки под «Задания в цех»:
    * CCALC.GLASS_RASKROI_JOBS    (шапка, кол-во/площадь СП, зафиксированные способы)
    * CCALC.GLASS_RASKROI_SHEETS  (карты листов: детали, арфы, резы X/Y/Z, остатки)
    * CCALC.GLASS_RASKROI_ITEMS   (плоский список заготовок с адресами арф)
    * CCALC.GLASS_RASKROI_SPACERS (задание на резку дистанционных рамок с привязкой к арфам)
- Распределение стекол по 2 арфам × 60 мест и извлечение дистанционных рамок из SPNAME.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from config_db import SRC_DB, clean_str, connect_db
from glass_engine import (
    CutItem,
    CutLine,
    MethodResult,
    PlacedItem,
    RemnantRect,
    SheetPlan,
)

# Параметры арф в цеху по умолчанию
DEFAULT_HARP_COUNT = 2
DEFAULT_HARP_SLOTS = 60

# 13 стандартных материалов (4S и 6S помечены split_by_color = 1)
DEFAULT_MATERIALS: list[tuple[str, str, int, int, int, int, int, int, int, int]] = [
    # code, name, sheet_w, sheet_h, trim_mm, min_waste_mm, allow_rotate, remnant_min_mm, is_sandwich, split_by_color
    ("4",   "Стекло 4 мм",                  3210, 2250, 20, 20, 1, 500, 0, 0),
    ("4i",  "Стекло 4 мм энерго",           3210, 2250, 20, 20, 1, 500, 0, 0),
    ("4S",  "Стекло 4 мм мультифункционал", 3210, 2250, 20, 20, 1, 500, 0, 1),
    ("4m",  "Стекло 4 мм мат",              3210, 2250, 20, 20, 1, 500, 0, 0),
    ("4k",  "Стекло 4 мм кризет",           3210, 2250, 20, 20, 1, 500, 0, 0),
    ("4t",  "Стекло 4 мм тонированное",     3210, 2250, 20, 20, 1, 500, 0, 0),
    ("4z",  "Стекло 4 мм зеркало",          3210, 2250, 20, 20, 1, 500, 0, 0),
    ("6",   "Стекло 6 мм",                  3210, 2250, 20, 25, 1, 500, 0, 0),
    ("6i",  "Стекло 6 мм энерго",           3210, 2250, 20, 25, 1, 500, 0, 0),
    ("6S",  "Стекло 6 мм мультифункционал", 3210, 2250, 20, 25, 1, 500, 0, 1),
    ("6t",  "Стекло 6 мм тонированное",     3210, 2250, 20, 25, 1, 500, 0, 0),
    ("S24", "Сендвич 24 мм (белый)",        3210, 2250,  0,  0, 1, 400, 1, 0),
    ("S32", "Сендвич 32 мм (белый)",        3210, 2250,  0,  0, 1, 400, 1, 0),
]

EXCEL_FORMULA_FIXES: dict[str, tuple[str, str, str, str]] = {
    "*ТР 32 ( 4солар-24тр-4)-1к-":              ("4S", "0",  "4",  "0"),
    "* 24 ( 4-14-6 тон) -1к-":                  ("6t", "0",  "4",  "0"),
    "* 24 ( 4-6-4-6-4 нап) -2к-":               ("4",  "4",  "0",  "0"),
    "* 50 ( 6-10-4-12-4-10-4i )-2к-":           ("4i", "4",  "4",  "6"),
    "* 26 Стеклоп( 4солар -18-4) -1к-":         ("4S", "0",  "4",  "0"),
    "* 32 ( 4энерго-8-4риф-12-4 солар )-2к-":   ("4S", "4k", "4i", "0"),
    "* 32 ( 4энерго-8-4сатин-12-4солар)-2к-":   ("4S", "4m", "4i", "0"),
    "* 32 ( 6-22-4 солар)-1к-":                 ("4S", "0",  "6",  "0"),
    "* 40 ( 4солар-12-6-12-6 )-2к-":            ("4S", "6",  "6",  "0"),
    "* 40 ( 6солар-12-4-12-6)-2к-":             ("6",  "4",  "6S", "0"),
    "* 42 ( 4солар-14-4-14-6 )-2к-":            ("4S", "4",  "6",  "0"),
}

SEED_EXTRA_FORMULAS: list[tuple[str, int, str, str, str, str, str]] = [
    ("* 24 Сендвич 24 мм",                            0, "S24", "0",  "0",  "0", "Белый сэндвич 24"),
    ("* 32 Сендвич 32 мм.",                           0, "S32", "0",  "0",  "0", "Белый сэндвич 32"),
    ("* 24 Сендвич 2 ст.ламинат",                     1, "0",   "0",  "0",  "0", "Небелый сэндвич"),
    ("* 24 Сендвич 1 ст.ламинат",                     1, "0",   "0",  "0",  "0", "Небелый сэндвич"),
    ("* 32 Сендвич 32 мм.2 ст лам",                   1, "0",   "0",  "0",  "0", "Небелый сэндвич"),
    ("* 24 Сендвич-панель с ранилой",                 1, "0",   "0",  "0",  "0", "Небелый сэндвич"),
    ("* 32 Сендвич-панель 1ст.лам.",                  1, "0",   "0",  "0",  "0", "Небелый сэндвич"),
    ("* 32 ( 4тон -24-4 солар)-1к-",                  0, "4S",  "0",  "4t", "0", "Из аудита BASE6"),
    ("* 32 ( 4тон бронь 300мк-24-4)-2к-",             0, "4",   "0",  "4t", "0", "4 тон бронь 300мк = 4t"),
    ("* 16 ( 4-8-4) -1к-",                            0, "4",   "0",  "4",  "0", "Из аудита BASE6"),
    ("* 32 ( 4тон бронь 336мк-10-4-10-4энерго)-2к-",  0, "4i",  "4",  "4t", "0", "4 тон бронь = 4t"),
    ("* 50 ( 4сол-16-4-22-4i )-2к-",                  0, "4S",  "4",  "4i", "0", "Из аудита BASE6"),
    ("* 24 ( 4солар-16-4тон)-1к-",                    0, "4S",  "0",  "4t", "0", "Из аудита BASE6"),
    ("24 (4защ.пл. 4mil (112 мкм)-16-4i)",            0, "4i",  "0",  "4",  "0", "Защ. пленка на 4мм"),
    ("* 32 ( 4тон бронь 300мк-24-4мат)-2к-",          0, "4m",  "0",  "4t", "0", "4 тон бронь 300мк = 4t"),
    ("* 42 ( 6триплекс-12-4-16-4солар)-2к-",          0, "4S",  "4",  "0",  "0", "Триплекс не кроим"),
    ("* 32 ( 4солар-10-4риф зак-10-4зерк)-2к-",       0, "4S",  "0",  "4z", "0", "Закаленное не кроим, 4зерк=4z"),
    ("* 6 Стекло-6 мм-c-",                            0, "6",   "0",  "0",  "0", "Одиночное 6мм"),
    ("* 32 ( 4тон бронь 300мк-10-4-10-4энерго)-2к-",  0, "4i",  "4",  "4t", "0", "4 тон бронь 300мк = 4t"),
]


@dataclass
class MaterialParam:
    code: str
    name: str
    sheet_w: int
    sheet_h: int
    trim_mm: int
    min_waste_mm: int
    allow_rotate: bool
    remnant_min_mm: int
    is_sandwich: bool
    split_by_color: bool = False


@dataclass
class FormulaRule:
    spname: str
    skip_cut: bool
    g1: str
    g2: str
    g3: str
    g4: str
    comment: str = ""

    def active_layers(self) -> list[tuple[str, str]]:
        out: list[tuple[str, str]] = []
        for label, code in (("1", self.g1), ("С", self.g2), ("2", self.g3), ("4", self.g4)):
            c = code.strip()
            if c and c != "0":
                out.append((label, c))
        return out


@dataclass
class RawGlassPiece:
    zaknum: str
    konnum: str
    rama_id: str
    spname: str
    base_code: str
    batch_code: str
    color_name: str
    layer: str
    w: int
    h: int
    raw_l: float
    raw_h: float
    igu_uid: int = 0
    harp_no: int = 0
    harp_slot: int = 0
    harp_label: str = ""
    is_sandwich: bool = False


@dataclass
class SpacerPiece:
    igu_uid: int
    zaknum: str
    konnum: str
    rama_id: str
    spname: str
    chamber_no: int
    spacer_code: str
    spacer_width_mm: int
    is_warm_edge: bool
    igu_w_mm: int
    igu_h_mm: int
    perimeter_mm: int
    harp_no: int
    harp_slot: int
    harp_label: str


@dataclass
class SkippedEntry:
    zaknum: str
    konnum: str
    spname: str
    l_mm: int
    h_mm: int
    kolvo: int
    reason: str


@dataclass
class DecomposeResult:
    pieces: list[RawGlassPiece] = field(default_factory=list)
    spacers: list[SpacerPiece] = field(default_factory=list)
    skipped: list[SkippedEntry] = field(default_factory=list)
    unknown: dict[str, int] = field(default_factory=dict)
    igu_count: int = 0
    igu_area_m2: float = 0.0
    sandwich_count: int = 0
    sandwich_area_m2: float = 0.0
    used_harp_slots: int = 0
    max_harp_no: int = 0
    harp_overflow: bool = False


@dataclass
class ProfileBatch:
    raskroi_num: str
    zaknums: list[str]
    order_count: int
    glass_saved: bool = False


@dataclass
class LoadedGlassRaskroi:
    raskroi_num: str
    saved_at: str
    zaknums: list[str]
    igu_count: int
    igu_area_m2: float
    sandwich_count: int
    sandwich_area_m2: float
    harp_mode: str
    used_harp_slots: int
    max_harp_no: int
    methods_map: dict[str, str]
    active_result_by_batch: dict[str, MethodResult]
    base_code_by_batch: dict[str, str]
    spacers: list[SpacerPiece]


def round_math(val: Any) -> int:
    """Строгое математическое округление до целого (0.5 -> вверх)."""
    return int(Decimal(str(val)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def normalize_glass_code(code: Any) -> str:
    s = clean_str(code)
    if not s or s == "0":
        return "0"
    if s == "4s":
        return "4S"
    if s == "6s":
        return "6S"
    if s == "4m0":
        return "4m"
    if s.lower() == "4z":
        return "4z"
    return s


def normalize_solar_color(colorname: str, spname: str = "") -> str:
    c = re.sub(r"\s+", " ", clean_str(colorname)).strip()
    if c:
        return c[:1].upper() + c[1:]
    low = spname.lower()
    for kw, label in (
        ("нейтр", "Нейтральный"),
        ("бронз", "Бронза"),
        ("серебр", "Серебро"),
        ("золот", "Золото"),
        ("син", "Синий"),
        ("голуб", "Голубой"),
        ("зел", "Зеленый"),
        ("граф", "Графит"),
        ("сер", "Серый"),
    ):
        if kw in low:
            return label
    return "без цвета"


def should_auto_skip(spname: str) -> str | None:
    low = spname.strip().lower()
    if not low:
        return "Пустое SPNAME"
    if low.endswith("-z-"):
        return "Исключение: оканчивается на -z-"
    if "факт" in low:
        return "Исключение: содержит 'факт'"
    return None


def extract_spacers_from_spname(spname: str) -> list[tuple[str, int, bool]]:
    """
    Извлекает дистанционные рамки из формулы SPNAME:
    возвращает [(код_рамки, ширина_мм, признак_теплой_рамки)].
    Примеры:
      '* 24 (  4-16-4)-1к-' -> [('16', 16, False)]
      '* 32 (  4солар-10-4-10-4)-2к-' -> [('10', 10, False), ('10', 10, False)]
      '*ТР 24 ( 4-16тр-4) -1к-' -> [('16тр', 16, True)]
    """
    s = spname.strip()
    low = s.lower()
    if any(k in low for k in ("сендв", "сэндв", "стекло-4", "стекло-6", "стекло 4", "стекло солар")):
        return []
    i1 = s.find("(")
    i2 = s.rfind(")")
    if i1 != -1 and i2 > i1:
        core = re.sub(r"\([^()]*\)", "", s[i1 + 1 : i2])
    else:
        core = s
    parts = [p.strip() for p in re.split(r"\s*-\s*", core) if p.strip()]
    if len(parts) not in (3, 5, 7):
        return []
    out: list[tuple[str, int, bool]] = []
    for tok in parts[1::2]:
        m = re.match(r"^(\d+)", tok)
        w_mm = int(m.group(1)) if m else 0
        is_warm = any(k in tok.lower() for k in ("тр", "tss", "тсс", "warm"))
        out.append((tok, w_mm, is_warm))
    return out


def _resolve_table(cursor: Any, db_name: str, target: str) -> str | None:
    cursor.execute(
        """
        SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES
        WHERE TABLE_SCHEMA = %s AND LOWER(TABLE_NAME) = LOWER(%s)
        LIMIT 1
        """,
        (db_name, target),
    )
    row = cursor.fetchone()
    return str(row[0]) if row else None


def _get_columns(cursor: Any, table_name: str) -> dict[str, str]:
    cursor.execute(f"SHOW COLUMNS FROM `{table_name}`")
    return {str(r[0]).lower(): str(r[0]) for r in cursor.fetchall()}


def ensure_glass_tables() -> None:
    """Создает/мигрирует справочники стекла, колонки в RASKROI и таблицы выгрузки под «Задания в цех»."""
    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        # 1. Справочник материалов
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS GLASS_MATERIALS (
                code           VARCHAR(16)  NOT NULL PRIMARY KEY,
                name           VARCHAR(120) NOT NULL,
                sheet_w        INT          NOT NULL DEFAULT 3210,
                sheet_h        INT          NOT NULL DEFAULT 2250,
                trim_mm        INT          NOT NULL DEFAULT 20,
                min_waste_mm   INT          NOT NULL DEFAULT 20,
                allow_rotate   TINYINT(1)   NOT NULL DEFAULT 1,
                remnant_min_mm INT          NOT NULL DEFAULT 500,
                is_sandwich    TINYINT(1)   NOT NULL DEFAULT 0,
                split_by_color TINYINT(1)   NOT NULL DEFAULT 0
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """
        )
        m_cols = _get_columns(cur, "GLASS_MATERIALS")
        if "split_by_color" not in m_cols:
            cur.execute("ALTER TABLE GLASS_MATERIALS ADD COLUMN split_by_color TINYINT(1) NOT NULL DEFAULT 0")
            cur.execute("UPDATE GLASS_MATERIALS SET split_by_color = 1 WHERE code IN ('4S', '6S')")

        # 2. Справочник формул SPNAME
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS GLASS_FORMULAS (
                spname   VARCHAR(255) NOT NULL PRIMARY KEY,
                skip_cut TINYINT(1)   NOT NULL DEFAULT 0,
                g1       VARCHAR(16)  NOT NULL DEFAULT '0',
                g2       VARCHAR(16)  NOT NULL DEFAULT '0',
                g3       VARCHAR(16)  NOT NULL DEFAULT '0',
                g4       VARCHAR(16)  NOT NULL DEFAULT '0',
                comment  VARCHAR(255) NOT NULL DEFAULT ''
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """
        )

        # 3. Дополнение таблицы раскроя ПВХ (CCALC.RASKROI) колонками фиксации раскроя СП
        raskroi_tbl = _resolve_table(cur, SRC_DB, "RASKROI")
        if raskroi_tbl:
            r_cols = _get_columns(cur, raskroi_tbl)
            if "glass_saved" not in r_cols:
                cur.execute(f"ALTER TABLE `{raskroi_tbl}` ADD COLUMN `GLASS_SAVED` TINYINT(1) NOT NULL DEFAULT 0")
            if "glass_methods_json" not in r_cols:
                cur.execute(f"ALTER TABLE `{raskroi_tbl}` ADD COLUMN `GLASS_METHODS_JSON` TEXT DEFAULT NULL")
            if "glass_saved_at" not in r_cols:
                cur.execute(f"ALTER TABLE `{raskroi_tbl}` ADD COLUMN `GLASS_SAVED_AT` DATETIME DEFAULT NULL")

        # 4. Шапка сохраненного раскроя стекла (1-к-1 с RASKROI_NUM)
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS GLASS_RASKROI_JOBS (
                raskroi_num        VARCHAR(32)  NOT NULL PRIMARY KEY,
                saved_at           DATETIME     NOT NULL,
                zaknums_json       TEXT         NOT NULL,
                igu_count          INT          NOT NULL DEFAULT 0,
                igu_area_m2        DOUBLE       NOT NULL DEFAULT 0,
                sandwich_count     INT          NOT NULL DEFAULT 0,
                sandwich_area_m2   DOUBLE       NOT NULL DEFAULT 0,
                total_pieces       INT          NOT NULL DEFAULT 0,
                total_sheets       INT          NOT NULL DEFAULT 0,
                waste_clean_pct    DOUBLE       NOT NULL DEFAULT 0,
                waste_with_rem_pct DOUBLE       NOT NULL DEFAULT 0,
                remnants_area_m2   DOUBLE       NOT NULL DEFAULT 0,
                harp_mode          VARCHAR(20)  NOT NULL DEFAULT 'per_igu',
                harp_slots         INT          NOT NULL DEFAULT 60,
                used_harp_slots    INT          NOT NULL DEFAULT 0,
                max_harp_no        INT          NOT NULL DEFAULT 0,
                methods_json       TEXT         NOT NULL,
                summary_json       MEDIUMTEXT   NOT NULL
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """
        )

        # 5. Карты раскроя листов (для печати карт в «Заданиях в цех»)
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS GLASS_RASKROI_SHEETS (
                id                 INT AUTO_INCREMENT PRIMARY KEY,
                raskroi_num        VARCHAR(32)  NOT NULL,
                batch_code         VARCHAR(64)  NOT NULL,
                base_code          VARCHAR(16)  NOT NULL,
                method_key         VARCHAR(32)  NOT NULL,
                method_name        VARCHAR(120) NOT NULL,
                sheet_idx          INT          NOT NULL,
                sheet_w            INT          NOT NULL,
                sheet_h            INT          NOT NULL,
                trim_mm            INT          NOT NULL,
                pieces_count       INT          NOT NULL,
                waste_clean_pct    DOUBLE       NOT NULL,
                waste_with_rem_pct DOUBLE       NOT NULL,
                placements_json    MEDIUMTEXT   NOT NULL,
                cuts_json          MEDIUMTEXT   NOT NULL,
                remnants_json      TEXT         NOT NULL,
                INDEX idx_grs_rnum (raskroi_num),
                INDEX idx_grs_rnum_batch (raskroi_num, batch_code)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """
        )

        # 6. Плоский реестр всех вырезаемых стекол/сэндвича с арфами (для этикеток и комплектации)
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS GLASS_RASKROI_ITEMS (
                id          INT AUTO_INCREMENT PRIMARY KEY,
                raskroi_num VARCHAR(32)  NOT NULL,
                igu_uid     INT          NOT NULL DEFAULT 0,
                zaknum      VARCHAR(64)  NOT NULL,
                konnum      VARCHAR(64)  NOT NULL,
                rama_id     VARCHAR(32)  NOT NULL DEFAULT '',
                spname      VARCHAR(255) NOT NULL,
                color_name  VARCHAR(64)  NOT NULL DEFAULT '',
                batch_code  VARCHAR(64)  NOT NULL,
                base_code   VARCHAR(16)  NOT NULL,
                layer       VARCHAR(8)   NOT NULL,
                w_mm        INT          NOT NULL,
                h_mm        INT          NOT NULL,
                sheet_idx   INT          NOT NULL,
                x_mm        INT          NOT NULL,
                y_mm        INT          NOT NULL,
                placed_w    INT          NOT NULL,
                placed_h    INT          NOT NULL,
                rotated     TINYINT(1)   NOT NULL DEFAULT 0,
                harp_no     INT          NOT NULL DEFAULT 0,
                harp_slot   INT          NOT NULL DEFAULT 0,
                harp_label  VARCHAR(24)  NOT NULL DEFAULT '',
                is_sandwich TINYINT(1)   NOT NULL DEFAULT 0,
                INDEX idx_gri_rnum (raskroi_num),
                INDEX idx_gri_harp (raskroi_num, harp_no, harp_slot)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """
        )

        # 7. Задание на резку дистанционных рамок (для «Заданий в цех»)
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS GLASS_RASKROI_SPACERS (
                id              INT AUTO_INCREMENT PRIMARY KEY,
                raskroi_num     VARCHAR(32)  NOT NULL,
                igu_uid         INT          NOT NULL DEFAULT 0,
                zaknum          VARCHAR(64)  NOT NULL,
                konnum          VARCHAR(64)  NOT NULL,
                rama_id         VARCHAR(32)  NOT NULL DEFAULT '',
                spname          VARCHAR(255) NOT NULL,
                chamber_no      INT          NOT NULL,
                spacer_code     VARCHAR(24)  NOT NULL,
                spacer_width_mm INT          NOT NULL,
                is_warm_edge    TINYINT(1)   NOT NULL DEFAULT 0,
                igu_w_mm        INT          NOT NULL,
                igu_h_mm        INT          NOT NULL,
                perimeter_mm    INT          NOT NULL,
                harp_no         INT          NOT NULL DEFAULT 0,
                harp_slot       INT          NOT NULL DEFAULT 0,
                harp_label      VARCHAR(24)  NOT NULL DEFAULT '',
                INDEX idx_grsp_rnum (raskroi_num),
                INDEX idx_grsp_code (raskroi_num, spacer_code)
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """
        )

        cur.executemany(
            """
            INSERT IGNORE INTO GLASS_MATERIALS
            (code, name, sheet_w, sheet_h, trim_mm, min_waste_mm, allow_rotate, remnant_min_mm, is_sandwich, split_by_color)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            """,
            DEFAULT_MATERIALS,
        )
        cur.executemany(
            """
            INSERT IGNORE INTO GLASS_FORMULAS (spname, skip_cut, g1, g2, g3, g4, comment)
            VALUES (%s, %s, %s, %s, %s, %s, %s)
            """,
            SEED_EXTRA_FORMULAS,
        )
        conn.commit()
    finally:
        cur.close()
        conn.close()


def import_formulas_from_excel(xlsx_path: str | Path) -> tuple[int, int]:
    try:
        import openpyxl
    except ImportError as exc:
        raise RuntimeError("Для импорта из Excel нужен пакет openpyxl (pip install openpyxl).") from exc

    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    ws = wb.active

    rows_to_upsert: list[tuple[str, int, str, str, str, str, str]] = []
    fixed_cnt = 0

    for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if idx == 1 or not row or not row[0]:
            continue
        spname = clean_str(row[0])
        if not spname:
            continue

        if spname in EXCEL_FORMULA_FIXES:
            g1, g2, g3, g4 = EXCEL_FORMULA_FIXES[spname]
            comment = "Импорт Excel (исправлена опечатка)"
            fixed_cnt += 1
        else:
            raw_1 = normalize_glass_code(row[1] if len(row) > 1 else "0")
            raw_c = normalize_glass_code(row[2] if len(row) > 2 else "0")
            raw_2 = normalize_glass_code(row[3] if len(row) > 3 else "0")
            g1, g2, g3, g4 = raw_1, raw_c, raw_2, "0"
            if (len(row) > 1 and clean_str(row[1]) != raw_1) or (len(row) > 3 and clean_str(row[3]) != raw_2):
                fixed_cnt += 1
            comment = "Импорт Excel"

        rows_to_upsert.append((spname, 0, g1, g2, g3, g4, comment))

    conn = connect_db(SRC_DB)
    cur = conn.cursor()
    try:
        cur.executemany(
            """
            INSERT INTO GLASS_FORMULAS (spname, skip_cut, g1, g2, g3, g4, comment)
            VALUES (%s, %s, %s, %s, %s, %s, %s)
            ON DUPLICATE KEY UPDATE
                skip_cut = VALUES(skip_cut),
                g1 = VALUES(g1),
                g2 = VALUES(g2),
                g3 = VALUES(g3),
                g4 = VALUES(g4),
                comment = VALUES(comment)
            """,
            rows_to_upsert,
        )
        conn.commit()
    finally:
        cur.close()
        conn.close()

    return len(rows_to_upsert), fixed_cnt


def load_materials() -> dict[str, MaterialParam]:
    conn = connect_db(SRC_DB)
    cur = conn.cursor()
    try:
        cur.execute(
            """
            SELECT code, name, sheet_w, sheet_h, trim_mm, min_waste_mm,
                   allow_rotate, remnant_min_mm, is_sandwich, split_by_color
            FROM GLASS_MATERIALS
            ORDER BY is_sandwich ASC, code ASC
            """
        )
        out: dict[str, MaterialParam] = {}
        for r in cur.fetchall():
            mp = MaterialParam(
                code=str(r[0]),
                name=str(r[1]),
                sheet_w=int(r[2]),
                sheet_h=int(r[3]),
                trim_mm=int(r[4]),
                min_waste_mm=int(r[5]),
                allow_rotate=bool(r[6]),
                remnant_min_mm=int(r[7]),
                is_sandwich=bool(r[8]),
                split_by_color=bool(r[9]),
            )
            out[mp.code] = mp
        return out
    finally:
        cur.close()
        conn.close()


def save_materials(materials: list[MaterialParam]) -> None:
    conn = connect_db(SRC_DB)
    cur = conn.cursor()
    try:
        cur.executemany(
            """
            INSERT INTO GLASS_MATERIALS
            (code, name, sheet_w, sheet_h, trim_mm, min_waste_mm, allow_rotate, remnant_min_mm, is_sandwich, split_by_color)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            ON DUPLICATE KEY UPDATE
                name = VALUES(name),
                sheet_w = VALUES(sheet_w),
                sheet_h = VALUES(sheet_h),
                trim_mm = VALUES(trim_mm),
                min_waste_mm = VALUES(min_waste_mm),
                allow_rotate = VALUES(allow_rotate),
                remnant_min_mm = VALUES(remnant_min_mm),
                is_sandwich = VALUES(is_sandwich),
                split_by_color = VALUES(split_by_color)
            """,
            [
                (
                    m.code, m.name, m.sheet_w, m.sheet_h, m.trim_mm,
                    m.min_waste_mm, int(m.allow_rotate), m.remnant_min_mm,
                    int(m.is_sandwich), int(m.split_by_color),
                )
                for m in materials
            ],
        )
        conn.commit()
    finally:
        cur.close()
        conn.close()


def load_formulas() -> dict[str, FormulaRule]:
    conn = connect_db(SRC_DB)
    cur = conn.cursor()
    try:
        cur.execute("SELECT spname, skip_cut, g1, g2, g3, g4, comment FROM GLASS_FORMULAS ORDER BY spname ASC")
        out: dict[str, FormulaRule] = {}
        for r in cur.fetchall():
            fr = FormulaRule(
                spname=str(r[0]).strip(),
                skip_cut=bool(r[1]),
                g1=str(r[2]).strip(),
                g2=str(r[3]).strip(),
                g3=str(r[4]).strip(),
                g4=str(r[5]).strip(),
                comment=clean_str(r[6]),
            )
            out[fr.spname] = fr
        return out
    finally:
        cur.close()
        conn.close()


def save_formula_rules(rules: list[FormulaRule], rename_from: str | None = None) -> None:
    conn = connect_db(SRC_DB)
    cur = conn.cursor()
    try:
        if rename_from and rules and rename_from.strip() != rules[0].spname.strip():
            cur.execute("DELETE FROM GLASS_FORMULAS WHERE spname = %s", (rename_from.strip(),))
        cur.executemany(
            """
            INSERT INTO GLASS_FORMULAS (spname, skip_cut, g1, g2, g3, g4, comment)
            VALUES (%s, %s, %s, %s, %s, %s, %s)
            ON DUPLICATE KEY UPDATE
                skip_cut = VALUES(skip_cut),
                g1 = VALUES(g1),
                g2 = VALUES(g2),
                g3 = VALUES(g3),
                g4 = VALUES(g4),
                comment = VALUES(comment)
            """,
            [
                (r.spname.strip(), int(r.skip_cut), r.g1, r.g2, r.g3, r.g4, r.comment)
                for r in rules
            ],
        )
        conn.commit()
    finally:
        cur.close()
        conn.close()


def delete_formula_rule(spname: str) -> None:
    conn = connect_db(SRC_DB)
    cur = conn.cursor()
    try:
        cur.execute("DELETE FROM GLASS_FORMULAS WHERE spname = %s", (spname.strip(),))
        conn.commit()
    finally:
        cur.close()
        conn.close()


def get_profile_raskroi_batches(limit: int = 150) -> list[ProfileBatch]:
    """
    Возвращает список производственных заявок по убыванию номера (объединение
    CCALC.LIST1.заявка NOT IN (0, 999), CCALC.RASKROI.RASKROI_NUM и GLASS_RASKROI_JOBS).
    """
    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        saved_nums: set[str] = set()
        if _resolve_table(cur, SRC_DB, "GLASS_RASKROI_JOBS"):
            cur.execute("SELECT raskroi_num FROM GLASS_RASKROI_JOBS")
            saved_nums = {clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])}

        by_num: dict[int, set[str]] = {}

        # 1. Все производственные заявки из CCALC.LIST1 (кроме 0 и 999, без алюминия)
        l1_tbl = _resolve_table(cur, SRC_DB, "LIST1")
        if l1_tbl:
            l1_cols = _get_columns(cur, l1_tbl)
            z_col = l1_cols.get("заказчи") or l1_cols.get("заказчик") or l1_cols.get("zaknum")
            zay_col = l1_cols.get("заявка")
            prof_col = l1_cols.get("проф")
            if z_col and zay_col:
                p_expr = f"COALESCE(`{prof_col}`, '')" if prof_col else "''"
                cur.execute(
                    f"SELECT `{zay_col}`, `{z_col}`, {p_expr} FROM `{l1_tbl}` "
                    f"WHERE `{zay_col}` IS NOT NULL AND `{z_col}` IS NOT NULL AND TRIM(`{z_col}`) <> ''"
                )
                for raw_zay, raw_zk, raw_prof in cur.fetchall():
                    if clean_str(raw_prof).lower() in ("ав", "алюминий"):
                        continue
                    s_zay = clean_str(raw_zay)
                    if s_zay.endswith(".0"):
                        s_zay = s_zay[:-2]
                    if not s_zay.isdigit():
                        continue
                    znum = int(s_zay)
                    if znum in (0, 999):
                        continue
                    zk = clean_str(raw_zk)
                    if zk:
                        by_num.setdefault(znum, set()).add(zk)

        # 2. Сохранённые раскрои профиля CCALC.RASKROI
        rtbl = _resolve_table(cur, SRC_DB, "RASKROI")
        if rtbl:
            rcols = _get_columns(cur, rtbl)
            r_col = rcols.get("raskroi_num") or rcols.get("raskroy_num") or rcols.get("num")
            z_col = rcols.get("zaknum") or rcols.get("zakaz") or rcols.get("order_num")
            if r_col and z_col:
                cur.execute(
                    f"""
                    SELECT `{r_col}`, GROUP_CONCAT(DISTINCT `{z_col}` ORDER BY `{z_col}` SEPARATOR ',')
                    FROM `{rtbl}`
                    WHERE `{r_col}` IS NOT NULL AND TRIM(CAST(`{r_col}` AS CHAR)) <> ''
                      AND `{z_col}` IS NOT NULL AND TRIM(CAST(`{z_col}` AS CHAR)) <> ''
                    GROUP BY `{r_col}`
                    """
                )
                for rnum, z_str in cur.fetchall():
                    rn = clean_str(rnum)
                    if rn.endswith(".0"):
                        rn = rn[:-2]
                    if not rn.isdigit():
                        continue
                    znum = int(rn)
                    if znum in (0, 999):
                        continue
                    z_set = by_num.setdefault(znum, set())
                    for z in str(z_str or "").split(","):
                        zc = clean_str(z)
                        if zc:
                            z_set.add(zc)

        batches: list[ProfileBatch] = []
        for znum in sorted(by_num.keys(), reverse=True)[:int(limit)]:
            rn = str(znum)
            z_list = sorted(by_num[znum])
            batches.append(
                ProfileBatch(
                    raskroi_num=rn,
                    zaknums=z_list,
                    order_count=len(z_list),
                    glass_saved=(rn in saved_nums),
                )
            )
        return batches
    finally:
        cur.close()
        conn.close()


def resolve_raskroi_num_for_orders(zaknums: list[str]) -> tuple[str | None, list[str]]:
    """
    Определяет номер Заявки № (RASKROI_NUM) для переданных заказов:
      1) Сначала проверяет CCALC.RASKROI;
      2) Если там ещё нет — проверяет CCALC.LIST1.заявка (исключая 0 и 999).
    Возвращает: (единый_номер_или_None, список_найденных_номеров).
    """
    clean_z = sorted({clean_str(z) for z in zaknums if clean_str(z)})
    if not clean_z:
        return None, []
    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        ph = ", ".join(["%s"] * len(clean_z))

        # 1. Проверка в CCALC.RASKROI
        tbl = _resolve_table(cur, SRC_DB, "RASKROI")
        if tbl:
            cols = _get_columns(cur, tbl)
            r_col = cols.get("raskroi_num") or cols.get("raskroy_num") or cols.get("num")
            z_col = cols.get("zaknum") or cols.get("zakaz") or cols.get("order_num")
            if r_col and z_col:
                cur.execute(
                    f"SELECT DISTINCT `{r_col}` FROM `{tbl}` WHERE `{z_col}` IN ({ph}) AND `{r_col}` IS NOT NULL",
                    tuple(clean_z),
                )
                found = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]
                if found:
                    return (found[0] if len(found) == 1 else None), found

        # 2. Резерв: проверка номера заявки в CCALC.LIST1
        l1_tbl = _resolve_table(cur, SRC_DB, "LIST1")
        if l1_tbl:
            l1_cols = _get_columns(cur, l1_tbl)
            z_col = l1_cols.get("заказчи") or l1_cols.get("заказчик") or l1_cols.get("zaknum")
            zay_col = l1_cols.get("заявка")
            if z_col and zay_col:
                cur.execute(
                    f"SELECT DISTINCT `{zay_col}` FROM `{l1_tbl}` WHERE `{z_col}` IN ({ph}) AND `{zay_col}` IS NOT NULL",
                    tuple(clean_z),
                )
                found_zay = []
                for (raw_z,) in cur.fetchall():
                    s = clean_str(raw_z)
                    if s.endswith(".0"):
                        s = s[:-2]
                    if s.isdigit() and int(s) not in (0, 999):
                        found_zay.append(s)
                found_zay = sorted(set(found_zay))
                if found_zay:
                    return (found_zay[0] if len(found_zay) == 1 else None), found_zay

        return None, []
    finally:
        cur.close()
        conn.close()


def suggest_formula_breakdown(spname: str) -> FormulaRule:
    s = spname.strip()
    low = s.lower()

    if "сендв" in low or "сэндв" in low:
        if any(w in low for w in ("лам", "ранил", "цвет")):
            return FormulaRule(s, True, "0", "0", "0", "0", "Небелый сэндвич")
        if "24" in low:
            return FormulaRule(s, False, "S24", "0", "0", "0", "Белый сэндвич 24")
        if "32" in low:
            return FormulaRule(s, False, "S32", "0", "0", "0", "Белый сэндвич 32")
        return FormulaRule(s, True, "0", "0", "0", "0", "Нестандартный сэндвич")

    def _map_pane(tok: str) -> str:
        t = tok.strip().lower()
        if any(w in t for w in ("трип", "нап", "зак")):
            return "0"
        m = re.match(r"^(\d+)", t)
        thick = m.group(1) if m else "4"
        if thick not in ("4", "6"):
            return "0"
        if "зерк" in t:
            return "4z" if thick == "4" else "0"
        if "сол" in t or "mf" in t:
            return f"{thick}S"
        if "энерг" in t or t.endswith("i"):
            return f"{thick}i"
        if "мат" in t or "сатин" in t:
            return "4m" if thick == "4" else "0"
        if "риф" in t or "криз" in t:
            return "4k" if thick == "4" else "0"
        if "тон" in t:
            return f"{thick}t"
        return thick

    m = re.search(r"\(([^()]+)\)", s)
    core = m.group(1) if m else s
    parts = [p.strip() for p in re.split(r"\s*-\s*", core) if p.strip()]
    if len(parts) == 3:
        return FormulaRule(s, False, _map_pane(parts[0]), "0", _map_pane(parts[2]), "0", "Автоподсказка")
    if len(parts) == 5:
        return FormulaRule(s, False, _map_pane(parts[0]), _map_pane(parts[2]), _map_pane(parts[4]), "0", "Автоподсказка")
    if len(parts) == 7:
        return FormulaRule(s, False, _map_pane(parts[0]), _map_pane(parts[2]), _map_pane(parts[4]), _map_pane(parts[6]), "Автоподсказка")
    return FormulaRule(s, False, "0", "0", "0", "0", "")


def fetch_base6_rows(zaknums: list[str]) -> list[dict[str, Any]]:
    """Загружает сырые строки заполнений из CCALC.BASE6 (включая COLORNAME и RAMAID) по списку ZAKNUM."""
    clean_zaks = [clean_str(z) for z in zaknums if clean_str(z)]
    if not clean_zaks:
        return []

    conn = connect_db(SRC_DB)
    cur = conn.cursor()
    try:
        tbl = _resolve_table(cur, SRC_DB, "base6")
        if not tbl:
            raise RuntimeError("Таблица BASE6 не найдена в базе CCALC.")
        cols = _get_columns(cur, tbl)

        z_col = cols.get("zaknum") or cols.get("zakaz") or cols.get("order_num")
        k_col = cols.get("konnum") or cols.get("konid") or cols.get("izd")
        rm_col = cols.get("ramaid")
        sp_col = cols.get("spname")
        l_col = cols.get("l")
        h_col = cols.get("h")
        q_col = cols.get("kolvo")
        c_col = cols.get("colorname") or cols.get("color")

        if not all((z_col, sp_col, l_col, h_col)):
            raise RuntimeError(
                f"В `{tbl}` отсутствуют обязательные колонки (ZAKNUM, SPNAME, L, H). Найдено: {list(cols.values())}"
            )

        placeholders = ", ".join(["%s"] * len(clean_zaks))
        k_expr = f"`{k_col}`" if k_col else "''"
        rm_expr = f"`{rm_col}`" if rm_col else "''"
        q_expr = f"COALESCE(`{q_col}`, 1)" if q_col else "1"
        c_expr = f"`{c_col}`" if c_col else "''"

        sql = f"""
            SELECT `{z_col}`, {k_expr}, {rm_expr}, `{sp_col}`, `{l_col}`, `{h_col}`, {q_expr}, {c_expr}
            FROM `{tbl}`
            WHERE `{z_col}` IN ({placeholders})
            ORDER BY `{z_col}`, {k_expr}, {rm_expr}, `{sp_col}`
        """
        cur.execute(sql, clean_zaks)
        result: list[dict[str, Any]] = []
        for r in cur.fetchall():
            result.append({
                "zaknum": clean_str(r[0]),
                "konnum": clean_str(r[1]),
                "rama_id": clean_str(r[2]),
                "spname": clean_str(r[3]),
                "raw_l": float(r[4]) if r[4] is not None else 0.0,
                "raw_h": float(r[5]) if r[5] is not None else 0.0,
                "kolvo": int(round_math(r[6])) if r[6] is not None else 1,
                "colorname": clean_str(r[7]),
            })
        return result
    finally:
        cur.close()
        conn.close()


def decompose_base6_rows(
    rows: list[dict[str, Any]],
    formulas: dict[str, FormulaRule],
    materials: dict[str, MaterialParam],
    harp_count: int = DEFAULT_HARP_COUNT,
    harp_slots: int = DEFAULT_HARP_SLOTS,
    harp_mode: str = "per_igu",
) -> DecomposeResult:
    """
    Разбивает строки BASE6 на заготовки стекол/сэндвича + дистанционные рамки + адреса арф (2 × 60 мест).
    harp_mode:
      - 'per_igu'  : 1 стеклопакет = 1 место в арфе (все стекла одного СП получают общий адрес А1-05)
      - 'per_pane' : 1 стекло = 1 место в арфе (стекла одного СП идут подряд на одной арфе)
    """
    res = DecomposeResult()
    igu_counter = 0
    next_global_slot = 1

    for r in rows:
        sp = r["spname"]
        kolvo = max(0, int(r["kolvo"]))
        raw_l, raw_h = r["raw_l"], r["raw_h"]
        w = round_math(raw_l) if raw_l > 0 else 0
        h = round_math(raw_h) if raw_h > 0 else 0

        if kolvo <= 0 or w <= 0 or h <= 0:
            res.skipped.append(SkippedEntry(r["zaknum"], r["konnum"], sp, w, h, kolvo, "Нулевые размеры/кол-во"))
            continue

        skip_reason = should_auto_skip(sp)
        if skip_reason:
            res.skipped.append(SkippedEntry(r["zaknum"], r["konnum"], sp, w, h, kolvo, skip_reason))
            continue

        rule = formulas.get(sp)
        if rule is None:
            res.unknown[sp] = res.unknown.get(sp, 0) + kolvo
            continue

        if rule.skip_cut:
            res.skipped.append(
                SkippedEntry(r["zaknum"], r["konnum"], sp, w, h, kolvo, f"Отключено в справочнике ({rule.comment})")
            )
            continue

        layers = rule.active_layers()
        if not layers:
            res.skipped.append(SkippedEntry(r["zaknum"], r["konnum"], sp, w, h, kolvo, "Все слои = 0"))
            continue

        valid_layers: list[tuple[str, MaterialParam]] = []
        for layer_label, mat_code in layers:
            mp = materials.get(mat_code)
            if mp is None:
                res.skipped.append(
                    SkippedEntry(r["zaknum"], r["konnum"], sp, w, h, kolvo, f"Слой {layer_label}: '{mat_code}' нет в справочнике")
                )
            else:
                valid_layers.append((layer_label, mp))

        if not valid_layers:
            continue

        is_all_sandwich = all(mp.is_sandwich for _, mp in valid_layers)
        unit_area_m2 = (w * h) / 1_000_000.0
        spacers_spec = [] if is_all_sandwich else extract_spacers_from_spname(sp)

        for _ in range(kolvo):
            if is_all_sandwich:
                res.sandwich_count += 1
                res.sandwich_area_m2 += unit_area_m2
                for layer_label, mp in valid_layers:
                    res.pieces.append(
                        RawGlassPiece(
                            zaknum=r["zaknum"],
                            konnum=r["konnum"],
                            rama_id=r.get("rama_id", ""),
                            spname=sp,
                            base_code=mp.code,
                            batch_code=mp.code,
                            color_name="",
                            layer=layer_label,
                            w=w,
                            h=h,
                            raw_l=raw_l,
                            raw_h=raw_h,
                            igu_uid=0,
                            harp_no=0,
                            harp_slot=0,
                            harp_label="Сэндв.",
                            is_sandwich=True,
                        )
                    )
            else:
                igu_counter += 1
                res.igu_count += 1
                res.igu_area_m2 += unit_area_m2

                # Выделение места(мест) в арфах 2×60
                if harp_mode == "per_pane":
                    n_panes = len(valid_layers)
                    cur_in_harp = (next_global_slot - 1) % harp_slots + 1
                    if n_panes <= harp_slots and (cur_in_harp + n_panes - 1) > harp_slots:
                        next_harp_idx = (next_global_slot - 1) // harp_slots + 1
                        next_global_slot = next_harp_idx * harp_slots + 1
                    layer_slots: list[tuple[int, int, str]] = []
                    for _ly in valid_layers:
                        h_no = (next_global_slot - 1) // harp_slots + 1
                        h_sl = (next_global_slot - 1) % harp_slots + 1
                        layer_slots.append((h_no, h_sl, f"А{h_no}-{h_sl:02d}"))
                        next_global_slot += 1
                else:
                    h_no = (next_global_slot - 1) // harp_slots + 1
                    h_sl = (next_global_slot - 1) % harp_slots + 1
                    lbl = f"А{h_no}-{h_sl:02d}"
                    next_global_slot += 1
                    layer_slots = [(h_no, h_sl, lbl)] * len(valid_layers)

                for (layer_label, mp), (h_no, h_sl, h_lbl) in zip(valid_layers, layer_slots):
                    if mp.split_by_color:
                        color_label = normalize_solar_color(r.get("colorname", ""), sp)
                        batch_code = f"{mp.code} [{color_label}]"
                    else:
                        color_label = ""
                        batch_code = mp.code

                    res.max_harp_no = max(res.max_harp_no, h_no)
                    res.pieces.append(
                        RawGlassPiece(
                            zaknum=r["zaknum"],
                            konnum=r["konnum"],
                            rama_id=r.get("rama_id", ""),
                            spname=sp,
                            base_code=mp.code,
                            batch_code=batch_code,
                            color_name=color_label,
                            layer=layer_label,
                            w=w,
                            h=h,
                            raw_l=raw_l,
                            raw_h=raw_h,
                            igu_uid=igu_counter,
                            harp_no=h_no,
                            harp_slot=h_sl,
                            harp_label=h_lbl,
                            is_sandwich=False,
                        )
                    )

                # Дистанционные рамки этого стеклопакета (привязываем к его адресу арфы)
                sp_h_no, sp_h_sl, sp_h_lbl = layer_slots[0]
                for ch_idx, (sp_code, sp_w_mm, is_warm) in enumerate(spacers_spec, start=1):
                    res.spacers.append(
                        SpacerPiece(
                            igu_uid=igu_counter,
                            zaknum=r["zaknum"],
                            konnum=r["konnum"],
                            rama_id=r.get("rama_id", ""),
                            spname=sp,
                            chamber_no=ch_idx,
                            spacer_code=sp_code,
                            spacer_width_mm=sp_w_mm,
                            is_warm_edge=is_warm,
                            igu_w_mm=w,
                            igu_h_mm=h,
                            perimeter_mm=2 * (w + h),
                            harp_no=sp_h_no,
                            harp_slot=sp_h_sl,
                            harp_label=sp_h_lbl,
                        )
                    )

    res.used_harp_slots = next_global_slot - 1
    res.harp_overflow = res.max_harp_no > harp_count
    return res


def save_glass_raskroi_to_db(
    raskroi_num: str,
    zaknums: list[str],
    active_result_by_batch: dict[str, MethodResult],
    base_code_by_batch: dict[str, str],
    spacers: list[SpacerPiece],
    igu_count: int,
    igu_area_m2: float,
    sandwich_count: int,
    sandwich_area_m2: float,
    harp_mode: str,
    harp_slots: int,
    used_harp_slots: int,
    max_harp_no: int,
) -> None:
    """
    Атомарно сохраняет раскрой стекла/СП в БД под GET_LOCK:
      1. Фиксирует способы раскроя и отметку GLASS_SAVED=1 в таблице раскроя ПВХ CCALC.RASKROI;
      2. Сохраняет шапку, карты листов, реестр стекол с арфами и задание на резку дистанций
         в GLASS_RASKROI_JOBS / SHEETS / ITEMS / SPACERS для печати в «Заданиях в цех».
    """
    rnum = clean_str(raskroi_num)
    if not rnum:
        raise ValueError("Не указан номер раскроя профиля (RASKROI_NUM).")

    methods_map = {b_code: res.method_key for b_code, res in active_result_by_batch.items()}
    summary_list = []
    tot_area = tot_used = tot_rem = tot_sh = tot_pcs = 0

    for b_code, res in sorted(active_result_by_batch.items()):
        tot_sh += res.sheets_count
        tot_pcs += res.pieces_count
        tot_area += sum(p.total_area for p in res.plans)
        tot_used += sum(p.used_area for p in res.plans)
        tot_rem += sum(p.remnant_area for p in res.plans)
        summary_list.append({
            "batch_code": b_code,
            "base_code": base_code_by_batch.get(b_code, b_code),
            "method_key": res.method_key,
            "method_name": res.method_name,
            "pieces": res.pieces_count,
            "sheets": res.sheets_count,
            "waste_clean_pct": round(res.waste_clean_pct, 2),
            "waste_with_rem_pct": round(res.waste_with_rem_pct, 2),
            "remnants_area_m2": round(res.remnants_area_m2, 3),
            "cuts": res.cuts_count,
        })

    tot_w_rem = ((tot_area - tot_used) / tot_area * 100.0) if tot_area else 0.0
    tot_w_clean = (max(0, tot_area - tot_used - tot_rem) / tot_area * 100.0) if tot_area else 0.0

    methods_json = json.dumps(methods_map, ensure_ascii=False)
    summary_json = json.dumps(summary_list, ensure_ascii=False)
    zaknums_json = json.dumps(zaknums, ensure_ascii=False)

    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    lock_acquired = False
    try:
        cur.execute("SELECT GET_LOCK('glass_raskroi_save', 10)")
        lock_row = cur.fetchone()
        lock_acquired = bool(lock_row and lock_row[0] == 1)
        if not lock_acquired:
            raise RuntimeError("Не удалось получить блокировку сохранения раскроя стекла (попробуйте через 2 сек.).")

        # 1. Дополнение записи раскроя ПВХ в CCALC.RASKROI
        raskroi_tbl = _resolve_table(cur, SRC_DB, "RASKROI")
        if raskroi_tbl:
            r_cols = _get_columns(cur, raskroi_tbl)
            r_col = r_cols.get("raskroi_num") or r_cols.get("raskroy_num") or r_cols.get("num")
            if r_col and "glass_saved" in r_cols:
                cur.execute(
                    f"""
                    UPDATE `{raskroi_tbl}`
                    SET `GLASS_SAVED` = 1,
                        `GLASS_METHODS_JSON` = %s,
                        `GLASS_SAVED_AT` = NOW()
                    WHERE `{r_col}` = %s
                    """,
                    (methods_json, rnum),
                )

        # 2. Шапка в GLASS_RASKROI_JOBS
        cur.execute(
            """
            INSERT INTO GLASS_RASKROI_JOBS (
                raskroi_num, saved_at, zaknums_json,
                igu_count, igu_area_m2, sandwich_count, sandwich_area_m2,
                total_pieces, total_sheets, waste_clean_pct, waste_with_rem_pct, remnants_area_m2,
                harp_mode, harp_slots, used_harp_slots, max_harp_no,
                methods_json, summary_json
            )
            VALUES (%s, NOW(), %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            ON DUPLICATE KEY UPDATE
                saved_at           = NOW(),
                zaknums_json       = VALUES(zaknums_json),
                igu_count          = VALUES(igu_count),
                igu_area_m2        = VALUES(igu_area_m2),
                sandwich_count     = VALUES(sandwich_count),
                sandwich_area_m2   = VALUES(sandwich_area_m2),
                total_pieces       = VALUES(total_pieces),
                total_sheets       = VALUES(total_sheets),
                waste_clean_pct    = VALUES(waste_clean_pct),
                waste_with_rem_pct = VALUES(waste_with_rem_pct),
                remnants_area_m2   = VALUES(remnants_area_m2),
                harp_mode          = VALUES(harp_mode),
                harp_slots         = VALUES(harp_slots),
                used_harp_slots    = VALUES(used_harp_slots),
                max_harp_no        = VALUES(max_harp_no),
                methods_json       = VALUES(methods_json),
                summary_json       = VALUES(summary_json)
            """,
            (
                rnum, zaknums_json,
                igu_count, round(igu_area_m2, 4), sandwich_count, round(sandwich_area_m2, 4),
                tot_pcs, tot_sh, round(tot_w_clean, 2), round(tot_w_rem, 2), round(tot_rem / 1_000_000.0, 4),
                harp_mode, harp_slots, used_harp_slots, max_harp_no,
                methods_json, summary_json,
            ),
        )

        # 3. Перезапись листов, деталей и дистанций для этого RASKROI_NUM
        cur.execute("DELETE FROM GLASS_RASKROI_SHEETS WHERE raskroi_num = %s", (rnum,))
        cur.execute("DELETE FROM GLASS_RASKROI_ITEMS WHERE raskroi_num = %s", (rnum,))
        cur.execute("DELETE FROM GLASS_RASKROI_SPACERS WHERE raskroi_num = %s", (rnum,))

        sheet_rows = []
        item_rows = []
        for b_code, res in sorted(active_result_by_batch.items()):
            base_c = base_code_by_batch.get(b_code, b_code)
            for pl in res.plans:
                pl_json = json.dumps(
                    [
                        {
                            "uid": p.item.uid,
                            "igu_uid": p.item.igu_uid,
                            "zaknum": p.item.zaknum,
                            "konnum": p.item.konnum,
                            "rama_id": p.item.rama_id,
                            "spname": p.item.spname,
                            "color_name": p.item.color_name,
                            "layer": p.item.layer,
                            "w_orig": p.item.w,
                            "h_orig": p.item.h,
                            "x": p.x,
                            "y": p.y,
                            "w": p.w,
                            "h": p.h,
                            "rotated": p.rotated,
                            "harp_no": p.item.harp_no,
                            "harp_slot": p.item.harp_slot,
                            "harp_label": p.item.harp_label,
                            "is_sandwich": p.item.is_sandwich,
                        }
                        for p in pl.placements
                    ],
                    ensure_ascii=False,
                )
                cuts_json = json.dumps(
                    [{"stage": c.stage, "x1": c.x1, "y1": c.y1, "x2": c.x2, "y2": c.y2} for c in pl.cuts],
                    ensure_ascii=False,
                )
                rems_json = json.dumps(
                    [{"x": r.x, "y": r.y, "w": r.w, "h": r.h} for r in pl.remnants],
                    ensure_ascii=False,
                )
                sheet_rows.append(
                    (
                        rnum, b_code, base_c, res.method_key, res.method_name,
                        pl.sheet_idx, pl.sheet_w, pl.sheet_h, pl.trim_mm,
                        len(pl.placements), round(pl.waste_clean_pct, 2), round(pl.waste_with_rem_pct, 2),
                        pl_json, cuts_json, rems_json,
                    )
                )
                for p in pl.placements:
                    it = p.item
                    item_rows.append(
                        (
                            rnum, it.igu_uid, it.zaknum, it.konnum, it.rama_id, it.spname, it.color_name,
                            b_code, base_c, it.layer, it.w, it.h, pl.sheet_idx,
                            p.x, p.y, p.w, p.h, int(p.rotated),
                            it.harp_no, it.harp_slot, it.harp_label, int(it.is_sandwich),
                        )
                    )

        if sheet_rows:
            cur.executemany(
                """
                INSERT INTO GLASS_RASKROI_SHEETS (
                    raskroi_num, batch_code, base_code, method_key, method_name,
                    sheet_idx, sheet_w, sheet_h, trim_mm,
                    pieces_count, waste_clean_pct, waste_with_rem_pct,
                    placements_json, cuts_json, remnants_json
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                sheet_rows,
            )

        if item_rows:
            cur.executemany(
                """
                INSERT INTO GLASS_RASKROI_ITEMS (
                    raskroi_num, igu_uid, zaknum, konnum, rama_id, spname, color_name,
                    batch_code, base_code, layer, w_mm, h_mm, sheet_idx,
                    x_mm, y_mm, placed_w, placed_h, rotated,
                    harp_no, harp_slot, harp_label, is_sandwich
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                item_rows,
            )

        if spacers:
            cur.executemany(
                """
                INSERT INTO GLASS_RASKROI_SPACERS (
                    raskroi_num, igu_uid, zaknum, konnum, rama_id, spname,
                    chamber_no, spacer_code, spacer_width_mm, is_warm_edge,
                    igu_w_mm, igu_h_mm, perimeter_mm, harp_no, harp_slot, harp_label
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                [
                    (
                        rnum, sp.igu_uid, sp.zaknum, sp.konnum, sp.rama_id, sp.spname,
                        sp.chamber_no, sp.spacer_code, sp.spacer_width_mm, int(sp.is_warm_edge),
                        sp.igu_w_mm, sp.igu_h_mm, sp.perimeter_mm, sp.harp_no, sp.harp_slot, sp.harp_label,
                    )
                    for sp in spacers
                ],
            )

        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        if lock_acquired:
            try:
                cur.execute("SELECT RELEASE_LOCK('glass_raskroi_save')")
            except Exception:
                pass
        cur.close()
        conn.close()


def load_saved_glass_raskroi(raskroi_num: str) -> LoadedGlassRaskroi | None:
    """Загружает ранее сохраненный раскрой стекла из БД по RASKROI_NUM без пересчета."""
    rnum = clean_str(raskroi_num)
    if not rnum:
        return None

    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        cur.execute(
            """
            SELECT saved_at, zaknums_json, igu_count, igu_area_m2,
                   sandwich_count, sandwich_area_m2, harp_mode,
                   used_harp_slots, max_harp_no, methods_json
            FROM GLASS_RASKROI_JOBS
            WHERE raskroi_num = %s
            """,
            (rnum,),
        )
        job = cur.fetchone()
        if not job:
            return None

        saved_at_str = job[0].strftime("%d.%m.%Y %H:%M") if job[0] else ""
        zaknums = json.loads(job[1] or "[]")
        igu_count = int(job[2] or 0)
        igu_area_m2 = float(job[3] or 0.0)
        sandwich_count = int(job[4] or 0)
        sandwich_area_m2 = float(job[5] or 0.0)
        harp_mode = str(job[6] or "per_igu")
        used_harp_slots = int(job[7] or 0)
        max_harp_no = int(job[8] or 0)
        methods_map = json.loads(job[9] or "{}")

        # Загружаем листы
        cur.execute(
            """
            SELECT batch_code, base_code, method_key, method_name,
                   sheet_idx, sheet_w, sheet_h, trim_mm,
                   placements_json, cuts_json, remnants_json
            FROM GLASS_RASKROI_SHEETS
            WHERE raskroi_num = %s
            ORDER BY batch_code ASC, sheet_idx ASC
            """,
            (rnum,),
        )
        plans_by_batch: dict[str, list[SheetPlan]] = {}
        meta_by_batch: dict[str, tuple[str, str, str]] = {}
        base_code_by_batch: dict[str, str] = {}

        for row in cur.fetchall():
            b_code, base_c, m_key, m_name, sh_idx, sw, sh, tr, pl_j, cuts_j, rems_j = row
            base_code_by_batch[b_code] = base_c
            meta_by_batch[b_code] = (base_c, m_key, m_name)

            plan = SheetPlan(int(sh_idx), b_code, int(sw), int(sh), int(tr))
            for d in json.loads(pl_j or "[]"):
                it = CutItem(
                    uid=int(d.get("uid", 0)),
                    w=int(d.get("w_orig", d["w"])),
                    h=int(d.get("h_orig", d["h"])),
                    code=b_code,
                    zaknum=str(d.get("zaknum", "")),
                    konnum=str(d.get("konnum", "")),
                    rama_id=str(d.get("rama_id", "")),
                    spname=str(d.get("spname", "")),
                    layer=str(d.get("layer", "")),
                    color_name=str(d.get("color_name", "")),
                    igu_uid=int(d.get("igu_uid", 0)),
                    harp_no=int(d.get("harp_no", 0)),
                    harp_slot=int(d.get("harp_slot", 0)),
                    harp_label=str(d.get("harp_label", "")),
                    is_sandwich=bool(d.get("is_sandwich", False)),
                )
                plan.placements.append(
                    PlacedItem(it, int(d["x"]), int(d["y"]), int(d["w"]), int(d["h"]), bool(d.get("rotated", False)))
                )
            for c in json.loads(cuts_j or "[]"):
                plan.cuts.append(CutLine(int(c["stage"]), int(c["x1"]), int(c["y1"]), int(c["x2"]), int(c["y2"])))
            for rm in json.loads(rems_j or "[]"):
                plan.remnants.append(RemnantRect(int(rm["x"]), int(rm["y"]), int(rm["w"]), int(rm["h"])))

            plans_by_batch.setdefault(b_code, []).append(plan)

        active_result_by_batch: dict[str, MethodResult] = {}
        for b_code, plans in plans_by_batch.items():
            _, m_key, m_name = meta_by_batch[b_code]
            tot = sum(p.total_area for p in plans)
            used = sum(p.used_area for p in plans)
            rem = sum(p.remnant_area for p in plans)
            w_rem = ((tot - used) / tot * 100.0) if tot else 0.0
            w_clean = (max(0, tot - used - rem) / tot * 100.0) if tot else 0.0
            active_result_by_batch[b_code] = MethodResult(
                method_key=m_key,
                method_name=m_name,
                material_code=b_code,
                plans=plans,
                sheets_count=len(plans),
                pieces_count=sum(len(p.placements) for p in plans),
                waste_clean_pct=w_clean,
                waste_with_rem_pct=w_rem,
                remnants_count=sum(len(p.remnants) for p in plans),
                remnants_area_m2=rem / 1_000_000.0,
                cuts_count=sum(len(p.cuts) for p in plans),
                elapsed_ms=0.0,
                is_best=True,
            )

        # Загружаем дистанционные рамки
        cur.execute(
            """
            SELECT igu_uid, zaknum, konnum, rama_id, spname, chamber_no,
                   spacer_code, spacer_width_mm, is_warm_edge,
                   igu_w_mm, igu_h_mm, perimeter_mm, harp_no, harp_slot, harp_label
            FROM GLASS_RASKROI_SPACERS
            WHERE raskroi_num = %s
            ORDER BY igu_uid ASC, chamber_no ASC
            """,
            (rnum,),
        )
        spacers = [
            SpacerPiece(
                igu_uid=int(r[0]), zaknum=str(r[1]), konnum=str(r[2]), rama_id=str(r[3]),
                spname=str(r[4]), chamber_no=int(r[5]), spacer_code=str(r[6]),
                spacer_width_mm=int(r[7]), is_warm_edge=bool(r[8]),
                igu_w_mm=int(r[9]), igu_h_mm=int(r[10]), perimeter_mm=int(r[11]),
                harp_no=int(r[12]), harp_slot=int(r[13]), harp_label=str(r[14]),
            )
            for r in cur.fetchall()
        ]

        return LoadedGlassRaskroi(
            raskroi_num=rnum,
            saved_at=saved_at_str,
            zaknums=zaknums,
            igu_count=igu_count,
            igu_area_m2=igu_area_m2,
            sandwich_count=sandwich_count,
            sandwich_area_m2=sandwich_area_m2,
            harp_mode=harp_mode,
            used_harp_slots=used_harp_slots,
            max_harp_no=max_harp_no,
            methods_map=methods_map,
            active_result_by_batch=active_result_by_batch,
            base_code_by_batch=base_code_by_batch,
            spacers=spacers,
        )
    finally:
        cur.close()
        conn.close()