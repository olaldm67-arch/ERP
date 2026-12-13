# -*- coding: utf-8 -*-
"""
Модуль 21: svod_engine.py (v1.2 — расширенный состав заказов как в «Заказы», точный «Издел», NOM.PACET без лимита и фильтр «*»)
Движок формирования сводных заявок на материалы (CCALC.SVOD), ведомостей для цехов и складов:
  - Автоматическая инициализация таблицы CCALC.SVOD и флага NOM.PACET (TINYINT(1), не затирается при миграции).
  - Выдача очередного номера сводной под GET_LOCK (MAX(заявка) + 1, исключая 999 и 0).
  - Оптимистичная проверка перед формированием сводной (SvodConflictError): не позволяет
    перехватить заказы, которые другой пользователь уже забрал в другую сводную или перевёл в 0.
  - Уведомление всех рабочих мест о каждом изменении через CCALC.ERP_SYNC_STATE (sync_bus).
  - Агрегация материалов из BASE3 строго по ключу MATART (SUM(KOLVO)) с делением по NOM.е_и:
      * DLINNOMER (м/п., м.кв. и т.д.)
      * SHTUCHKA (остальные единицы измерения)
  - 6 ведомостей: Длинномер, Штучка, Пакетики (BASE3 + NOM.PACET=1), Москитные сетки (BASE10,
    вычет 64 мм оконные / 50 мм дверные), Дверные петли (правило ZP_RULES.PETLI_DVER_SHT), Штапик.
  - Генерация ч/б печатных PDF (A4, ReportLab), прямая печать и экспорт в Excel (.xlsx).
"""

import io
import os
import re
import sys
from pathlib import Path
from datetime import datetime, date

from config_db import (
    SRC_DB,
    MIN_SHIP_DATE,
    connect_db,
    parse_db_date,
    format_date_obj,
    is_non_zero_flag,
    clean_str,
)
from sync_bus import bump_sync_state, acquire_named_lock, release_named_lock

try:
    from zp_engine import load_zp_rules
except Exception:
    load_zp_rules = None

try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.units import mm
    from reportlab.lib.colors import black, white
    from reportlab.pdfgen.canvas import Canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
except ImportError:
    A4 = landscape = mm = black = white = Canvas = pdfmetrics = TTFont = None

try:
    import pypdfium2 as pdfium
    from PIL import Image
except ImportError:
    pdfium = Image = None

SVOD_LOCK_NAME = "erp_svod_create_lock"
UNASSIGNED_ZAYAVKA = 999
CANCELLED_ZAYAVKA = 0

FONT_REG = "SvodFont"
FONT_BOLD = "SvodFont-Bold"
_FONTS_REGISTERED = False


class SvodConflictError(RuntimeError):
    """Исключение конфликта: часть заказов уже переведена другим пользователем из 999."""
    def __init__(self, conflicts, free_zaknums):
        self.conflicts = list(conflicts)        # [(zaknum, current_zay_str), ...]
        self.free_zaknums = list(free_zaknums)  # заказы, оставшиеся в 999
        lines = [f"• {zk} → сейчас в заявке «{cur_z}»" for zk, cur_z in self.conflicts[:12]]
        if len(self.conflicts) > 12:
            lines.append(f"... и ещё {len(self.conflicts) - 12} заказ(ов)")
        msg = (
            "Конфликт многопользовательской работы!\n"
            "Часть выбранных заказов уже была изменена другим пользователем:\n\n"
            + "\n".join(lines)
        )
        super().__init__(msg)


# ================= ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ =================
def _to_float(val, default=0.0):
    if val is None:
        return default
    try:
        return float(str(val).replace(",", ".").strip())
    except (ValueError, TypeError):
        return default


def _norm_spaces(text):
    return re.sub(r"\s+", " ", clean_str(text).lower()).strip()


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


def _is_dlinnomer_edizm(edizm):
    """Длинномер: м/п., м.п., мп, м, м.кв., м/кв, м², м2, мкв. Остальное — Штучка."""
    e = _norm_spaces(edizm).replace(" ", "")
    if not e:
        return False
    tokens = ("м/п", "м.п", "мп", "м.кв", "м/кв", "мкв", "м²", "м2", "кв.м", "квм")
    if any(t in e for t in tokens):
        return True
    return e in ("м", "м.")


def _format_ship_dm(val):
    dt = parse_db_date(val)
    if dt:
        return dt.strftime("%d.%m")
    s = clean_str(val)
    m = re.match(r"^(\d{2}\.\d{2})\.\d{2,4}$", s)
    return m.group(1) if m else s


def _format_machine_short(val):
    s = clean_str(val)
    if not s or s == "0":
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    if s == "0":
        return ""
    return f"М:{s}" if re.fullmatch(r"\d+[A-Za-zА-Яа-яЁё]?", s) else s


def format_ship_and_car(ship_date_val, machine_val):
    """Форматирует дату отгрузки (ДД.ММ) + номер машины для ведомостей М/С, петель, штапика."""
    d_s = _format_ship_dm(ship_date_val)
    m_s = _format_machine_short(machine_val)
    return " ".join(p for p in (d_s, m_s) if p)


def _fmt_num(val, digits=2):
    f = _to_float(val, 0.0)
    if digits == 0:
        return str(int(round(f)))
    if abs(f - round(f)) < 1e-6 and digits <= 1:
        return str(int(round(f)))
    return f"{f:.{digits}f}".replace(".", ",")


def _fmt_dim(val):
    f = _to_float(val, 0.0)
    if f <= 0:
        return ""
    if abs(f - round(f)) < 0.05:
        return str(int(round(f)))
    return f"{f:.1f}".replace(".", ",")


def _classify_sp_chambers(spname):
    """Возвращает 1 для 1К, 2 для 2К, None для сэндвича/прочего (как в main_erp.py)."""
    s = clean_str(spname)
    s_low = s.lower()
    if not s_low or "сендвич" in s_low or "сэндвич" in s_low or "панел" in s_low:
        return None
    m_k = re.search(r"-?\s*([123])\s*к\b", s_low)
    if m_k:
        k = int(m_k.group(1))
        return k if k in (1, 2) else None
    m_par = re.search(r"\(([^)]+)\)", s)
    hyphens = (m_par.group(1) if m_par else s).count("-")
    if hyphens == 2:
        return 1
    if hyphens >= 4:
        return 2
    return None


def _split_pattern_tokens(pattern_text):
    return [_norm_spaces(t) for t in str(pattern_text or "").split("|") if _norm_spaces(t)]


def _match_petli_rule(matname, edizm, petli_rule):
    e = _norm_spaces(edizm)
    if e and ("шт" not in e) and ("компл" not in e) and ("к-т" not in e):
        return False
    h = _norm_spaces(matname)
    if not h:
        return False
    pat = (petli_rule or {}).get("pattern_text") or "петля дверн"
    exc = (petli_rule or {}).get("exclude_text") or "м/с|моск|накладк|колпач|винт|саморез"
    if any(tok in h for tok in _split_pattern_tokens(exc)):
        return False
    return any(tok in h for tok in _split_pattern_tokens(pat))


# ================= DDL И ПРОВЕРКА СТРУКТУРЫ БД =================
def ensure_svod_schema(conn=None):
    """Создаёт таблицу CCALC.SVOD и гарантирует наличие колонки PACET в CCALC.NOM."""
    own = conn is None
    if own:
        conn = connect_db(SRC_DB)
    try:
        with conn.cursor(buffered=True) as cur:
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`SVOD` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `SVOD_NUM` INT NOT NULL,
                    `CREATED_AT` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    `MATART` VARCHAR(150) NOT NULL,
                    `MATNAME` VARCHAR(500) DEFAULT '',
                    `EDIZM` VARCHAR(30) DEFAULT '',
                    `MATCOLOR` VARCHAR(150) DEFAULT '',
                    `ART_1C` VARCHAR(150) DEFAULT '',
                    `STORAGE_GROUP` VARCHAR(20) NOT NULL DEFAULT 'SHTUCHKA',
                    `IS_PACET` TINYINT(1) NOT NULL DEFAULT 0,
                    `KOLVO` DECIMAL(18,4) NOT NULL DEFAULT 0.0000,
                    `OSTATOK_1C` DECIMAL(18,4) DEFAULT NULL,
                    UNIQUE KEY `uq_svod_num_art` (`SVOD_NUM`, `MATART`),
                    KEY `idx_svod_num` (`SVOD_NUM`),
                    KEY `idx_svod_group` (`SVOD_NUM`, `STORAGE_GROUP`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'NOM'")
            if cur.fetchone():
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`NOM` LIKE 'PACET'")
                if not cur.fetchone():
                    cur.execute(
                        f"ALTER TABLE `{SRC_DB}`.`NOM` "
                        f"ADD COLUMN `PACET` TINYINT(1) NOT NULL DEFAULT 0"
                    )

            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'LIST1'")
            if cur.fetchone():
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                existing_l1 = {r[0].lower() for r in cur.fetchall()}
                for col_name, col_def in (
                    ("списан",      "TINYINT(1) DEFAULT 0"),
                    ("stage_1",     "TINYINT(1) DEFAULT 0"),
                    ("stage_2",     "TINYINT(1) DEFAULT 0"),
                    ("stage_3",     "TINYINT(1) DEFAULT 0"),
                    ("stage_4",     "TINYINT(1) DEFAULT 0"),
                    ("stage_5",     "TINYINT(1) DEFAULT 0"),
                    ("RASKROI_NUM", "INT DEFAULT NULL"),
                ):
                    if col_name.lower() not in existing_l1:
                        try:
                            cur.execute(f"ALTER TABLE `{SRC_DB}`.`LIST1` ADD COLUMN `{col_name}` {col_def}")
                        except Exception:
                            pass
        if own:
            conn.commit()
    finally:
        if own and conn:
            try:
                conn.close()
            except Exception:
                pass


def _get_list1_meta(cur):
    cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
    cols = [r[0] for r in cur.fetchall()]
    zak_col = _find_col(cols, ["Заказчи", "Заказчик", "ZAKNUM"], ["заказч", "zak"]) or cols[0]
    zay_col = _find_col(cols, ["заявка", "Заявка"], ["заявк"]) or "заявка"
    return cols, zak_col, zay_col


def _get_list11_ship_map(cur, zaknums=None):
    """Возвращает словарь данных по ZAKNUM из CCALC.LIST11 (отгрузка, машина, мкв, флаги и т.д.)."""
    cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'LIST11'")
    if not cur.fetchone():
        return {}
    cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST11`")
    cols = [r[0] for r in cur.fetchall()]
    c_zak = _find_col(cols, ["Заказчи", "Заказчик", "Заказ", "ZAKNUM"], ["заказ", "zak"]) or cols[0]
    c_ship = _find_col(cols, ["Дата отгрузки", "дата отгрузки", "Отгрузка"], ["отгруз", "ship"])
    c_car = _find_col(cols, ["Отливы", "отливы", "Машина", "Номер машины"], ["отлив", "машин"])
    c_dzay = _find_col(cols, ["Дата заявки", "дата заявки", "Дата"], ["дата заяв"])
    c_prof = _find_col(cols, ["Проф", "проф"], ["проф"])
    c_prim = _find_col(cols, ["комент", "Комент", "Примечание"], ["комент", "примеч"])
    c_kol = _find_col(cols, ["Кол-во", "кол-во"], ["кол-во"])
    c_mkv = _find_col(cols, ["мкв", "Мкв"], ["мкв"])
    c_ser = _find_col(cols, ["SERIES"], [])
    c_col = _find_col(cols, ["COLORNAME"], [])
    c_ark = _find_col(cols, ["KONISARKA"], [])
    c_nep = _find_col(cols, ["KONISNOSQ"], [])
    c_dvr = _find_col(cols, ["KONISDOOR"], [])
    c_pln = _find_col(cols, ["KONISPLENK"], [])
    c_sht = _find_col(cols, ["KONHASSTLP"], [])
    c_adr = _find_col(cols, ["ADRESS"], [])

    def _sel(col_name, fallback="NULL"):
        return f"MAX(`{col_name}`)" if col_name else fallback

    empty_s = "''"
    sel_ship = _sel(c_ship)
    sel_car = f"MAX(NULLIF(TRIM(CAST(`{c_car}` AS CHAR)), ''))" if c_car else "NULL"
    sel_dzay = _sel(c_dzay)
    sel_prof = _sel(c_prof, empty_s)
    sel_prim = _sel(c_prim, empty_s)
    sel_kol = _sel(c_kol)
    sel_mkv = _sel(c_mkv)
    sel_ser = _sel(c_ser, empty_s)
    sel_col = _sel(c_col, empty_s)
    sel_ark = _sel(c_ark, "0")
    sel_nep = _sel(c_nep, "0")
    sel_dvr = _sel(c_dvr, "0")
    sel_pln = _sel(c_pln, "0")
    sel_sht = _sel(c_sht, "0")
    sel_adr = _sel(c_adr, empty_s)

    where_sql = ""
    params = ()
    if zaknums:
        clean_z = sorted({clean_str(z) for z in zaknums if clean_str(z)})
        if not clean_z:
            return {}
        ph = ", ".join(["%s"] * len(clean_z))
        where_sql = f"WHERE `{c_zak}` IN ({ph})"
        params = tuple(clean_z)

    cur.execute(
        f"SELECT `{c_zak}`, {sel_ship}, {sel_car}, {sel_dzay}, "
        f"{sel_prof}, {sel_prim}, {sel_kol}, {sel_mkv}, "
        f"{sel_ser}, {sel_col}, "
        f"{sel_ark}, {sel_nep}, {sel_dvr}, {sel_pln}, {sel_sht}, "
        f"{sel_adr} "
        f"FROM `{SRC_DB}`.`LIST11` {where_sql} GROUP BY `{c_zak}`",
        params,
    )
    out = {}
    for row in cur.fetchall():
        zk = clean_str(row[0])
        if zk:
            out[zk] = {
                "date_ship": parse_db_date(row[1]),
                "machine": clean_str(row[2]),
                "date_zay": parse_db_date(row[3]),
                "prof": clean_str(row[4]),
                "prim": clean_str(row[5]),
                "kolvo": row[6],
                "mkv": row[7],
                "seriya": clean_str(row[8]),
                "color": clean_str(row[9]),
                "arka": is_non_zero_flag(row[10]),
                "nepryamoe": is_non_zero_flag(row[11]),
                "dver": is_non_zero_flag(row[12]),
                "plenka": is_non_zero_flag(row[13]),
                "shtulp": is_non_zero_flag(row[14]),
                "adress": clean_str(row[15]),
            }
    return out


# ================= СПИСКИ ЗАКАЗОВ (ОЧЕРЕДЬ 999 И СОСТАВ СВОДНЫХ) =================
def get_next_svod_num(conn=None):
    """Вычисляет следующий номер сводной: MAX(номер) + 1 среди LIST1.заявка и SVOD.SVOD_NUM (кроме 999 и 0)."""
    own = conn is None
    if own:
        conn = connect_db(SRC_DB)
    try:
        ensure_svod_schema(conn)
        max_n = 0
        with conn.cursor(buffered=True) as cur:
            try:
                _, _, zay_col = _get_list1_meta(cur)
                cur.execute(
                    f"SELECT DISTINCT `{zay_col}` FROM `{SRC_DB}`.`LIST1` "
                    f"WHERE `{zay_col}` IS NOT NULL"
                )
                for (v,) in cur.fetchall():
                    s = clean_str(v)
                    if s.endswith(".0"):
                        s = s[:-2]
                    if s.isdigit():
                        n = int(s)
                        if n not in (UNASSIGNED_ZAYAVKA, CANCELLED_ZAYAVKA) and n < 900000:
                            max_n = max(max_n, n)
            except Exception:
                pass

            try:
                cur.execute(
                    f"SELECT MAX(`SVOD_NUM`) FROM `{SRC_DB}`.`SVOD` "
                    f"WHERE `SVOD_NUM` NOT IN (%s, %s)",
                    (UNASSIGNED_ZAYAVKA, CANCELLED_ZAYAVKA),
                )
                row = cur.fetchone()
                if row and row[0] is not None:
                    max_n = max(max_n, int(row[0]))
            except Exception:
                pass
        return max_n + 1
    finally:
        if own and conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_saved_svods_summary():
    """Возвращает перечень всех сводных (из CCALC.SVOD + LIST1.заявка) для выпадающего списка."""
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_svod_schema(conn)
        svod_map = {}

        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"""
                SELECT
                    `SVOD_NUM`,
                    MAX(`CREATED_AT`) AS created_at,
                    COUNT(*) AS items_cnt,
                    SUM(CASE WHEN `STORAGE_GROUP` = 'DLINNOMER' THEN 1 ELSE 0 END) AS dlin_cnt,
                    SUM(CASE WHEN `STORAGE_GROUP` = 'SHTUCHKA'  THEN 1 ELSE 0 END) AS sht_cnt
                FROM `{SRC_DB}`.`SVOD`
                GROUP BY `SVOD_NUM`
            """)
            for r in cur.fetchall():
                num = int(r["SVOD_NUM"])
                svod_map[num] = {
                    "svod_num": num,
                    "created_at": r.get("created_at"),
                    "items_cnt": int(r.get("items_cnt") or 0),
                    "dlin_cnt": int(r.get("dlin_cnt") or 0),
                    "sht_cnt": int(r.get("sht_cnt") or 0),
                    "orders_cnt": 0,
                    "in_svod_table": True,
                }

        with conn.cursor(buffered=True) as cur_m:
            _, zak_col, zay_col = _get_list1_meta(cur_m)

        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"""
                SELECT `{zay_col}` AS zay, COUNT(DISTINCT `{zak_col}`) AS ord_cnt
                FROM `{SRC_DB}`.`LIST1`
                WHERE `{zay_col}` IS NOT NULL
                GROUP BY `{zay_col}`
            """)
            for r in cur.fetchall():
                s = clean_str(r.get("zay"))
                if s.endswith(".0"):
                    s = s[:-2]
                if not s.isdigit():
                    continue
                num = int(s)
                if num in (UNASSIGNED_ZAYAVKA, CANCELLED_ZAYAVKA):
                    continue
                if num in svod_map:
                    svod_map[num]["orders_cnt"] = int(r.get("ord_cnt") or 0)
                elif num > 0:
                    svod_map[num] = {
                        "svod_num": num,
                        "created_at": None,
                        "items_cnt": 0,
                        "dlin_cnt": 0,
                        "sht_cnt": 0,
                        "orders_cnt": int(r.get("ord_cnt") or 0),
                        "in_svod_table": False,
                    }

        return sorted(svod_map.values(), key=lambda x: x["svod_num"], reverse=True)
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_orders_by_zayavka(zayavka_num=UNASSIGNED_ZAYAVKA, include_empty_as_999=True):
    """
    Загружает заказы с заданным номером заявки (по умолчанию 999 — нераспределённые).
    Подтягивает полный набор столбцов как в окне «Заказы»: отгрузки и машину из LIST11,
    серию/цвет/флаги из BASE1, кол-во/площадь/вес/пл.пакетов из BASE4,
    точный подсчёт изделий и шпросов из BASE7, 1К/2К и шпросов из BASE6.
    """
    target_num = int(zayavka_num)
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_svod_schema(conn)
        with conn.cursor(buffered=True) as cur_m:
            cols1, zak_col, zay_col = _get_list1_meta(cur_m)
            ship_map = _get_list11_ship_map(cur_m)

        with conn.cursor(dictionary=True, buffered=True) as cur:
            if target_num == UNASSIGNED_ZAYAVKA and include_empty_as_999:
                cur.execute(
                    f"SELECT * FROM `{SRC_DB}`.`LIST1` "
                    f"WHERE `{zay_col}` = %s OR `{zay_col}` IS NULL OR TRIM(CAST(`{zay_col}` AS CHAR)) = ''",
                    (UNASSIGNED_ZAYAVKA,),
                )
            else:
                cur.execute(
                    f"SELECT * FROM `{SRC_DB}`.`LIST1` WHERE `{zay_col}` = %s",
                    (target_num,),
                )
            rows1 = cur.fetchall()
            if not rows1:
                return []

            zaks = sorted({clean_str(r.get(zak_col)) for r in rows1 if clean_str(r.get(zak_col))})
            if not zaks:
                return []
            ph = ", ".join(["%s"] * len(zaks))
            t_zaks = tuple(zaks)

            b1_map, b4_map, izdel_by_zak, sp_by_zak = {}, {}, {}, {}
            shpros_zaks = set()

            try:
                cur.execute(
                    f"""
                    SELECT
                        ZAKNUM,
                        MAX(SERIES)     AS SERIES,
                        MAX(COLORNAME)  AS COLORNAME,
                        MAX(KONISARKA)  AS KONISARKA,
                        MAX(KONISNOSQ)  AS KONISNOSQ,
                        MAX(KONISDOOR)  AS KONISDOOR,
                        MAX(KONISPLENK) AS KONISPLENK,
                        MAX(KONHASSTLP) AS KONHASSTLP,
                        MAX(ADRESS)     AS ADRESS
                    FROM `{SRC_DB}`.`BASE1`
                    WHERE ZAKNUM IN ({ph})
                    GROUP BY ZAKNUM
                    """,
                    t_zaks,
                )
                for r in cur.fetchall():
                    b1_map[clean_str(r.get("ZAKNUM"))] = r
            except Exception:
                pass

            try:
                cur.execute(
                    f"""
                    SELECT
                        ZAKNUM,
                        SUM(COALESCE(KOLVO, 0))      AS KONSTR,
                        SUM(COALESCE(VES, 0))        AS VES,
                        SUM(COALESCE(PLMKV, 0))      AS PLMKV,
                        SUM(COALESCE(PLMKVSTEKL, 0)) AS PL_SP_SUM
                    FROM `{SRC_DB}`.`BASE4`
                    WHERE ZAKNUM IN ({ph})
                    GROUP BY ZAKNUM
                    """,
                    t_zaks,
                )
                for r in cur.fetchall():
                    b4_map[clean_str(r.get("ZAKNUM"))] = r
            except Exception:
                pass

            # Точный расчёт «Издел» по BASE7 (как в zp_engine.py и main_erp.py v7.9)
            try:
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`BASE7` LIKE 'BARCODEIZD'")
                has_bcizd = bool(cur.fetchone())
                if has_bcizd:
                    unit_key_expr = """
                        CASE
                            WHEN NULLIF(NULLIF(TRIM(COALESCE(BARCODEIZD, '')), ''), '\\N') IS NOT NULL
                                THEN CONCAT('B:', TRIM(BARCODEIZD), ':', COALESCE(RAMAID, 0))
                            WHEN COALESCE(RAMAID, 0) > 0
                                THEN CONCAT('R:', RAMAID)
                            ELSE CONCAT('S:', COALESCE(OBJID, 0))
                        END
                    """
                else:
                    unit_key_expr = """
                        CASE
                            WHEN COALESCE(RAMAID, 0) > 0
                                THEN CONCAT('R:', RAMAID)
                            ELSE CONCAT('S:', COALESCE(OBJID, 0))
                        END
                    """
                cur.execute(
                    f"""
                    SELECT
                        ZAKNUM,
                        COUNT(DISTINCT CONCAT_WS(
                            '|',
                            COALESCE(NULLIF(KONNUM, 0), KONID, 0),
                            COALESCE(NUMIZDELIE, 1),
                            {unit_key_expr}
                        )) AS IZDEL_CNT
                    FROM `{SRC_DB}`.`BASE7`
                    WHERE ZAKNUM IN ({ph})
                      AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%уплотн%'
                      AND (
                          (PROFILTYPE = 1 AND COALESCE(RAMAID, 0) > 0)
                          OR PROFILTYPE = 2
                      )
                    GROUP BY ZAKNUM
                    """,
                    t_zaks,
                )
                for rb7 in cur.fetchall():
                    zk_i = clean_str(rb7.get("ZAKNUM"))
                    if zk_i:
                        izdel_by_zak[zk_i] = izdel_by_zak.get(zk_i, 0) + int(rb7.get("IZDEL_CNT") or 0)
            except Exception:
                pass

            try:
                cur.execute(
                    f"""
                    SELECT DISTINCT ZAKNUM
                    FROM `{SRC_DB}`.`BASE7`
                    WHERE ZAKNUM IN ({ph})
                      AND (
                          LOWER(COALESCE(MATNAME, '')) LIKE '%шпрос%'
                          OR LOWER(COALESCE(MATNAME, '')) LIKE '%раскладк%'
                      )
                    """,
                    t_zaks,
                )
                for rb7s in cur.fetchall():
                    zk_s = clean_str(rb7s.get("ZAKNUM"))
                    if zk_s:
                        shpros_zaks.add(zk_s)
            except Exception:
                pass

            try:
                cur.execute(
                    f"SELECT ZAKNUM, SPNAME, KOLVO FROM `{SRC_DB}`.`BASE6` WHERE ZAKNUM IN ({ph})",
                    t_zaks,
                )
                for rb6 in cur.fetchall():
                    zk_6 = clean_str(rb6.get("ZAKNUM"))
                    if not zk_6:
                        continue
                    sp_low = clean_str(rb6.get("SPNAME")).lower()
                    if "шпрос" in sp_low or "раскладк" in sp_low:
                        shpros_zaks.add(zk_6)
                    ch = _classify_sp_chambers(rb6.get("SPNAME"))
                    if ch not in (1, 2):
                        continue
                    qty = int(round(_to_float(rb6.get("KOLVO"), 0.0)))
                    if qty <= 0:
                        continue
                    rec_sp = sp_by_zak.setdefault(zk_6, [0, 0])
                    rec_sp[0 if ch == 1 else 1] += qty
            except Exception:
                pass

            import config_db as _cfg_live
            min_dt_live = getattr(_cfg_live, "MIN_SHIP_DATE", MIN_SHIP_DATE)

            result = []
            for r1 in rows1:
                zk = clean_str(r1.get(zak_col))
                if not zk:
                    continue
                l11 = ship_map.get(zk, {})
                b1 = b1_map.get(zk, {})
                b4 = b4_map.get(zk, {})
                sp1, sp2 = sp_by_zak.get(zk, [0, 0])

                d_ship = l11.get("date_ship") or parse_db_date(r1.get("Дата отгрузки"))
                d_zay = parse_db_date(r1.get("Дата заявки")) or l11.get("date_zay")

                if target_num == UNASSIGNED_ZAYAVKA and min_dt_live is not None:
                    if d_ship is not None and d_ship < min_dt_live:
                        continue
                    if d_ship is None and d_zay is not None and d_zay < min_dt_live:
                        continue

                prof = clean_str(l11.get("prof")) or clean_str(r1.get("Проф"))
                if prof.lower() in ("ав", "алюминий"):
                    continue

                konstr = int(round(_to_float(b4.get("KONSTR"), 0.0)))
                if konstr <= 0:
                    konstr = int(round(_to_float(l11.get("kolvo") if l11.get("kolvo") is not None else r1.get("Кол-во"), 0.0)))

                izdel = izdel_by_zak.get(zk, 0)

                plosh_raw = l11.get("mkv") if l11.get("mkv") is not None else r1.get("мкв")
                plosh = _to_float(plosh_raw, 0.0)
                if plosh <= 0:
                    plosh = _to_float(b4.get("PLMKV"), 0.0)

                ves = _to_float(b4.get("VES"), 0.0)
                plosh_sp = _to_float(b4.get("PL_SP_SUM"), 0.0)

                car_val = clean_str(l11.get("machine")) or clean_str(r1.get("Отливы"))
                if car_val.endswith(".0"):
                    car_val = car_val[:-2]
                if car_val == "0":
                    car_val = ""

                has_arka = bool(l11.get("arka")) or is_non_zero_flag(b1.get("KONISARKA"))
                has_nepr = bool(l11.get("nepryamoe")) or is_non_zero_flag(b1.get("KONISNOSQ"))
                has_dver = bool(l11.get("dver")) or is_non_zero_flag(b1.get("KONISDOOR"))
                has_plen = bool(l11.get("plenka")) or is_non_zero_flag(b1.get("KONISPLENK"))
                has_shtu = bool(l11.get("shtulp")) or is_non_zero_flag(b1.get("KONHASSTLP"))

                result.append({
                    "zaknum": zk,
                    "checked": is_non_zero_flag(r1.get("списан")),
                    "stage_svod": is_non_zero_flag(r1.get("stage_1")),
                    "zayavka": clean_str(r1.get(zay_col)) or str(UNASSIGNED_ZAYAVKA),
                    "raskroi_num": clean_str(r1.get("RASKROI_NUM")),
                    "date_zay_obj": d_zay,
                    "date_zay": format_date_obj(d_zay),
                    "date_ship_obj": d_ship,
                    "date_ship": format_date_obj(d_ship),
                    "machine": car_val,
                    "konstr": konstr,
                    "izdel": izdel,
                    "plosh_val": plosh,
                    "ves_val": ves,
                    "plosh_sp_val": plosh_sp,
                    "plosh": round(plosh, 2),
                    "ves": round(ves, 1),
                    "plosh_sp": round(plosh_sp, 2),
                    "sp_1k": sp1,
                    "sp_2k": sp2,
                    "shpros": "⬜" if (zk in shpros_zaks) else "",
                    "proizvod": prof,
                    "seriya": clean_str(l11.get("seriya")) or clean_str(b1.get("SERIES")),
                    "color": clean_str(l11.get("color")) or clean_str(b1.get("COLORNAME")),
                    "arka": "🟨" if has_arka else "",
                    "nepryamoe": "🟨" if has_nepr else "",
                    "dver": "🟨" if has_dver else "",
                    "plenka": "🟨" if has_plen else "",
                    "shtulp": "🟨" if has_shtu else "",
                    "prim": clean_str(l11.get("prim")) or clean_str(r1.get("комент")),
                    "adress": clean_str(l11.get("adress")) or clean_str(b1.get("ADRESS")),
                })

            result.sort(
                key=lambda x: (
                    0 if x["checked"] else 1,
                    x["date_ship_obj"] or date.max,
                    x["machine"],
                    x["zaknum"],
                )
            )
            return result
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= СОЗДАНИЕ / ПЕРЕСЧЁТ / УПРАВЛЕНИЕ СВОДНОЙ =================
def _rebuild_svod_rows_in_tx(cur, svod_num, zaknums):
    """Внутри активной транзакции пересчитывает CCALC.SVOD для указанного svod_num по списку заказов."""
    # Сохраняем ранее заполненные остатки OSTATOK_1C при пересчёте
    prev_ost = {}
    cur.execute(
        f"SELECT `MATART`, `OSTATOK_1C` FROM `{SRC_DB}`.`SVOD` "
        f"WHERE `SVOD_NUM` = %s AND `OSTATOK_1C` IS NOT NULL",
        (int(svod_num),),
    )
    for ma, ost in cur.fetchall():
        prev_ost[clean_str(ma).lower()] = ost

    cur.execute(f"DELETE FROM `{SRC_DB}`.`SVOD` WHERE `SVOD_NUM` = %s", (int(svod_num),))
    clean_z = sorted({clean_str(z) for z in (zaknums or []) if clean_str(z)})
    if not clean_z:
        return 0

    ph = ", ".join(["%s"] * len(clean_z))

    # Агрегируем справочник NOM строго по TRIM(MATART), чтобы дубликаты в NOM не множили KOLVO
    cur.execute(f"""
        SELECT
            TRIM(MATART) AS MATART,
            MAX(NULLIF(TRIM(MATNAME), '')) AS NOM_NAME,
            MAX(NULLIF(TRIM(`е_и`), '')) AS NOM_EI,
            MAX(NULLIF(TRIM(`Артикул`), '')) AS ART_1C,
            MAX(NULLIF(TRIM(`цвет`), '')) AS NOM_COLOR,
            MAX(COALESCE(`PACET`, 0)) AS IS_PACET
        FROM `{SRC_DB}`.`NOM`
        WHERE MATART IS NOT NULL AND TRIM(MATART) != ''
        GROUP BY TRIM(MATART)
    """)
    nom_map = {}
    for r in cur.fetchall():
        art_k = clean_str(r[0]).lower()
        if art_k:
            nom_map[art_k] = {
                "matname": clean_str(r[1]),
                "edizm": clean_str(r[2]),
                "art_1c": clean_str(r[3]),
                "color": clean_str(r[4]),
                "is_pacet": int(r[5] or 0),
            }

    # Агрегируем BASE3 строго по ключу TRIM(MATART) с суммированием KOLVO
    cur.execute(
        f"""
        SELECT
            TRIM(MATART) AS MATART_TRIM,
            MAX(NULLIF(TRIM(MATNAME), '')) AS B3_NAME,
            MAX(NULLIF(TRIM(EDIZM), '')) AS B3_EDIZM,
            MAX(NULLIF(TRIM(MATCOLOR), '')) AS B3_COLOR,
            SUM(COALESCE(KOLVO, 0)) AS TOTAL_KOLVO
        FROM `{SRC_DB}`.`BASE3`
        WHERE ZAKNUM IN ({ph})
          AND MATART IS NOT NULL
          AND TRIM(MATART) != ''
        GROUP BY TRIM(MATART)
        """,
        tuple(clean_z),
    )

    now_dt = datetime.now()
    rows_to_insert = []
    merged = {}

    for row in cur.fetchall():
        art_raw = clean_str(row[0])
        if not art_raw:
            continue
        kolvo = _to_float(row[4], 0.0)
        if abs(kolvo) < 1e-9:
            continue
        k_low = art_raw.lower()
        if k_low not in merged:
            merged[k_low] = {
                "matart": art_raw,
                "b3_name": clean_str(row[1]),
                "b3_edizm": clean_str(row[2]),
                "b3_color": clean_str(row[3]),
                "kolvo": kolvo,
            }
        else:
            merged[k_low]["kolvo"] += kolvo
            if not merged[k_low]["b3_name"]:
                merged[k_low]["b3_name"] = clean_str(row[1])
            if not merged[k_low]["b3_edizm"]:
                merged[k_low]["b3_edizm"] = clean_str(row[2])
            if not merged[k_low]["b3_color"]:
                merged[k_low]["b3_color"] = clean_str(row[3])

    for k_low, item in merged.items():
        nom = nom_map.get(k_low, {})
        edizm = nom.get("edizm") or item["b3_edizm"]
        matname = item["b3_name"] or nom.get("matname") or item["matart"]
        matcolor = nom.get("color") or item["b3_color"]
        art_1c = nom.get("art_1c") or ""
        is_pacet = int(nom.get("is_pacet") or 0)
        storage_group = "DLINNOMER" if _is_dlinnomer_edizm(edizm) else "SHTUCHKA"
        ost_val = prev_ost.get(k_low)

        rows_to_insert.append((
            int(svod_num),
            now_dt,
            item["matart"][:150],
            matname[:500],
            edizm[:30],
            matcolor[:150],
            art_1c[:150],
            storage_group,
            is_pacet,
            round(item["kolvo"], 4),
            ost_val,
        ))

    if rows_to_insert:
        cur.executemany(
            f"""
            INSERT INTO `{SRC_DB}`.`SVOD`
                (`SVOD_NUM`, `CREATED_AT`, `MATART`, `MATNAME`, `EDIZM`, `MATCOLOR`,
                 `ART_1C`, `STORAGE_GROUP`, `IS_PACET`, `KOLVO`, `OSTATOK_1C`)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            """,
            rows_to_insert,
        )
    return len(rows_to_insert)


def create_svodnaya(zaknums, forced_svod_num=None, require_unassigned=True):
    """
    Под GET_LOCK создаёт новую сводную для выбранных заказов:
      1) Проверяет, что все выбранные заказы всё ещё в очереди 999 (если require_unassigned=True) —
         при конфликте бросает SvodConflictError, чтобы не перехватить заказы другого пользователя.
      2) Определяет очередной номер N (или использует forced_svod_num).
      3) Проставляет в LIST1: заявка = N, stage_1 = 1.
      4) Суммирует материалы из BASE3 по MATART и записывает в CCALC.SVOD.
      5) Уведомляет все рабочие места через ERP_SYNC_STATE (sync_bus).
    """
    clean_z = sorted({clean_str(z) for z in (zaknums or []) if clean_str(z)})
    if not clean_z:
        raise ValueError("Не выбрано ни одного заказа для формирования сводной.")

    conn = None
    got_lock = False
    try:
        conn = connect_db(SRC_DB)
        conn.autocommit = False
        ensure_svod_schema(conn)

        with conn.cursor(buffered=True) as cur:
            got_lock = acquire_named_lock(cur, SVOD_LOCK_NAME, 10)
            if not got_lock:
                raise RuntimeError("Другой пользователь сейчас формирует сводную. Повторите через пару секунд.")

            _, zak_col, zay_col = _get_list1_meta(cur)
            ph = ", ".join(["%s"] * len(clean_z))

            # Оптимистичная проверка: не забрал ли другой ПК часть заказов из 999
            if require_unassigned:
                cur.execute(
                    f"SELECT `{zak_col}`, `{zay_col}` FROM `{SRC_DB}`.`LIST1` WHERE `{zak_col}` IN ({ph})",
                    tuple(clean_z),
                )
                db_zay = {clean_str(r[0]): clean_str(r[1]) for r in cur.fetchall()}
                conflicts = []
                free_z = []
                for zk in clean_z:
                    cur_v = db_zay.get(zk, "")
                    if cur_v.endswith(".0"):
                        cur_v = cur_v[:-2]
                    if cur_v not in ("", str(UNASSIGNED_ZAYAVKA)):
                        conflicts.append((zk, cur_v))
                    else:
                        free_z.append(zk)
                if conflicts:
                    raise SvodConflictError(conflicts, free_z)

            svod_num = int(forced_svod_num) if forced_svod_num is not None else get_next_svod_num(conn)

            cur.execute(
                f"UPDATE `{SRC_DB}`.`LIST1` "
                f"SET `{zay_col}` = %s, `stage_1` = 1 "
                f"WHERE `{zak_col}` IN ({ph})",
                tuple([svod_num] + clean_z),
            )

            cur.execute(
                f"SELECT DISTINCT `{zak_col}` FROM `{SRC_DB}`.`LIST1` WHERE `{zay_col}` = %s",
                (svod_num,),
            )
            all_svod_zaks = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]
            items_cnt = _rebuild_svod_rows_in_tx(cur, svod_num, all_svod_zaks)

        bump_sync_state(
            ["SVOD", "ORDERS"],
            note=f"Создана Сводная № {svod_num} ({len(all_svod_zaks)} зак.)",
            conn=conn,
        )
        conn.commit()
        return {
            "svod_num": svod_num,
            "orders_cnt": len(all_svod_zaks),
            "items_cnt": items_cnt,
            "zaknums": all_svod_zaks,
        }
    except Exception:
        if conn:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if conn:
            if got_lock:
                release_named_lock(conn, SVOD_LOCK_NAME)
            try:
                conn.close()
            except Exception:
                pass


def recalculate_svodnaya(svod_num):
    """Пересчитывает CCALC.SVOD по текущему составу заказов в LIST1 с заявка = svod_num."""
    target = int(svod_num)
    conn = None
    got_lock = False
    try:
        conn = connect_db(SRC_DB)
        conn.autocommit = False
        ensure_svod_schema(conn)
        with conn.cursor(buffered=True) as cur:
            got_lock = acquire_named_lock(cur, SVOD_LOCK_NAME, 10)
            if not got_lock:
                raise RuntimeError("Другой пользователь сейчас работает со сводной. Повторите через пару секунд.")
            _, zak_col, zay_col = _get_list1_meta(cur)
            cur.execute(
                f"SELECT DISTINCT `{zak_col}` FROM `{SRC_DB}`.`LIST1` WHERE `{zay_col}` = %s",
                (target,),
            )
            zaks = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]
            items_cnt = _rebuild_svod_rows_in_tx(cur, target, zaks)
            if zaks:
                ph = ", ".join(["%s"] * len(zaks))
                cur.execute(
                    f"UPDATE `{SRC_DB}`.`LIST1` SET `stage_1` = 1 WHERE `{zak_col}` IN ({ph})",
                    tuple(zaks),
                )
        bump_sync_state(["SVOD", "ORDERS"], note=f"Пересчитана Сводная № {target}", conn=conn)
        conn.commit()
        return {"svod_num": target, "orders_cnt": len(zaks), "items_cnt": items_cnt}
    except Exception:
        if conn:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if conn:
            if got_lock:
                release_named_lock(conn, SVOD_LOCK_NAME)
            try:
                conn.close()
            except Exception:
                pass


def set_orders_zayavka(zaknums, new_zayavka_num, rebuild_affected_svods=True):
    """
    Переводит выбранные заказы в указанный номер заявки (0 — просчёт/снят, 999 — вернуть в очередь).
    Автоматически обновляет stage_1, пересчитывает затронутые сводные и уведомляет другие ПК.
    """
    clean_z = sorted({clean_str(z) for z in (zaknums or []) if clean_str(z)})
    if not clean_z:
        return 0
    new_num = int(new_zayavka_num)
    new_stage1 = 0 if new_num in (UNASSIGNED_ZAYAVKA, CANCELLED_ZAYAVKA) else 1

    conn = None
    got_lock = False
    try:
        conn = connect_db(SRC_DB)
        conn.autocommit = False
        ensure_svod_schema(conn)
        with conn.cursor(buffered=True) as cur:
            got_lock = acquire_named_lock(cur, SVOD_LOCK_NAME, 10)
            if not got_lock:
                raise RuntimeError("Другой пользователь сейчас обновляет сводную. Повторите через пару секунд.")
            _, zak_col, zay_col = _get_list1_meta(cur)
            ph = ", ".join(["%s"] * len(clean_z))

            affected_svods = set()
            if rebuild_affected_svods:
                cur.execute(
                    f"SELECT DISTINCT `{zay_col}` FROM `{SRC_DB}`.`LIST1` WHERE `{zak_col}` IN ({ph})",
                    tuple(clean_z),
                )
                for (old_v,) in cur.fetchall():
                    s = clean_str(old_v)
                    if s.endswith(".0"):
                        s = s[:-2]
                    if s.isdigit():
                        n = int(s)
                        if n not in (UNASSIGNED_ZAYAVKA, CANCELLED_ZAYAVKA):
                            affected_svods.add(n)

            cur.execute(
                f"UPDATE `{SRC_DB}`.`LIST1` SET `{zay_col}` = %s, `stage_1` = %s WHERE `{zak_col}` IN ({ph})",
                tuple([new_num, new_stage1] + clean_z),
            )
            updated = cur.rowcount

            if new_num not in (UNASSIGNED_ZAYAVKA, CANCELLED_ZAYAVKA):
                affected_svods.add(new_num)

            for s_num in sorted(affected_svods):
                cur.execute(
                    f"SELECT DISTINCT `{zak_col}` FROM `{SRC_DB}`.`LIST1` WHERE `{zay_col}` = %s",
                    (s_num,),
                )
                rem_zaks = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]
                _rebuild_svod_rows_in_tx(cur, s_num, rem_zaks)

        bump_sync_state(
            ["SVOD", "ORDERS"],
            note=f"Заявка {new_num} для {len(clean_z)} зак.",
            conn=conn,
        )
        conn.commit()
        return updated
    except Exception:
        if conn:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if conn:
            if got_lock:
                release_named_lock(conn, SVOD_LOCK_NAME)
            try:
                conn.close()
            except Exception:
                pass


# ================= ВЫБОРКА 6 ВЕДОМОСТЕЙ ПО НОМЕРУ СВОДНОЙ =================
def fetch_svod_materials(svod_num, storage_group=None):
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_svod_schema(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            if storage_group:
                cur.execute(
                    f"SELECT * FROM `{SRC_DB}`.`SVOD` "
                    f"WHERE `SVOD_NUM` = %s AND `STORAGE_GROUP` = %s "
                    f"ORDER BY `MATNAME` ASC, `MATART` ASC",
                    (int(svod_num), storage_group),
                )
            else:
                cur.execute(
                    f"SELECT * FROM `{SRC_DB}`.`SVOD` "
                    f"WHERE `SVOD_NUM` = %s "
                    f"ORDER BY `STORAGE_GROUP` ASC, `MATNAME` ASC, `MATART` ASC",
                    (int(svod_num),),
                )
            return cur.fetchall()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_svod_bundle(svod_num):
    """Загружает полный комплект данных по сводной № svod_num."""
    target = int(svod_num)
    orders = fetch_orders_by_zayavka(target, include_empty_as_999=False)
    zaks = [o["zaknum"] for o in orders]
    order_ship_car = {o["zaknum"]: format_ship_and_car(o.get("date_ship_obj"), o.get("machine")) for o in orders}

    dlinnomer = fetch_svod_materials(target, "DLINNOMER")
    shtuchka = fetch_svod_materials(target, "SHTUCHKA")

    created_at = None
    for lst in (dlinnomer, shtuchka):
        if lst and lst[0].get("CREATED_AT"):
            created_at = lst[0]["CREATED_AT"]
            break

    packets, moskitki, petli, shtapik = [], [], [], []
    if not zaks:
        return {
            "svod_num": target,
            "created_at": created_at,
            "orders": orders,
            "dlinnomer": dlinnomer,
            "shtuchka": shtuchka,
            "packets": packets,
            "moskitki": moskitki,
            "petli": petli,
            "shtapik": shtapik,
        }

    ph = ", ".join(["%s"] * len(zaks))
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_svod_schema(conn)

        petli_rule = None
        if load_zp_rules is not None:
            try:
                rules = load_zp_rules(conn)
                petli_rule = rules.get("PETLI_DVER_SHT")
            except Exception:
                petli_rule = None

        with conn.cursor(dictionary=True, buffered=True) as cur:
            pacet_arts = set()
            nom_info = {}
            try:
                cur.execute(
                    f"SELECT TRIM(MATART) AS MATART, MAX(NULLIF(TRIM(`е_и`), '')) AS EI, "
                    f"MAX(NULLIF(TRIM(`цвет`), '')) AS COL, MAX(COALESCE(`PACET`, 0)) AS PACET "
                    f"FROM `{SRC_DB}`.`NOM` WHERE MATART IS NOT NULL AND TRIM(MATART) != '' "
                    f"GROUP BY TRIM(MATART)"
                )
                for r in cur.fetchall():
                    k = clean_str(r.get("MATART")).lower()
                    if k:
                        nom_info[k] = r
                        if int(r.get("PACET") or 0) == 1:
                            pacet_arts.add(k)
            except Exception:
                pass

            cur.execute(
                f"SELECT ZAKNUM, KONNUM, KONID, MATART, MATNAME, MATCOLOR, EDIZM, KOLVO, KOLVOCLEAR "
                f"FROM `{SRC_DB}`.`BASE3` WHERE ZAKNUM IN ({ph}) "
                f"ORDER BY ZAKNUM ASC, MATNAME ASC, MATART ASC",
                tuple(zaks),
            )
            pkt_by_zak = {}
            petli_agg = {}
            shtapik_agg = {}

            for r in cur.fetchall():
                zk = clean_str(r.get("ZAKNUM"))
                art = clean_str(r.get("MATART"))
                mname = clean_str(r.get("MATNAME"))
                mcol = clean_str(r.get("MATCOLOR"))
                edizm = clean_str(r.get("EDIZM"))
                kolvo = _to_float(r.get("KOLVO"), 0.0)
                if kolvo == 0.0:
                    continue

                art_low = art.lower()
                ni = nom_info.get(art_low, {})
                ei_eff = clean_str(ni.get("EI")) or edizm
                col_eff = mcol or clean_str(ni.get("COL"))

                if art_low and art_low in pacet_arts:
                    z_dict = pkt_by_zak.setdefault(zk, {})
                    pk_key = (art_low, col_eff.lower())
                    if pk_key not in z_dict:
                        z_dict[pk_key] = {
                            "MATART": art,
                            "MATNAME": mname,
                            "EDIZM": ei_eff or "шт.",
                            "MATCOLOR": col_eff,
                            "KOLVO": kolvo,
                        }
                    else:
                        z_dict[pk_key]["KOLVO"] += kolvo

                if _match_petli_rule(mname, ei_eff, petli_rule):
                    p_key = (zk, art_low, mcol.lower())
                    if p_key not in petli_agg:
                        petli_agg[p_key] = {
                            "SVOD_NUM": target,
                            "SHIP_CAR": order_ship_car.get(zk, ""),
                            "ZAKNUM": zk,
                            "MATART": art,
                            "MATNAME": mname,
                            "MATCOLOR": mcol,
                            "KOLVO": kolvo,
                        }
                    else:
                        petli_agg[p_key]["KOLVO"] += kolvo

                if "штапик" in mname.lower() and _is_dlinnomer_edizm(ei_eff):
                    s_key = (zk, art_low, mcol.lower())
                    if s_key not in shtapik_agg:
                        shtapik_agg[s_key] = {
                            "SVOD_NUM": target,
                            "SHIP_CAR": order_ship_car.get(zk, ""),
                            "ZAKNUM": zk,
                            "MATART": art,
                            "MATNAME": mname,
                            "MATCOLOR": mcol,
                            "KOLVO": kolvo,
                        }
                    else:
                        shtapik_agg[s_key]["KOLVO"] += kolvo

            for zk in sorted(pkt_by_zak.keys()):
                items = sorted(pkt_by_zak[zk].values(), key=lambda x: (x["MATNAME"].lower(), x["MATART"].lower()))
                packets.append({
                    "svod_num": target,
                    "zaknum": zk,
                    "ship_car": order_ship_car.get(zk, ""),
                    "items": items,
                })

            petli = sorted(petli_agg.values(), key=lambda x: (x["ZAKNUM"], x["MATNAME"].lower(), x["MATART"]))
            shtapik = sorted(shtapik_agg.values(), key=lambda x: (x["ZAKNUM"], x["MATNAME"].lower(), x["MATART"]))

            # Москитные сетки из BASE10 (вычет 64 мм оконные / 50 мм дверные)
            try:
                cur.execute(
                    f"SELECT ZAKNUM, KONNUM, KONID, NAME, L, H, KOLVO, COLORNAME "
                    f"FROM `{SRC_DB}`.`BASE10` WHERE ZAKNUM IN ({ph}) "
                    f"ORDER BY ZAKNUM ASC, KONNUM ASC, KONID ASC, id ASC",
                    tuple(zaks),
                )
                for r in cur.fetchall():
                    zk = clean_str(r.get("ZAKNUM"))
                    kon = r.get("KONNUM") if r.get("KONNUM") not in (None, "", 0) else (r.get("KONID") or "")
                    ms_name = clean_str(r.get("NAME"))
                    l_val = _to_float(r.get("L"), 0.0)
                    h_val = _to_float(r.get("H"), 0.0)
                    kolvo = int(round(_to_float(r.get("KOLVO"), 1.0))) or 1
                    is_door_ms = "дверн" in ms_name.lower()
                    deduct = 50 if is_door_ms else 64
                    l_cut = max(0.0, l_val - deduct) if l_val > 0 else 0.0
                    h_cut = max(0.0, h_val - deduct) if h_val > 0 else 0.0
                    moskitki.append({
                        "SVOD_NUM": target,
                        "SHIP_CAR": order_ship_car.get(zk, ""),
                        "ZAKNUM": zk,
                        "KONID": str(kon),
                        "MATNAME": ms_name,
                        "L": l_val,
                        "H": h_val,
                        "KOLVO": kolvo,
                        "DEDUCT": deduct,
                        "L_CUT": l_cut,
                        "H_CUT": h_cut,
                        "COLORNAME": clean_str(r.get("COLORNAME")),
                    })
            except Exception:
                pass

        return {
            "svod_num": target,
            "created_at": created_at,
            "orders": orders,
            "dlinnomer": dlinnomer,
            "shtuchka": shtuchka,
            "packets": packets,
            "moskitki": moskitki,
            "petli": petli,
            "shtapik": shtapik,
        }
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= СПРАВОЧНИК ПАКЕТИКОВ (CCALC.NOM.PACET) =================
def fetch_nom_for_pacet_editor(search_text="", only_checked=False, limit=None):
    """
    Загружает номенклатуру CCALC.NOM для настройки пакетиков (NOM.PACET).
      - Выводятся только записи, у которых MATNAME начинается с «*» (остальные игнорируются).
      - Без искусственного ограничения в 1500 строк (limit=None выводит все подходящие позиции).
    """
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_svod_schema(conn)
        where = [
            "MATART IS NOT NULL AND TRIM(MATART) != ''",
            "LEFT(LTRIM(COALESCE(MATNAME, '')), 1) = '*'",
        ]
        params = []
        q = clean_str(search_text).lower()
        if q:
            where.append(
                "(LOWER(COALESCE(MATART, '')) LIKE %s "
                "OR LOWER(COALESCE(MATNAME, '')) LIKE %s "
                "OR LOWER(COALESCE(`Артикул`, '')) LIKE %s)"
            )
            params.extend([f"%{q}%", f"%{q}%", f"%{q}%"])
        having = "HAVING MAX(COALESCE(`PACET`, 0)) = 1" if only_checked else ""
        limit_sql = ""
        if limit is not None and int(limit) > 0:
            limit_sql = "LIMIT %s"
            params.append(int(limit))
        where_clause = " AND ".join(where)
        sql = f"""
            SELECT
                TRIM(MATART) AS MATART,
                MAX(NULLIF(TRIM(MATNAME), '')) AS MATNAME,
                MAX(NULLIF(TRIM(`е_и`), '')) AS EDIZM,
                MAX(NULLIF(TRIM(`цвет`), '')) AS COLOR,
                MAX(NULLIF(TRIM(`Артикул`), '')) AS ART_1C,
                MAX(COALESCE(`PACET`, 0)) AS PACET
            FROM `{SRC_DB}`.`NOM`
            WHERE {where_clause}
            GROUP BY TRIM(MATART)
            {having}
            ORDER BY PACET DESC, MATNAME ASC, MATART ASC
            {limit_sql}
        """
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(sql, tuple(params))
            return cur.fetchall()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def set_nom_pacet_flag(matart, is_pacet):
    art = clean_str(matart)
    if not art:
        return 0
    val = 1 if is_pacet else 0
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_svod_schema(conn)
        with conn.cursor() as cur:
            cur.execute(
                f"UPDATE `{SRC_DB}`.`NOM` SET `PACET` = %s WHERE TRIM(MATART) = %s",
                (val, art),
            )
            cnt = cur.rowcount
            cur.execute(
                f"UPDATE `{SRC_DB}`.`SVOD` SET `IS_PACET` = %s WHERE TRIM(MATART) = %s",
                (val, art),
            )
        bump_sync_state(["NOM", "SVOD"], note=f"NOM.PACET {art} -> {val}", conn=conn)
        conn.commit()
        return cnt
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= ГЕНЕРАЦИЯ Ч/Б ПЕЧАТНЫХ PDF (REPORTLAB A4) =================
def _register_pdf_fonts():
    global _FONTS_REGISTERED
    if _FONTS_REGISTERED or pdfmetrics is None:
        return
    candidates = [
        (Path(r"C:\Windows\Fonts\arial.ttf"), Path(r"C:\Windows\Fonts\arialbd.ttf")),
        (Path("/usr/share/fonts/truetype/msttcorefonts/arial.ttf"),
         Path("/usr/share/fonts/truetype/msttcorefonts/arialbd.ttf")),
        (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
         Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
        (Path("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"),
         Path("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf")),
    ]
    for reg_p, bold_p in candidates:
        if reg_p.exists():
            pdfmetrics.registerFont(TTFont(FONT_REG, str(reg_p)))
            pdfmetrics.registerFont(TTFont(FONT_BOLD, str(bold_p if bold_p.exists() else reg_p)))
            _FONTS_REGISTERED = True
            return
    raise RuntimeError("Не найдены TrueType-шрифты (Arial / DejaVuSans) для генерации PDF.")


def _fit_text(c, text, font, size, max_w):
    s = str(text or "")
    if not s or c.stringWidth(s, font, size) <= max_w:
        return s
    while s and c.stringWidth(s + "…", font, size) > max_w:
        s = s[:-1]
    return (s + "…") if s else ""


def _draw_table_pdf(target, title, subtitle, columns, rows, footer_text="", landscape_mode=False):
    if Canvas is None:
        raise RuntimeError("Библиотека reportlab не установлена.")
    _register_pdf_fonts()

    page_size = landscape(A4) if landscape_mode else A4
    pw, ph = page_size
    c = Canvas(target, pagesize=page_size)
    c.setTitle(title)

    margin_x = 10 * mm
    margin_top = 10 * mm
    margin_bot = 11 * mm
    row_h = 5.4 * mm
    hdr_h = 6.5 * mm

    total_w_mm = sum(col[2] for col in columns)
    avail_w = pw - 2 * margin_x
    scale_x = avail_w / (total_w_mm * mm)
    col_widths = [col[2] * mm * scale_x for col in columns]

    page_num = 1

    def _draw_page_header():
        c.setStrokeColor(black)
        c.setFillColor(black)
        y_top = ph - margin_top
        c.setFont(FONT_BOLD, 12)
        c.drawString(margin_x, y_top - 4 * mm, title)
        c.setFont(FONT_REG, 8.5)
        c.drawRightString(pw - margin_x, y_top - 4 * mm, f"{subtitle}  |  Стр. {page_num}")

        y_hdr = y_top - 8.5 * mm
        c.setLineWidth(0.9)
        c.rect(margin_x, y_hdr - hdr_h, avail_w, hdr_h, stroke=1, fill=0)
        x_cur = margin_x
        c.setFont(FONT_BOLD, 8)
        for idx, (_key, col_title, _wmm, _align) in enumerate(columns):
            cw = col_widths[idx]
            if idx > 0:
                c.line(x_cur, y_hdr, x_cur, y_hdr - hdr_h)
            txt = _fit_text(c, col_title, FONT_BOLD, 8, cw - 2.5 * mm)
            c.drawCentredString(x_cur + cw / 2.0, y_hdr - hdr_h + 2.1 * mm, txt)
            x_cur += cw
        return y_hdr - hdr_h

    y_cur = _draw_page_header()

    for r_data in rows:
        if y_cur - row_h < margin_bot + 6 * mm:
            c.showPage()
            page_num += 1
            y_cur = _draw_page_header()

        c.setLineWidth(0.45)
        c.rect(margin_x, y_cur - row_h, avail_w, row_h, stroke=1, fill=0)
        x_cur = margin_x
        for idx, (key, _col_title, _wmm, align) in enumerate(columns):
            cw = col_widths[idx]
            if idx > 0:
                c.line(x_cur, y_cur, x_cur, y_cur - row_h)
            val_str = str(r_data.get(key, "") or "")
            is_bold = bool(r_data.get("_bold")) or (key in ("KOLVO", "L_CUT", "H_CUT"))
            fnt = FONT_BOLD if is_bold else FONT_REG
            fsz = 8.2 if is_bold else 7.8
            c.setFont(fnt, fsz)
            txt = _fit_text(c, val_str, fnt, fsz, cw - 2.2 * mm)
            y_txt = y_cur - row_h + 1.6 * mm
            if align == "R":
                c.drawRightString(x_cur + cw - 1.2 * mm, y_txt, txt)
            elif align == "C":
                c.drawCentredString(x_cur + cw / 2.0, y_txt, txt)
            else:
                c.drawString(x_cur + 1.2 * mm, y_txt, txt)
            x_cur += cw
        y_cur -= row_h

    if footer_text:
        if y_cur - 7 * mm < margin_bot:
            c.showPage()
            page_num += 1
            y_cur = _draw_page_header()
        c.setFont(FONT_BOLD, 9.5)
        c.drawString(margin_x, y_cur - 5.5 * mm, footer_text)

    c.save()


def _draw_packets_pdf(target, bundle):
    if Canvas is None:
        raise RuntimeError("Библиотека reportlab не установлена.")
    _register_pdf_fonts()
    pw, ph = A4
    c = Canvas(target, pagesize=A4)
    svod_num = bundle["svod_num"]
    c.setTitle(f"Пакетики — Сводная № {svod_num}")

    packets = bundle.get("packets") or []
    if not packets:
        c.setFont(FONT_BOLD, 12)
        c.drawString(15 * mm, ph - 20 * mm, f"Сводная № {svod_num}: позиций для пакетиков (NOM.PACET=1) не найдено.")
        c.save()
        return

    margin_x = 10 * mm
    margin_top = 10 * mm
    margin_bot = 10 * mm
    full_w = pw - 2 * margin_x
    left_w = full_w * 0.62
    gap_w = 3 * mm
    right_w = full_w - left_w - gap_w
    row_h = 5.0 * mm
    y_cur = ph - margin_top

    for pkt in packets:
        items = pkt.get("items") or []
        card_h = max(46 * mm, 24 * mm + max(1, len(items)) * row_h + 15 * mm)
        if y_cur - card_h < margin_bot:
            c.showPage()
            y_cur = ph - margin_top

        y_top = y_cur
        y_bot = y_top - card_h

        c.setStrokeColor(black)
        c.setFillColor(black)
        c.setLineWidth(1.0)
        c.rect(margin_x, y_bot, full_w, card_h, stroke=1, fill=0)

        x_split = margin_x + left_w + gap_w / 2.0
        c.saveState()
        c.setDash(3, 3)
        c.setLineWidth(0.7)
        c.line(x_split, y_top, x_split, y_bot)
        c.restoreState()

        lx = margin_x + 2.5 * mm
        lw_in = left_w - 5 * mm
        rx = margin_x + left_w + gap_w + 2 * mm
        rw_in = right_w - 4 * mm

        c.setFont(FONT_BOLD, 14)
        c.drawString(lx, y_top - 6.5 * mm, f"ЗАКАЗ: {pkt['zaknum']}")
        c.setFont(FONT_BOLD, 9)
        hdr_r = f"Сводная № {svod_num}" + (f" | {pkt['ship_car']}" if pkt.get("ship_car") else "")
        c.drawRightString(lx + lw_in, y_top - 6.5 * mm, hdr_r)

        l_cols = [
            ("MATART",   "Артикул",      20 * mm, "L"),
            ("MATNAME",  "Наименование", lw_in - 56 * mm, "L"),
            ("EDIZM",    "Ед.",           9 * mm, "C"),
            ("KOLVO",    "Кол",          11 * mm, "R"),
            ("MATCOLOR", "Цвет",         16 * mm, "L"),
        ]
        yt = y_top - 9.5 * mm
        c.setLineWidth(0.7)
        c.rect(lx, yt - 5.2 * mm, lw_in, 5.2 * mm, stroke=1, fill=0)
        xc = lx
        c.setFont(FONT_BOLD, 7.5)
        for ci, (_, ct, cw, _) in enumerate(l_cols):
            if ci > 0:
                c.line(xc, yt, xc, yt - 5.2 * mm)
            c.drawCentredString(xc + cw / 2.0, yt - 3.8 * mm, ct)
            xc += cw
        yt -= 5.2 * mm

        c.setLineWidth(0.4)
        for it in items:
            c.rect(lx, yt - row_h, lw_in, row_h, stroke=1, fill=0)
            xc = lx
            for ci, (ck, _, cw, al) in enumerate(l_cols):
                if ci > 0:
                    c.line(xc, yt, xc, yt - row_h)
                if ck == "KOLVO":
                    kv = _to_float(it.get(ck), 0.0)
                    val = _fmt_num(kv, 0 if abs(kv - round(kv)) < 1e-4 else 2)
                else:
                    val = str(it.get(ck, "") or "")
                fnt = FONT_BOLD if ck == "KOLVO" else FONT_REG
                c.setFont(fnt, 7.6)
                txt = _fit_text(c, val, fnt, 7.6, cw - 1.8 * mm)
                if al == "R":
                    c.drawRightString(xc + cw - 1 * mm, yt - row_h + 1.4 * mm, txt)
                elif al == "C":
                    c.drawCentredString(xc + cw / 2.0, yt - row_h + 1.4 * mm, txt)
                else:
                    c.drawString(xc + 1 * mm, yt - row_h + 1.4 * mm, txt)
                xc += cw
            yt -= row_h

        c.setFont(FONT_BOLD, 24)
        big_zak = _fit_text(c, pkt["zaknum"], FONT_BOLD, 24, lw_in)
        c.drawString(lx, y_bot + 3.5 * mm, big_zak)

        c.setFont(FONT_BOLD, 10)
        c.drawString(rx, y_top - 6.0 * mm, f"ЗАКАЗ: {pkt['zaknum']}")
        if pkt.get("ship_car"):
            c.setFont(FONT_REG, 8)
            c.drawRightString(rx + rw_in, y_top - 6.0 * mm, pkt["ship_car"])

        r_cols = [
            ("MATNAME",  "Наименование", rw_in - 23 * mm, "L"),
            ("KOLVO",    "Кол",          10 * mm, "R"),
            ("MATCOLOR", "Цвет",         13 * mm, "L"),
        ]
        ytr = y_top - 9.5 * mm
        c.setLineWidth(0.7)
        c.rect(rx, ytr - 5.2 * mm, rw_in, 5.2 * mm, stroke=1, fill=0)
        xc = rx
        c.setFont(FONT_BOLD, 7.3)
        for ci, (_, ct, cw, _) in enumerate(r_cols):
            if ci > 0:
                c.line(xc, ytr, xc, ytr - 5.2 * mm)
            c.drawCentredString(xc + cw / 2.0, ytr - 3.8 * mm, ct)
            xc += cw
        ytr -= 5.2 * mm

        c.setLineWidth(0.4)
        for it in items:
            c.rect(rx, ytr - row_h, rw_in, row_h, stroke=1, fill=0)
            xc = rx
            for ci, (ck, _, cw, al) in enumerate(r_cols):
                if ci > 0:
                    c.line(xc, ytr, xc, ytr - row_h)
                if ck == "KOLVO":
                    kv = _to_float(it.get(ck), 0.0)
                    val = _fmt_num(kv, 0 if abs(kv - round(kv)) < 1e-4 else 2)
                else:
                    val = str(it.get(ck, "") or "")
                fnt = FONT_BOLD if ck == "KOLVO" else FONT_REG
                c.setFont(fnt, 7.3)
                txt = _fit_text(c, val, fnt, 7.3, cw - 1.5 * mm)
                if al == "R":
                    c.drawRightString(xc + cw - 0.8 * mm, ytr - row_h + 1.4 * mm, txt)
                else:
                    c.drawString(xc + 0.8 * mm, ytr - row_h + 1.4 * mm, txt)
                xc += cw
            ytr -= row_h

        c.setFont(FONT_REG, 8.5)
        c.drawString(rx, y_bot + 9.5 * mm, "Со склада выдал _______________")
        c.drawString(rx, y_bot + 3.5 * mm, "Получил _______________________")
        y_cur = y_bot - 4 * mm

    c.save()


def build_svod_form_pdf(bundle, form_key, target):
    svod_num = bundle["svod_num"]
    dt_str = (
        bundle["created_at"].strftime("%d.%m.%Y %H:%M")
        if isinstance(bundle.get("created_at"), datetime)
        else datetime.now().strftime("%d.%m.%Y %H:%M")
    )

    if form_key == "packets":
        _draw_packets_pdf(target, bundle)
        return

    if form_key == "dlinnomer":
        cols = [
            ("MATART",     "Артикул",      32, "L"),
            ("MATNAME",    "Наименование", 88, "L"),
            ("KOLVO",      "Кол-во",       22, "R"),
            ("EDIZM",      "Ед.",          12, "C"),
            ("MATCOLOR",   "Цвет",         24, "L"),
            ("OSTATOK_1C", "Остаток 1С",   18, "R"),
        ]
        rows = [
            {
                "MATART": clean_str(r.get("MATART")),
                "MATNAME": clean_str(r.get("MATNAME")),
                "KOLVO": _fmt_num(r.get("KOLVO"), 2),
                "EDIZM": clean_str(r.get("EDIZM")),
                "MATCOLOR": clean_str(r.get("MATCOLOR")),
                "OSTATOK_1C": _fmt_num(r.get("OSTATOK_1C"), 0) if r.get("OSTATOK_1C") is not None else "",
            }
            for r in (bundle.get("dlinnomer") or [])
        ]
        _draw_table_pdf(
            target,
            title=f"ЗАЯВКА НА МАТЕРИАЛЫ (ДЛИННОМЕР) № {svod_num}",
            subtitle=f"{dt_str} | Позиций: {len(rows)}",
            columns=cols,
            rows=rows,
            footer_text=f"Всего позиций длинномера: {len(rows)}  |  Выдал: _______________  Принял: _______________",
        )
        return

    if form_key == "shtuchka":
        cols = [
            ("SVOD_NUM",   "Св.№",         14, "C"),
            ("MATART",     "Артикул",      28, "L"),
            ("MATNAME",    "Наименование", 82, "L"),
            ("KOLVO",      "Кол-во",       20, "R"),
            ("ART_1C",     "Артикул 1С",   32, "L"),
            ("OSTATOK_1C", "Остаток 1С",   18, "R"),
        ]
        rows = [
            {
                "SVOD_NUM": str(svod_num),
                "MATART": clean_str(r.get("MATART")),
                "MATNAME": clean_str(r.get("MATNAME")),
                "KOLVO": _fmt_num(r.get("KOLVO"), 2),
                "ART_1C": clean_str(r.get("ART_1C")),
                "OSTATOK_1C": _fmt_num(r.get("OSTATOK_1C"), 0) if r.get("OSTATOK_1C") is not None else "",
            }
            for r in (bundle.get("shtuchka") or [])
        ]
        _draw_table_pdf(
            target,
            title=f"ЗАЯВКА НА МАТЕРИАЛЫ (ШТУЧКА) № {svod_num}",
            subtitle=f"{dt_str} | Позиций: {len(rows)}",
            columns=cols,
            rows=rows,
            footer_text=f"Всего штучных позиций: {len(rows)}  |  Выдал: _______________  Принял: _______________",
        )
        return

    if form_key == "moskitki":
        cols = [
            ("SHIP_CAR",  "Отгр/Маш",     22, "C"),
            ("ZAKNUM",    "Заказ",        28, "L"),
            ("KONID",     "К",             9, "C"),
            ("MATNAME",   "Наименование", 52, "L"),
            ("L",         "L",            14, "R"),
            ("H",         "H",            14, "R"),
            ("KOLVO",     "Шт",           10, "C"),
            ("L_CUT",     "L пил",        14, "R"),
            ("H_CUT",     "H пил",        14, "R"),
            ("DEDUCT",    "-мм",           9, "C"),
            ("COLORNAME", "Цвет",         20, "L"),
        ]
        ms_list = bundle.get("moskitki") or []
        total_ms = sum(int(r.get("KOLVO") or 0) for r in ms_list)
        rows = [
            {
                "SHIP_CAR": r.get("SHIP_CAR", ""),
                "ZAKNUM": r.get("ZAKNUM", ""),
                "KONID": r.get("KONID", ""),
                "MATNAME": r.get("MATNAME", ""),
                "L": _fmt_dim(r.get("L")),
                "H": _fmt_dim(r.get("H")),
                "KOLVO": str(r.get("KOLVO", 1)),
                "L_CUT": _fmt_dim(r.get("L_CUT")),
                "H_CUT": _fmt_dim(r.get("H_CUT")),
                "DEDUCT": str(r.get("DEDUCT", 64)),
                "COLORNAME": r.get("COLORNAME", ""),
            }
            for r in ms_list
        ]
        _draw_table_pdf(
            target,
            title=f"ЗАДАНИЕ: МОСКИТНЫЕ СЕТКИ — Сводная № {svod_num}",
            subtitle=f"{dt_str} | Всего М/С: {total_ms} шт.",
            columns=cols,
            rows=rows,
            footer_text=f"ИТОГО москитных сеток: {total_ms} шт.",
            landscape_mode=True,
        )
        return

    if form_key == "petli":
        cols = [
            ("SHIP_CAR", "Отгр/Маш",     24, "C"),
            ("ZAKNUM",   "Заказ",        30, "L"),
            ("MATART",   "Артикул",      26, "L"),
            ("MATNAME",  "Наименование", 66, "L"),
            ("MATCOLOR", "Цвет",         28, "L"),
            ("KOLVO",    "Кол-во",       16, "R"),
        ]
        p_list = bundle.get("petli") or []
        total_p = sum(_to_float(r.get("KOLVO"), 0.0) for r in p_list)
        rows = [
            {
                "SHIP_CAR": r.get("SHIP_CAR", ""),
                "ZAKNUM": r.get("ZAKNUM", ""),
                "MATART": r.get("MATART", ""),
                "MATNAME": r.get("MATNAME", ""),
                "MATCOLOR": r.get("MATCOLOR", ""),
                "KOLVO": _fmt_num(r.get("KOLVO"), 0),
            }
            for r in p_list
        ]
        _draw_table_pdf(
            target,
            title=f"ВЕДОМОСТЬ: ДВЕРНЫЕ ПЕТЛИ — Сводная № {svod_num}",
            subtitle=f"{dt_str} | Всего: {_fmt_num(total_p, 0)} шт.",
            columns=cols,
            rows=rows,
            footer_text=f"ИТОГО дверных петель: {_fmt_num(total_p, 0)} шт.",
        )
        return

    if form_key == "shtapik":
        cols = [
            ("SHIP_CAR", "Отгр/Маш",     24, "C"),
            ("ZAKNUM",   "Заказ",        30, "L"),
            ("MATART",   "Артикул",      28, "L"),
            ("MATNAME",  "Наименование", 54, "L"),
            ("MATCOLOR", "Цвет",         36, "L"),
            ("KOLVO",    "Метраж",       18, "R"),
        ]
        s_list = bundle.get("shtapik") or []
        total_s = sum(_to_float(r.get("KOLVO"), 0.0) for r in s_list)
        rows = [
            {
                "SHIP_CAR": r.get("SHIP_CAR", ""),
                "ZAKNUM": r.get("ZAKNUM", ""),
                "MATART": r.get("MATART", ""),
                "MATNAME": r.get("MATNAME", ""),
                "MATCOLOR": r.get("MATCOLOR", ""),
                "KOLVO": _fmt_num(r.get("KOLVO"), 2),
            }
            for r in s_list
        ]
        _draw_table_pdf(
            target,
            title=f"ВЕДОМОСТЬ: ШТАПИК — Сводная № {svod_num}",
            subtitle=f"{dt_str} | Всего: {_fmt_num(total_s, 2)} м/п.",
            columns=cols,
            rows=rows,
            footer_text=f"ИТОГО штапика: {_fmt_num(total_s, 2)} м/п.",
        )
        return

    raise ValueError(f"Неизвестная форма сводной: {form_key}")


def print_pdf_file_a4(pdf_path, printer_name=None):
    pdf_path = str(pdf_path)
    if sys.platform == "win32":
        if pdfium is not None and Image is not None:
            try:
                import win32print
                import win32ui
                import win32con
                from PIL import ImageWin

                target_printer = (printer_name or "").strip() or win32print.GetDefaultPrinter()
                if target_printer:
                    pdf = pdfium.PdfDocument(pdf_path)
                    hdc = win32ui.CreateDC()
                    hdc.CreatePrinterDC(target_printer)
                    doc_started = False
                    try:
                        horz_res = hdc.GetDeviceCaps(win32con.HORZRES)
                        vert_res = hdc.GetDeviceCaps(win32con.VERTRES)
                        dpi_x = hdc.GetDeviceCaps(win32con.LOGPIXELSX) or 300
                        dpi_y = hdc.GetDeviceCaps(win32con.LOGPIXELSY) or 300
                        render_scale = min(max(dpi_x, dpi_y, 200), 300) / 72.0

                        hdc.StartDoc(f"ERP Svod ({Path(pdf_path).name})")
                        doc_started = True
                        for idx in range(len(pdf)):
                            pil_img = pdf[idx].render(scale=render_scale).to_pil()
                            pw, ph = pil_img.size
                            if (pw > ph and horz_res < vert_res) or (pw < ph and horz_res > vert_res):
                                pil_img = pil_img.rotate(90, expand=True)
                                pw, ph = pil_img.size
                            fit_scale = min(horz_res / float(pw), vert_res / float(ph))
                            dst_w = max(1, int(round(pw * fit_scale)))
                            dst_h = max(1, int(round(ph * fit_scale)))
                            dst_x = (horz_res - dst_w) // 2
                            dst_y = (vert_res - dst_h) // 2
                            gray = pil_img.convert("L")
                            if gray.size != (dst_w, dst_h):
                                gray = gray.resize((dst_w, dst_h), Image.LANCZOS)
                            bw = gray.point(lambda p: 0 if p < 220 else 255, mode="L").convert("RGB")
                            hdc.StartPage()
                            ImageWin.Dib(bw).draw(hdc.GetHandleOutput(), (dst_x, dst_y, dst_x + dst_w, dst_y + dst_h))
                            hdc.EndPage()
                        hdc.EndDoc()
                        doc_started = False
                        return True
                    finally:
                        if doc_started:
                            try:
                                hdc.AbortDoc()
                            except Exception:
                                pass
                        pdf.close()
                        hdc.DeleteDC()
            except Exception:
                pass
        try:
            os.startfile(pdf_path, "print")
            return True
        except Exception:
            return False

    try:
        import subprocess
        cmd = ["lp", "-o", "fit-to-page"]
        if printer_name:
            cmd.extend(["-d", printer_name])
        cmd.append(pdf_path)
        subprocess.Popen(cmd)
        return True
    except Exception:
        return False


# ================= ЭКСПОРТ ВСЕЙ СВОДНОЙ В EXCEL (.XLSX) =================
def export_svod_to_excel(bundle, filepath):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _add_sheet(title, headers, rows_vals, widths):
        ws = wb.create_sheet(title=title[:31])
        for ci, h in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=ci, value=h)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
            ws.column_dimensions[get_column_letter(ci)].width = widths[ci - 1]
        ws.row_dimensions[1].height = 24
        for ri, rvals in enumerate(rows_vals, start=2):
            for ci, v in enumerate(rvals, start=1):
                cell = ws.cell(row=ri, column=ci, value=v)
                cell.font = body_font
                cell.border = border
        ws.freeze_panes = "A2"

    sv_num = bundle["svod_num"]
    _add_sheet(
        f"Длинномер {sv_num}",
        ["Артикул", "Наименование", "Кол-во", "Ед. изм.", "Цвет", "Остаток 1С"],
        [
            [
                r.get("MATART", ""), r.get("MATNAME", ""), round(_to_float(r.get("KOLVO")), 2),
                r.get("EDIZM", ""), r.get("MATCOLOR", ""),
                round(_to_float(r.get("OSTATOK_1C")), 2) if r.get("OSTATOK_1C") is not None else "",
            ]
            for r in (bundle.get("dlinnomer") or [])
        ],
        [20, 48, 12, 10, 22, 14],
    )
    _add_sheet(
        f"Штучка {sv_num}",
        ["Сводная №", "Артикул", "Наименование", "Кол-во", "Ед. изм.", "Артикул 1С", "Остаток 1С"],
        [
            [
                sv_num, r.get("MATART", ""), r.get("MATNAME", ""), round(_to_float(r.get("KOLVO")), 2),
                r.get("EDIZM", ""), r.get("ART_1C", ""),
                round(_to_float(r.get("OSTATOK_1C")), 2) if r.get("OSTATOK_1C") is not None else "",
            ]
            for r in (bundle.get("shtuchka") or [])
        ],
        [12, 20, 46, 12, 10, 22, 14],
    )
    pkt_rows = []
    for pkt in (bundle.get("packets") or []):
        for it in pkt["items"]:
            pkt_rows.append([
                pkt["zaknum"], pkt["ship_car"], it["MATART"], it["MATNAME"],
                it["EDIZM"], round(_to_float(it["KOLVO"]), 2), it["MATCOLOR"],
            ])
    _add_sheet(
        f"Пакетики {sv_num}",
        ["Заказ", "Отгр/Маш", "Артикул", "Наименование", "Ед. изм.", "Кол-во", "Цвет"],
        pkt_rows,
        [18, 14, 18, 44, 10, 10, 18],
    )
    _add_sheet(
        f"МС {sv_num}",
        ["Отгр/Маш", "Заказ", "Констр", "Наименование", "L", "H", "Кол-во", "L пил", "H пил", "Вычет", "Цвет"],
        [
            [
                r["SHIP_CAR"], r["ZAKNUM"], r["KONID"], r["MATNAME"],
                round(r["L"], 1), round(r["H"], 1), r["KOLVO"],
                round(r["L_CUT"], 1), round(r["H_CUT"], 1), r["DEDUCT"], r["COLORNAME"],
            ]
            for r in (bundle.get("moskitki") or [])
        ],
        [14, 18, 8, 34, 10, 10, 9, 10, 10, 8, 18],
    )
    _add_sheet(
        f"Петли {sv_num}",
        ["Отгр/Маш", "Заказ", "Артикул", "Наименование", "Цвет", "Кол-во"],
        [
            [r["SHIP_CAR"], r["ZAKNUM"], r["MATART"], r["MATNAME"], r["MATCOLOR"], round(r["KOLVO"], 2)]
            for r in (bundle.get("petli") or [])
        ],
        [14, 18, 18, 42, 20, 10],
    )
    _add_sheet(
        f"Штапик {sv_num}",
        ["Отгр/Маш", "Заказ", "Артикул", "Наименование", "Цвет", "Кол-во (м/п)"],
        [
            [r["SHIP_CAR"], r["ZAKNUM"], r["MATART"], r["MATNAME"], r["MATCOLOR"], round(r["KOLVO"], 3)]
            for r in (bundle.get("shtapik") or [])
        ],
        [14, 18, 20, 36, 26, 14],
    )
    _add_sheet(
        f"Заказы {sv_num}",
        ["Заказ", "Дата", "Отгрузка", "Машина", "Констр", "Издел", "Площадь", "Вес", "1К", "2К", "Пл. пак.", "Серия", "Цвет", "Примечание"],
        [
            [
                o["zaknum"], o.get("date_zay", ""), o["date_ship"], o["machine"],
                o["konstr"], o.get("izdel", 0), o["plosh"], o["ves"],
                o.get("sp_1k", 0), o.get("sp_2k", 0), o.get("plosh_sp", 0.0),
                o["seriya"], o["color"], o.get("prim", ""),
            ]
            for o in (bundle.get("orders") or [])
        ],
        [18, 12, 12, 10, 9, 9, 11, 10, 7, 7, 11, 18, 22, 26],
    )
    wb.save(filepath)
