# -*- coding: utf-8 -*-
"""
Модуль 24: zp_engine.py (Версия 2.3 — шпрос исключён из IMPOST_SHT/M по RAZDEL, MATNAME и MATART)
Движок расчёта показателей заработной платы (таблицы CCALC.ZP и CCALC.ZP_RULES).
Изменения v1.6:
  - Москитные сетки из BASE10 разделены на оконные (`MS_SHT`, «М/С окн шт») и дверные
    (`MS_DVER_SHT`, «М/С дв шт», если BASE10.NAME содержит «дверн»). Авто-миграция ALTER TABLE.
  - Переделки и нестандарт ПВХ/СП (`NESTANDART_PVH`, `PEREDELKA_PVH`, `NESTANDART_SP`, `PEREDELKA_SP`):
    расчёт по `BASE3.KOLVO`, единица измерения — штуки (`шт.`).
"""

import math
import re
from pathlib import Path
from datetime import date, datetime

from config_db import (
    SRC_DB,
    MIN_SHIP_DATE,
    connect_db,
    parse_db_date,
    format_date_obj,
    is_non_zero_flag,
    clean_str,
)


# ================= МЕТАДАННЫЕ КОЛОНОК ТАБЛИЦЫ CCALC.ZP =================
# (db_col, title, width_px, fmt_type)
ZP_DISPLAY_COLUMNS = [
    ("ZP_NUM",          "ЗП №",                  74, "zpnum"),
    ("ZAKNUM",          "Заказ",                110, "str"),
    ("KONNUM",          "Констр.",               62, "int"),
    ("KOLVO_KON",       "Кол-во к.",             68, "int"),
    ("DATE_ZAY",        "Дата заявки",           88, "date"),
    ("DATE_SHIP",       "Отгрузка",              86, "date"),
    ("COLOR",           "Цвет",                 115, "str"),
    ("OKNA_SHT",        "Окна шт",               62, "int"),
    ("OKNA_MKV",        "Окна м²",               70, "f3"),
    ("DVERI_SHT",       "Двери шт",              66, "int"),
    ("DVERI_MKV",       "Двери м²",              72, "f3"),
    ("GLUHAR_SHT",      "Глух. шт",              64, "int"),
    ("GLUHAR_MKV",      "Глух. м²",              72, "f3"),
    ("RAMA_SHT",        "Рамы шт",               64, "int"),
    ("RAMA_M",          "Рамы м",                72, "f3"),
    ("STVORKA_SHT",     "Ств. шт",               62, "int"),
    ("STVORKA_M",       "Ств. м",                72, "f3"),
    ("IMPOST_SHT",      "Имп. шт",               62, "int"),
    ("IMPOST_M",        "Имп. м",                70, "f3"),
    ("SHTULP_SHT",      "Штл. шт",               62, "int"),
    ("SHTULP_M",        "Штл. м",                68, "f3"),
    ("POROG_SHT",       "Пор. шт",               60, "int"),
    ("POROG_M",         "Пор. м",                68, "f3"),
    ("ARM_STD_M",       "Арм. стд м",            80, "f3"),
    ("ARM_DVER_M",      "Арм. дв м",             78, "f3"),
    ("REZINA_M",        "Резина м",              76, "f3"),
    ("BRUS_M",          "Брус м",                70, "f3"),
    ("SHTAPIK_M",       "Штапик м",              76, "f3"),
    ("DOBORKI_M",       "Доборки м",             78, "f3"),
    ("OTLIV_M",         "Отливы м",              76, "f3"),
    ("OTLIV_SPEC_M",    "Отл. спец м",           84, "f3"),
    ("PODOKONNIK_M",    "Подок. м",              76, "f3"),
    ("MS_SHT",          "М/С окн шт",            74, "int"),
    ("MS_DVER_SHT",     "М/С дв шт",             70, "int"),
    ("DRENAZH_SHT",     "Дренаж",                62, "int"),
    ("PETLI_DVER_SHT",  "Петли дв",              66, "int"),
    ("KOPYTA_DVER_SHT", "Копыта",                62, "int"),
    ("ZAMKI_DVER_SHT",  "Замки дв",              66, "int"),
    ("TUAL_GARN_SHT",   "Туал. гарн",            72, "int"),
    ("SHPING_DVER_SHT", "Шпинг. дв",             72, "int"),
    ("SHTULP_MECH_SHT", "Штульп мех",            76, "int"),
    ("NAZHIM_SHT",      "Нажимн.",               64, "int"),
    ("OFIS_RUCHKA_SHT", "Офисн. р.",             68, "int"),
    ("RUCHKA_OKN_SHT",  "Ручка окн",             72, "int"),
    ("RAZDVIZH_SHT",    "Раздвиж.",              68, "int"),
    ("SP_1KAM",         "СП 1к м²",              72, "f3"),
    ("SP_1KAM_SHT",     "СП 1к шт",              66, "int"),
    ("SP_2KAM",         "СП 2к м²",              72, "f3"),
    ("SP_2KAM_SHT",     "СП 2к шт",              66, "int"),
    ("SENDVICH",        "Сэндв. м²",             74, "f3"),
    ("SENDVICH_SHT",    "Сэндв. шт",             68, "int"),
    ("ST_MKV",          "СТ м²",                 68, "f3"),
    ("SF_MKV",          "СФ м²",                 68, "f3"),
    ("SHPR_SHT",        "ШПР шт",                66, "int"),
    ("SN_MKV",          "SN м²",                 70, "f3"),
    ("DISTANCIYA_M",    "Дистанц. м",            78, "f3"),
    ("NESTANDART_PVH",  "Нест. ПВХ шт",          84, "int"),
    ("PEREDELKA_PVH",   "Перед. ПВХ шт",         88, "int"),
    ("NESTANDART_SP",   "Нест. СП шт",           82, "int"),
    ("PEREDELKA_SP",    "Перед. СП шт",          86, "int"),
    ("ARKI_SHT",        "Арки шт",               60, "int"),
    ("NEPRYAMYE_SHT",   "Непр. шт",              64, "int"),
]

# Блок колонок, который в Excel делится на "# белый" и "Цветной" (от Окна шт до Штл. м включительно)
COLOR_SPLIT_COLS = (
    "OKNA_SHT", "OKNA_MKV",
    "DVERI_SHT", "DVERI_MKV",
    "GLUHAR_SHT", "GLUHAR_MKV",
    "RAMA_SHT", "RAMA_M",
    "STVORKA_SHT", "STVORKA_M",
    "IMPOST_SHT", "IMPOST_M",
    "SHTULP_SHT", "SHTULP_M",
)
COLOR_SPLIT_COL_SET = set(COLOR_SPLIT_COLS)

FIRST_SUM_COL = "OKNA_SHT"
WHITE_LABEL = "# белый"
COLORED_LABEL = "Цветной"

# Стартовые правила для справочника CCALC.ZP_RULES
DEFAULT_ZP_RULES = [
    ("DOOR_SASH",         "BASE7",          "MATNAME_CONTAINS", "створка двери|т118|t118|т94|t94", "",
     "Маркеры дверной створки при PROFILTYPE=2"),
    ("ARM_DVER_M",        "BASE7",          "NORM_CONTAINS",    "40x50|50x40|35x42", "саморез|винт",
     "Дверное армирование: ТОЛЬКО 40x50, 50x40, 35x42 (x/х нормализуются)"),
    ("DOBORKI_M",         "BASE3",          "MATNAME_CONTAINS", "добор|соединитель|соеденитель|расширит|статич",
     "армир|мехсоединитель|уплотн|саморез|винт",
     "Доборные и соединительные профили в м/п., без армирования (в т.ч. 35x20 под Н2)"),
    ("OTLIV_BASE",        "BASE3",          "MATNAME_CONTAINS", "отлив|козыр", "заглуш|накладк|саморез|винт",
     "Общая маска отливов и козырьков в м/п."),
    ("OTLIV_SPEC_M",      "BASE3",          "COLOR_CONTAINS",   "спец гн", "",
     "Критерий отнесения отлива/козырька в спец-отливы по цвету BASE3"),
    ("PODOKONNIK_M",      "BASE3",          "COLOR_EXACT",      "#белый", "заглуш|накладк",
     "Подоконники в м/п. строго с цветом #белый"),
    ("REZINA_M",          "BASE3",          "MATNAME_CONTAINS", "уплотн", "шнур|м/с|моск|под брус|561013-005уп",
     "Уплотнители в м/п. без шнура м/с и без уплотнителя под брус"),
    ("BRUS_M",            "BASE3",          "MATNAME_CONTAINS", "подставоч|561013-005", "уплотн|саморез|винт",
     "Подставочный профиль (брус) в м/п."),
    ("MS_DVER_SHT",       "BASE10",         "MATNAME_CONTAINS", "дверн", "",
     "Дверные москитные сетки в BASE10.NAME (остальные идут в оконные М/С)"),
    ("DRENAZH_SHT",       "BASE3",          "MATNAME_CONTAINS", "колпачок водоотвода|261582", "",
     "Колпачки водоотвода из BASE3 (в расчете умножается на 2)"),
    ("PETLI_DVER_SHT",    "BASE3",          "MATNAME_CONTAINS", "петля дверн", "м/с|моск|накладк|колпач|винт|саморез",
     "Дверные петли по наличию 'Петля дверн' в BASE3.MATNAME"),
    ("KOPYTA_DVER_SHT",   "BASE3",          "MATNAME_CONTAINS", "копыто|34026-11040", "",
     "Угловые соединители двери (копыта) из BASE3 по названию или артикулу 34026-11040 (в расчете делится на 2)"),
    ("ZAMKI_DVER_SHT",    "BASE3",          "MATNAME_CONTAINS", "замок",
     "туалет|планк|ответн|сердцев|цилиндр|ключ|накладк|винт|саморез|армир",
     "Дверные замки в RAZDEL='фурнитура', шт."),
    ("TUAL_GARN_SHT",     "BASE3",          "MATNAME_CONTAINS", "туал гарн сам|туалетный гарнитур", "замок",
     "Туалетный гарнитур (без дубля строки замка)"),
    ("SHPING_DVER_SHT",   "BASE3",          "MATART_EXACT",     "388354", "",
     "Дверные шпингалеты — только артикул 388354"),
    ("NAZHIM_SHT",        "BASE3",          "MATNAME_CONTAINS", "нажимн", "",
     "Нажимные гарнитуры, шт."),
    ("OFIS_RUCHKA_SHT",   "BASE3",          "MATNAME_CONTAINS", "ручка офисн", "",
     "Офисные ручки, шт."),
    ("RUCHKA_OKN_SHT",    "BASE3",          "MATNAME_CONTAINS", "ручка окон", "м/с|моск|внутрипроем",
     "Оконные ручки без ручек м/с, шт."),
    ("RAZDVIZH_SHT",      "BASE3",          "MATNAME_CONTAINS", "комплект кареток internika|комплект vorne разд", "",
     "Раздвижные системы (пробелы нормализуются)"),
    ("SHPR_SHT",          "BASE14",         "MATNAME_CONTAINS", "соед.шпроса концевик|соед.шпроса крестовина", "накладк",
     "Шпросы (шт.) из BASE14 (в расчете умножаются на кол-во конструкций)"),
    ("SP_SKIP_CUSTOM",    "BASE6",          "MATNAME_CONTAINS", "-z-", "",
     "Заказные пакеты: игнорируются в расчете заполнений (1к/2к/СД/СТ/СФ/SN)"),
    ("SN_STANDARD_GLASS", "GLASS_FORMULAS", "GLASS_EXACT",      "4|4i", "",
     "Стандартные стёкла в GLASS_FORMULAS (пустые слои '0' игнорируются; остальное -> SN)"),
    ("NESTANDART_PVH",    "BASE3",          "MATNAME_CONTAINS", "работа по нестанд конструкц", "",
     "Нестандарт ПВХ (шт., из BASE3.KOLVO)"),
    ("PEREDELKA_PVH",     "BASE3",          "MATNAME_CONTAINS", "работа по переделке издели", "",
     "Переделка ПВХ (шт., из BASE3.KOLVO)"),
    ("NESTANDART_SP",     "BASE3",          "MATNAME_CONTAINS", "работа по нестанд пакет", "",
     "Нестандарт СП (шт., из BASE3.KOLVO)"),
    ("PEREDELKA_SP",      "BASE3",          "MATNAME_CONTAINS", "работа по переделке пакет", "",
     "Переделка СП (шт., из BASE3.KOLVO)"),
]

EMPTY_GLASS_TOKENS = {'', '0', '0.0', '0,0', '-', '—', 'нет', 'none', 'null'}


# ================= ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ НОРМАЛИЗАЦИИ И ГЕОМЕТРИИ =================
def _norm_spaces(text):
    return re.sub(r'\s+', ' ', clean_str(text).lower()).strip()


def _norm_spname_key(text):
    s = _norm_spaces(text).lstrip('*').strip()
    s = re.sub(r'\s*([()\-])\s*', r'\1', s)
    return re.sub(r'\s+', ' ', s).strip()


def _norm_dot_spaces(text):
    return re.sub(r'\.\s+', '.', _norm_spaces(text))


def _norm_dim_text(text):
    s = _norm_spaces(text).replace('х', 'x').replace('×', 'x')
    return re.sub(r'\s*x\s*', 'x', s)


def _norm_exact_color(text):
    return re.sub(r'\s+', '', clean_str(text).lower())


def is_exact_white_color(color_val):
    """Строгое определение цвета '# белый' (допускает регистр и пробелы после '#')."""
    return _norm_exact_color(color_val) == '#белый'


def _norm_glass_token(text):
    return re.sub(r'\s+', '', clean_str(text).lower())


def _extract_kon_num(row):
    k = row.get('KONNUM')
    if k not in (None, '', 0, '0'):
        try:
            return int(k)
        except (ValueError, TypeError):
            pass
    kid = row.get('KONID')
    if kid not in (None, '', 0, '0'):
        try:
            return int(kid)
        except (ValueError, TypeError):
            pass
    return None


def _is_mp_edizm(edizm):
    e = _norm_spaces(edizm)
    return (not e) or ('м/п' in e) or (e in ('м', 'м.', 'мп', 'м.п.', 'м.п'))


def _is_sht_edizm(edizm):
    e = _norm_spaces(edizm)
    return (not e) or ('шт' in e) or ('компл' in e) or ('к-т' in e)


def _split_tokens(pattern_text):
    return [t.strip() for t in str(pattern_text or '').split('|') if t.strip()]


def _match_any_token(haystack, pattern_text, normalizer=_norm_spaces):
    if not pattern_text:
        return False
    h = normalizer(haystack)
    if not h:
        return False
    for tok in _split_tokens(pattern_text):
        nt = normalizer(tok)
        if nt and nt in h:
            return True
    return False


def _match_exact_token(value, pattern_text, normalizer=_norm_spaces):
    if not pattern_text:
        return False
    v = normalizer(value)
    if not v:
        return False
    for tok in _split_tokens(pattern_text):
        if v == normalizer(tok):
            return True
    return False


def _to_float(val, default=0.0):
    if val is None:
        return default
    try:
        return float(str(val).replace(',', '.').strip())
    except (ValueError, TypeError):
        return default


def _parse_geometry_points(geom_str):
    if not geom_str:
        return []
    pts = []
    for token in str(geom_str).strip().split('|'):
        token = token.strip()
        if ';' not in token:
            continue
        x_s, y_s = token.split(';', 1)
        try:
            pts.append((float(x_s.replace(',', '.')), float(y_s.replace(',', '.'))))
        except ValueError:
            continue
    return pts


def _chain_polylines(segments, tol=5.0):
    segs = [list(s) for s in segments if len(s) >= 2]
    if not segs:
        return []
    chain = segs.pop(0)
    while segs:
        end_pt = chain[-1]
        best_idx, best_dist, reverse_seg = None, float('inf'), False
        for i, seg in enumerate(segs):
            d_s = math.hypot(seg[0][0] - end_pt[0], seg[0][1] - end_pt[1])
            d_e = math.hypot(seg[-1][0] - end_pt[0], seg[-1][1] - end_pt[1])
            if d_s < best_dist:
                best_dist, best_idx, reverse_seg = d_s, i, False
            if d_e < best_dist:
                best_dist, best_idx, reverse_seg = d_e, i, True
        if best_idx is None:
            break
        nxt = segs.pop(best_idx)
        if reverse_seg:
            nxt.reverse()
        chain.extend(nxt[1:] if best_dist <= tol else nxt)
    return chain


def _polygon_area_m2(pts):
    if len(pts) < 3:
        return 0.0
    area2 = 0.0
    n = len(pts)
    for i in range(n):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % n]
        area2 += x1 * y2 - x2 * y1
    return abs(area2) * 0.5 / 1_000_000.0


def _calc_frame_geom_area_m2(bar_rows):
    segs, all_pts, h_lens, v_lens = [], [], [], []
    for r in bar_rows:
        g_b = _parse_geometry_points(r.get("GEOMETRYB"))
        if len(g_b) >= 2:
            segs.append(g_b)
            all_pts.extend(g_b)
        else:
            all_pts.extend(_parse_geometry_points(r.get("GEOMETRY")))

        length = _to_float(r.get("LENGTH"), 0.0)
        if length > 0:
            or2 = clean_str(r.get("ORIENT2")).upper()
            orr = clean_str(r.get("ORIENT")).upper()
            if or2 == 'H' or orr in ('В', 'Н'):
                h_lens.append(length)
            elif or2 == 'V' or orr in ('Л', 'П'):
                v_lens.append(length)

    if len(segs) >= 3:
        poly_area = _polygon_area_m2(_chain_polylines(segs))
        if poly_area > 0.02:
            return poly_area

    if all_pts:
        xs = [p[0] for p in all_pts]
        ys = [p[1] for p in all_pts]
        bbox_area = (max(xs) - min(xs)) * (max(ys) - min(ys)) / 1_000_000.0
        if bbox_area > 0.02:
            return bbox_area

    if h_lens and v_lens:
        return max(max(h_lens) - 6.0, 0.0) * max(max(v_lens) - 6.0, 0.0) / 1_000_000.0

    return 0.0


def _classify_base6_infill(spname):
    s = _norm_spaces(spname)
    if not s:
        return None, False

    is_sf = ('факт' in s)

    if 'стекло' in s and (s.endswith('-с-') or s.endswith('-c-')):
        return 'st', is_sf
    if 'сендвич' in s or 'сэндвич' in s or 'панел' in s:
        return 'sandwich', is_sf

    m_k = re.search(r'-?\s*([123])\s*к\b', s)
    if m_k:
        return ('2k' if int(m_k.group(1)) >= 2 else '1k'), is_sf

    m_par = re.search(r'\(([^)]+)\)', s)
    formula = m_par.group(1) if m_par else s
    return ('2k' if formula.count('-') >= 4 else '1k'), is_sf


def _count_nonstd_glasses(spname, glass_formulas_map, std_glass_set):
    layers = glass_formulas_map.get(clean_str(spname))
    if layers is None:
        layers = glass_formulas_map.get(_norm_spaces(spname))
    if layers is None:
        layers = glass_formulas_map.get(_norm_spname_key(spname))
    if layers is None:
        return 0, False

    nonstd = 0
    for g in layers:
        gn = _norm_glass_token(g)
        if gn in EMPTY_GLASS_TOKENS:
            continue
        try:
            if float(gn.replace(',', '.')) == 0.0:
                continue
        except ValueError:
            pass
        if gn.startswith('сд') or 'сендв' in gn or 'сэндв' in gn or 'панел' in gn:
            continue
        if gn not in std_glass_set:
            nonstd += 1
    return nonstd, True


def _is_non_standard_angle(ang_val):
    if ang_val is None or str(ang_val).strip() in ('', '\\N', 'None'):
        return False
    a = abs(_to_float(ang_val, 0.0))
    if a <= 1.0:
        return False
    return not (abs(a - 45.0) <= 1.5 or abs(a - 90.0) <= 1.5)


def _extract_base3_work_qty(row):
    """Извлекает количество (шт.) для строк переделок и нестандарта строго из BASE3.KOLVO."""
    val = _to_float(row.get("KOLVO"), None)
    if val is None:
        val = _to_float(row.get("KOLVOCLEAR"), 0.0)
    return val


# ================= DDL: ТАБЛИЦЫ CCALC.ZP И CCALC.ZP_RULES =================
def ensure_zp_tables(conn=None):
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        with conn.cursor(buffered=True) as cur:
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ZP` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `ZP_NUM` VARCHAR(32) NOT NULL DEFAULT '',
                    `ZAKNUM` VARCHAR(64) NOT NULL,
                    `KONNUM` INT NOT NULL,
                    `KONID` INT NOT NULL DEFAULT 0,
                    `KOLVO_KON` INT NOT NULL DEFAULT 1,
                    `DATE_ZAY` DATE DEFAULT NULL,
                    `DATE_SHIP` DATE DEFAULT NULL,
                    `COLOR` VARCHAR(100) DEFAULT '',
                    `OKNA_SHT` INT NOT NULL DEFAULT 0,
                    `OKNA_MKV` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `DVERI_SHT` INT NOT NULL DEFAULT 0,
                    `DVERI_MKV` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `GLUHAR_SHT` INT NOT NULL DEFAULT 0,
                    `GLUHAR_MKV` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `RAMA_SHT` INT NOT NULL DEFAULT 0,
                    `RAMA_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `STVORKA_SHT` INT NOT NULL DEFAULT 0,
                    `STVORKA_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `IMPOST_SHT` INT NOT NULL DEFAULT 0,
                    `IMPOST_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `SHTULP_SHT` INT NOT NULL DEFAULT 0,
                    `SHTULP_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `POROG_SHT` INT NOT NULL DEFAULT 0,
                    `POROG_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `ARM_STD_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `ARM_DVER_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `REZINA_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `BRUS_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `SHTAPIK_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `DOBORKI_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `OTLIV_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `OTLIV_SPEC_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `PODOKONNIK_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `MS_SHT` INT NOT NULL DEFAULT 0,
                    `MS_DVER_SHT` INT NOT NULL DEFAULT 0,
                    `DRENAZH_SHT` INT NOT NULL DEFAULT 0,
                    `PETLI_DVER_SHT` INT NOT NULL DEFAULT 0,
                    `KOPYTA_DVER_SHT` INT NOT NULL DEFAULT 0,
                    `ZAMKI_DVER_SHT` INT NOT NULL DEFAULT 0,
                    `TUAL_GARN_SHT` INT NOT NULL DEFAULT 0,
                    `SHPING_DVER_SHT` INT NOT NULL DEFAULT 0,
                    `SHTULP_MECH_SHT` INT NOT NULL DEFAULT 0,
                    `NAZHIM_SHT` INT NOT NULL DEFAULT 0,
                    `OFIS_RUCHKA_SHT` INT NOT NULL DEFAULT 0,
                    `RUCHKA_OKN_SHT` INT NOT NULL DEFAULT 0,
                    `RAZDVIZH_SHT` INT NOT NULL DEFAULT 0,
                    `SP_1KAM` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `SP_1KAM_SHT` INT NOT NULL DEFAULT 0,
                    `SP_2KAM` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `SP_2KAM_SHT` INT NOT NULL DEFAULT 0,
                    `SENDVICH` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `SENDVICH_SHT` INT NOT NULL DEFAULT 0,
                    `ST_MKV` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `ST_SHT` INT NOT NULL DEFAULT 0,
                    `SF_MKV` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `SF_SHT` INT NOT NULL DEFAULT 0,
                    `SHPR_SHT` INT NOT NULL DEFAULT 0,
                    `SN_MKV` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `DISTANCIYA_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `NESTANDART_PVH` INT NOT NULL DEFAULT 0,
                    `PEREDELKA_PVH` INT NOT NULL DEFAULT 0,
                    `NESTANDART_SP` INT NOT NULL DEFAULT 0,
                    `PEREDELKA_SP` INT NOT NULL DEFAULT 0,
                    `ARKI_SHT` INT NOT NULL DEFAULT 0,
                    `NEPRYAMYE_SHT` INT NOT NULL DEFAULT 0,
                    `MANUAL_LOCK` TINYINT(1) NOT NULL DEFAULT 0,
                    `UPDATED_AT` TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    UNIQUE KEY `uq_zp_zak_kon` (`ZAKNUM`, `KONNUM`),
                    KEY `idx_zp_num` (`ZP_NUM`),
                    KEY `idx_zp_datezay` (`DATE_ZAY`),
                    KEY `idx_zp_dateship` (`DATE_SHIP`),
                    KEY `idx_zp_zaknum` (`ZAKNUM`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`ZP`")
            existing_zp_cols = {r[0].upper() for r in cur.fetchall()}
            migrations = [
                ("ZP_NUM",      "VARCHAR(32) NOT NULL DEFAULT '' AFTER `id`"),
                ("DATE_ZAY",    "DATE DEFAULT NULL AFTER `KOLVO_KON`"),
                ("MS_DVER_SHT", "INT NOT NULL DEFAULT 0 AFTER `MS_SHT`"),
                ("ST_MKV",      "DECIMAL(10,3) NOT NULL DEFAULT 0.000 AFTER `SENDVICH_SHT`"),
                ("ST_SHT",      "INT NOT NULL DEFAULT 0 AFTER `ST_MKV`"),
                ("SF_MKV",      "DECIMAL(10,3) NOT NULL DEFAULT 0.000 AFTER `ST_SHT`"),
                ("SF_SHT",      "INT NOT NULL DEFAULT 0 AFTER `SF_MKV`"),
                ("SHPR_SHT",    "INT NOT NULL DEFAULT 0 AFTER `SF_SHT`"),
                ("SN_MKV",      "DECIMAL(10,3) NOT NULL DEFAULT 0.000 AFTER `SHPR_SHT`"),
            ]
            for col_name, col_def in migrations:
                if col_name not in existing_zp_cols:
                    cur.execute(f"ALTER TABLE `{SRC_DB}`.`ZP` ADD COLUMN `{col_name}` {col_def}")

            cur.execute(f"SHOW INDEX FROM `{SRC_DB}`.`ZP` WHERE Key_name = 'idx_zp_num'")
            if not cur.fetchall():
                try:
                    cur.execute(f"ALTER TABLE `{SRC_DB}`.`ZP` ADD KEY `idx_zp_num` (`ZP_NUM`)")
                except Exception:
                    pass

            cur.execute(f"SHOW INDEX FROM `{SRC_DB}`.`ZP` WHERE Key_name = 'idx_zp_datezay'")
            if not cur.fetchall():
                try:
                    cur.execute(f"ALTER TABLE `{SRC_DB}`.`ZP` ADD KEY `idx_zp_datezay` (`DATE_ZAY`)")
                except Exception:
                    pass

            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ZP_RULES` (
                    `id` INT AUTO_INCREMENT PRIMARY KEY,
                    `field_code` VARCHAR(40) NOT NULL,
                    `source_table` VARCHAR(20) NOT NULL DEFAULT 'BASE3',
                    `match_type` VARCHAR(32) NOT NULL DEFAULT 'MATNAME_CONTAINS',
                    `pattern_text` VARCHAR(500) NOT NULL DEFAULT '',
                    `exclude_text` VARCHAR(500) NOT NULL DEFAULT '',
                    `is_active` TINYINT(1) NOT NULL DEFAULT 1,
                    `comment_text` VARCHAR(255) DEFAULT '',
                    UNIQUE KEY `uq_zprules_field` (`field_code`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            cur.executemany(
                f"""
                INSERT IGNORE INTO `{SRC_DB}`.`ZP_RULES`
                (`field_code`, `source_table`, `match_type`, `pattern_text`, `exclude_text`, `is_active`, `comment_text`)
                VALUES (%s, %s, %s, %s, %s, 1, %s)
                """,
                DEFAULT_ZP_RULES,
            )

            # Авто-миграция правила KOPYTA_DVER_SHT: добавляем артикул 34026-11040 в существующую БД
            cur.execute(
                f"SELECT `pattern_text` FROM `{SRC_DB}`.`ZP_RULES` WHERE `field_code` = 'KOPYTA_DVER_SHT'"
            )
            row_kop = cur.fetchone()
            if row_kop is not None:
                cur_pat = clean_str(row_kop[0])
                if '34026-11040' not in cur_pat.lower():
                    new_pat = f"{cur_pat}|34026-11040" if cur_pat else "копыто|34026-11040"
                    cur.execute(
                        f"UPDATE `{SRC_DB}`.`ZP_RULES` SET `pattern_text` = %s WHERE `field_code` = 'KOPYTA_DVER_SHT'",
                        (new_pat,),
                    )

            conn.commit()
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def load_zp_rules(conn=None):
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        ensure_zp_tables(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`ZP_RULES` ORDER BY `id` ASC")
            return {r['field_code']: r for r in cur.fetchall()}
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def save_zp_rule(field_code, source_table, match_type, pattern_text, exclude_text, is_active=1, comment_text=''):
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        with conn.cursor() as cur:
            cur.execute(
                f"""
                INSERT INTO `{SRC_DB}`.`ZP_RULES`
                (`field_code`, `source_table`, `match_type`, `pattern_text`, `exclude_text`, `is_active`, `comment_text`)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
                ON DUPLICATE KEY UPDATE
                    `source_table` = VALUES(`source_table`),
                    `match_type` = VALUES(`match_type`),
                    `pattern_text` = VALUES(`pattern_text`),
                    `exclude_text` = VALUES(`exclude_text`),
                    `is_active` = VALUES(`is_active`),
                    `comment_text` = VALUES(`comment_text`)
                """,
                (field_code, source_table, match_type, pattern_text, exclude_text, int(bool(is_active)), comment_text),
            )
            conn.commit()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def reset_zp_rules_to_defaults():
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        with conn.cursor() as cur:
            cur.executemany(
                f"""
                INSERT INTO `{SRC_DB}`.`ZP_RULES`
                (`field_code`, `source_table`, `match_type`, `pattern_text`, `exclude_text`, `is_active`, `comment_text`)
                VALUES (%s, %s, %s, %s, %s, 1, %s)
                ON DUPLICATE KEY UPDATE
                    `source_table` = VALUES(`source_table`),
                    `match_type` = VALUES(`match_type`),
                    `pattern_text` = VALUES(`pattern_text`),
                    `exclude_text` = VALUES(`exclude_text`),
                    `is_active` = 1,
                    `comment_text` = VALUES(`comment_text`)
                """,
                DEFAULT_ZP_RULES,
            )
            conn.commit()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= УПРАВЛЕНИЕ НОМЕРОМ РАСЧЁТА «ЗП №» И СПИСКОМ ИЗ EXCEL =================
def _natural_sort_key(text):
    s = clean_str(text)
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r'(\d+)', s)]


def get_next_zp_num():
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        with conn.cursor(buffered=True) as cur:
            cur.execute(
                f"SELECT DISTINCT `ZP_NUM` FROM `{SRC_DB}`.`ZP` "
                f"WHERE `ZP_NUM` IS NOT NULL AND TRIM(`ZP_NUM`) != ''"
            )
            max_n = 0
            for (val,) in cur.fetchall():
                s = clean_str(val)
                if s.isdigit():
                    max_n = max(max_n, int(s))
                else:
                    m = re.search(r'(\d+)$', s)
                    if m:
                        max_n = max(max_n, int(m.group(1)))
            return str(max_n + 1)
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_distinct_zp_nums():
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"""
                SELECT
                    TRIM(`ZP_NUM`) AS zp_num,
                    COUNT(DISTINCT `ZAKNUM`) AS orders_cnt,
                    COUNT(*) AS rows_cnt,
                    MAX(`DATE_SHIP`) AS max_ship
                FROM `{SRC_DB}`.`ZP`
                WHERE `ZP_NUM` IS NOT NULL AND TRIM(`ZP_NUM`) != ''
                GROUP BY TRIM(`ZP_NUM`)
            """)
            items = [
                {
                    'zp_num': clean_str(r.get('zp_num')),
                    'orders_cnt': int(r.get('orders_cnt') or 0),
                    'rows_cnt': int(r.get('rows_cnt') or 0),
                    'max_ship': parse_db_date(r.get('max_ship')),
                }
                for r in cur.fetchall()
                if clean_str(r.get('zp_num'))
            ]
            items.sort(key=lambda x: _natural_sort_key(x['zp_num']), reverse=True)
            return items
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_zp_rows_by_zp_num(zp_num):
    target = clean_str(zp_num)
    if not target:
        return []
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(
                f"""
                SELECT * FROM `{SRC_DB}`.`ZP`
                WHERE TRIM(`ZP_NUM`) = %s
                ORDER BY `DATE_SHIP` ASC, `ZAKNUM` ASC, `KONNUM` ASC
                """,
                (target,),
            )
            return cur.fetchall()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def assign_zp_num_to_rows(row_ids, zp_num):
    clean_ids = sorted({int(rid) for rid in (row_ids or []) if rid is not None})
    if not clean_ids:
        return 0
    val = clean_str(zp_num)[:32]
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        ph = ", ".join(["%s"] * len(clean_ids))
        with conn.cursor() as cur:
            cur.execute(
                f"UPDATE `{SRC_DB}`.`ZP` SET `ZP_NUM` = %s WHERE `id` IN ({ph})",
                tuple([val] + clean_ids),
            )
            updated = cur.rowcount
            conn.commit()
            return updated
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def check_orders_in_zp_db(zaknums):
    clean_zaks = sorted({clean_str(z) for z in (zaknums or []) if clean_str(z)})
    if not clean_zaks:
        return {}
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        res = {}
        batch_size = 100
        with conn.cursor(dictionary=True, buffered=True) as cur:
            for i in range(0, len(clean_zaks), batch_size):
                batch = [z.lower() for z in clean_zaks[i:i + batch_size]]
                ph = ", ".join(["%s"] * len(batch))
                cur.execute(
                    f"""
                    SELECT `ZAKNUM`,
                           COUNT(*) AS cnt,
                           GROUP_CONCAT(DISTINCT NULLIF(TRIM(`ZP_NUM`), '') ORDER BY `ZP_NUM` SEPARATOR ', ') AS zp_nums
                    FROM `{SRC_DB}`.`ZP`
                    WHERE LOWER(TRIM(`ZAKNUM`)) IN ({ph})
                    GROUP BY `ZAKNUM`
                    """,
                    tuple(batch),
                )
                for r in cur.fetchall():
                    zk = clean_str(r.get('ZAKNUM'))
                    zp_raw = clean_str(r.get('zp_nums'))
                    res[zk.lower()] = {
                        'zaknum': zk,
                        'rows_cnt': int(r.get('cnt') or 0),
                        'zp_nums': [x.strip() for x in zp_raw.split(',') if x.strip()] if zp_raw else [],
                    }
        return res
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def read_orders_from_excel(filepath):
    path = Path(filepath)
    ext = path.suffix.lower()

    raw_rows = []
    if ext in ('.xlsx', '.xlsm', '.xltx'):
        import openpyxl
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        try:
            ws = wb.active
            for row in ws.iter_rows(values_only=True):
                raw_rows.append(list(row))
        finally:
            wb.close()
    elif ext == '.xls':
        try:
            import pandas as pd
            df = pd.read_excel(str(path), header=None)
            raw_rows = df.values.tolist()
        except Exception as e:
            raise RuntimeError(
                f"Не удалось прочитать старый формат .xls ({e}).\n"
                f"Пересохраните файл в формате .xlsx или установите пакет xlrd."
            )
    else:
        raise ValueError(f"Неподдерживаемый формат файла: {ext} (ожидается .xlsx или .xls)")

    if not raw_rows:
        return [], "Пустой файл"

    header_tokens = ('№заказа', '№ заказа', 'номер заказа', 'zaknum', 'заказчи', 'заказчик', 'заказ')
    skip_values = {
        'заказ', '№заказа', '№ заказа', 'номер заказа', 'zaknum', 'заказчи', 'заказчик',
        'итого', 'всего', 'сумма', 'total', 'sum'
    }

    target_col = None
    start_row = 0
    header_label = ""

    for r_idx, row in enumerate(raw_rows[:15]):
        for c_idx, cell in enumerate(row):
            txt = re.sub(r'\s+', ' ', clean_str(cell).lower())
            if not txt:
                continue
            if any(tok == txt or tok in txt for tok in header_tokens):
                if any(bad in txt for bad in ('дата', 'площад', 'кол-во', 'колич', 'сумм', 'адрес', 'примеч')):
                    continue
                target_col = c_idx
                start_row = r_idx + 1
                header_label = clean_str(cell)
                break
        if target_col is not None:
            break

    if target_col is None:
        max_cols = max((len(r) for r in raw_rows[:50]), default=0)
        for c_idx in range(max_cols):
            non_empty = [clean_str(r[c_idx]) for r in raw_rows[:50] if c_idx < len(r) and clean_str(r[c_idx])]
            if non_empty:
                target_col = c_idx
                start_row = 0
                header_label = f"Столбец {c_idx + 1} (без заголовка)"
                break

    if target_col is None:
        return [], "Не найдено данных"

    orders = []
    seen = set()
    for row in raw_rows[start_row:]:
        if target_col >= len(row):
            continue
        val = row[target_col]
        if isinstance(val, float) and val.is_integer():
            s = str(int(val))
        else:
            s = clean_str(val)
        if not s:
            continue
        s_low = re.sub(r'\s+', ' ', s.lower())
        if s_low in skip_values or s_low.startswith('итого') or s_low.startswith('всего'):
            continue
        if s_low not in seen:
            seen.add(s_low)
            orders.append(s)

    return orders, header_label


# ================= ВНУТРЕННИЕ ПОМОЩНИКИ ВЫБОРКИ ИЗ CCALC =================
def _get_table_columns(cur, table_name):
    cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`{table_name}`")
    return [r[0] for r in cur.fetchall()]


def _find_col(cols, exact_list, substr_list=()):
    cmap = {c.strip().lower(): c for c in cols}
    for cand in exact_list:
        if cand.lower() in cmap:
            return cmap[cand.lower()]
    for c in cols:
        cl = c.strip().lower()
        if any(sub.lower() in cl for sub in substr_list):
            return c
    return None


def _load_glass_formulas_map(conn):
    gmap = {}
    with conn.cursor(buffered=True) as cur_m:
        cur_m.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'GLASS_FORMULAS'")
        if not cur_m.fetchone():
            return gmap
        gf_cols = _get_table_columns(cur_m, 'GLASS_FORMULAS')

    sp_col = _find_col(gf_cols, ['spname', 'SPNAME'], ['spname'])
    layer_cols = [c for c in gf_cols if re.fullmatch(r'g\d+', c.strip(), flags=re.IGNORECASE)]
    layer_cols.sort(key=lambda c: int(re.sub(r'\D', '', c)))
    if not sp_col or not layer_cols:
        return gmap

    sel_layers = ", ".join(f"`{c}`" for c in layer_cols)
    with conn.cursor(dictionary=True, buffered=True) as cur:
        cur.execute(f"SELECT `{sp_col}` AS SPNAME, {sel_layers} FROM `{SRC_DB}`.`GLASS_FORMULAS`")
        for r in cur.fetchall():
            sp_raw = clean_str(r.get('SPNAME'))
            if not sp_raw:
                continue
            layers = [clean_str(r.get(lc)) for lc in layer_cols]
            gmap[sp_raw] = layers
            gmap[_norm_spaces(sp_raw)] = layers
            gmap[_norm_spname_key(sp_raw)] = layers
    return gmap


def fetch_eligible_orders_from_list11(date_from=None, date_to=None):
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST11`")
            cols11 = [r['Field'] for r in cur.fetchall()]
            c_zak = _find_col(cols11, ['Заказчи', 'Заказчик', 'Заказ', 'ZAKNUM'], ['заказ', 'zak']) or cols11[0]
            c_ship = _find_col(cols11, ['Дата отгрузки', 'дата отгрузки', 'Отгрузка'], ['отгруз', 'ship'])
            c_date = _find_col(cols11, ['дата заявки', 'Дата заявки', 'Дата'], ['дата заяв', 'дата'])
            c_prof = _find_col(cols11, ['Проф', 'проф'], ['проф'])

            sel_ship = f"`{c_ship}` AS D_SHIP" if c_ship else "NULL AS D_SHIP"
            sel_date = f"`{c_date}` AS D_ZAY" if c_date else "NULL AS D_ZAY"
            sel_prof = f"`{c_prof}` AS PROF" if c_prof else "'' AS PROF"

            cur.execute(
                f"SELECT `{c_zak}` AS ZAKNUM, {sel_ship}, {sel_date}, {sel_prof} "
                f"FROM `{SRC_DB}`.`LIST11` WHERE `{c_zak}` IS NOT NULL"
            )
            res = {}
            min_d = date_from or MIN_SHIP_DATE
            for r in cur.fetchall():
                zk = clean_str(r.get('ZAKNUM'))
                if not zk:
                    continue
                if clean_str(r.get('PROF')).lower() in ('ав', 'алюминий'):
                    continue
                d_ship = parse_db_date(r.get('D_SHIP')) or parse_db_date(r.get('D_ZAY'))
                if not d_ship:
                    continue
                if date_from:
                    if d_ship < date_from:
                        continue
                else:
                    if d_ship <= min_d:
                        continue
                if date_to and d_ship > date_to:
                    continue
                if zk not in res or d_ship > res[zk]:
                    res[zk] = d_ship
            return res
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= ОСНОВНОЙ ДВИЖОК РАСЧЁТА CCALC.ZP =================
def _rule_matches(rule, text, normalizer=_norm_spaces, exact=False):
    if not rule or not int(rule.get('is_active', 1)):
        return False
    pat = rule.get('pattern_text', '')
    exc = rule.get('exclude_text', '')
    if exc and _match_any_token(text, exc, normalizer=normalizer):
        return False
    if exact:
        return _match_exact_token(text, pat, normalizer=normalizer)
    return _match_any_token(text, pat, normalizer=normalizer)


def calculate_and_save_zp(zaknums, date_ship_map=None, date_zay_map=None, progress_cb=None):
    clean_zaks = sorted({clean_str(z) for z in (zaknums or []) if clean_str(z)})
    stats = {'orders': len(clean_zaks), 'constructions': 0, 'saved': 0, 'missing_formulas': [], 'errors': []}
    if not clean_zaks:
        return stats

    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        rules = load_zp_rules(conn)
        glass_formulas_map = _load_glass_formulas_map(conn)

        with conn.cursor(buffered=True) as cur_meta:
            b3_cols = _get_table_columns(cur_meta, 'BASE3')
            b3_color_col = _find_col(b3_cols, ['MATCOLOR', 'MATKOLOR', 'COLOR', 'COLORNAME'], ['color', 'kolor', 'цвет'])

            b7_cols = _get_table_columns(cur_meta, 'BASE7')
            b7_has_barcodeizd = any(c.upper() == 'BARCODEIZD' for c in b7_cols)
            b7_has_code_detal = any(c.upper() == 'CODE_DETAL' for c in b7_cols)
            b7_has_razdel = any(c.upper() == 'RAZDEL' for c in b7_cols)

            cur_meta.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'BASE14'")
            has_base14 = bool(cur_meta.fetchone())
            b14_meta = {}
            if has_base14:
                b14_cols = _get_table_columns(cur_meta, 'BASE14')
                b14_meta['matname'] = _find_col(b14_cols, ['MATNAME', 'NAME'], ['matname', 'name'])
                b14_meta['kolvo'] = _find_col(b14_cols, ['KOLVOCLEAR', 'KOLVO', 'QTY'], ['kolvo'])
                b14_meta['l'] = _find_col(b14_cols, ['L', 'LENGTH'], [])
                b14_meta['ramaid'] = _find_col(b14_cols, ['RAMAID'], ['rama'])
                b14_meta['matart'] = _find_col(b14_cols, ['MATART'], ['art'])

            cur_meta.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'BASE10'")
            has_base10 = bool(cur_meta.fetchone())
            b10_name_col = None
            if has_base10:
                b10_cols = _get_table_columns(cur_meta, 'BASE10')
                b10_name_col = _find_col(b10_cols, ['NAME', 'MSNAME', 'MATNAME'], ['name'])

        ship_map = dict(date_ship_map or {})
        zay_map = dict(date_zay_map or {})
        if not ship_map or not zay_map or any(zk not in zay_map for zk in clean_zaks):
            try:
                all_dates = fetch_orders_like_zakazy(min_ship_date=date(2000, 1, 1), include_empty_ship_date=True)
                for zk in clean_zaks:
                    d_info = all_dates.get(zk)
                    if d_info:
                        if zk not in ship_map and d_info.get('date_ship') is not None:
                            ship_map[zk] = d_info.get('date_ship')
                        if zk not in zay_map and d_info.get('date_zay') is not None:
                            zay_map[zk] = d_info.get('date_zay')
            except Exception:
                pass

        batch_size = 40
        all_zp_rows = []
        missing_formulas_set = set()

        for b_start in range(0, len(clean_zaks), batch_size):
            batch = clean_zaks[b_start:b_start + batch_size]
            if progress_cb:
                progress_cb(f"Расчёт ЗП: заказы {b_start + 1}..{min(b_start + batch_size, len(clean_zaks))} из {len(clean_zaks)}...")

            ph = ", ".join(["%s"] * len(batch))
            t_batch = tuple(batch)

            with conn.cursor(dictionary=True, buffered=True) as cur:
                base4_map = {}
                try:
                    cur.execute(
                        f"SELECT ZAKNUM, KONNUM, KONID, COLOR, KOLVO, PLMKV, KONISARKA, KONISNOSQ "
                        f"FROM `{SRC_DB}`.`BASE4` WHERE ZAKNUM IN ({ph})",
                        t_batch,
                    )
                    for r in cur.fetchall():
                        zk = clean_str(r.get('ZAKNUM'))
                        knum = _extract_kon_num(r)
                        if zk and knum is not None:
                            base4_map[(zk, knum)] = r
                except Exception:
                    pass

                base1_color = {}
                try:
                    cur.execute(
                        f"SELECT ZAKNUM, MAX(COLORNAME) AS COLORNAME "
                        f"FROM `{SRC_DB}`.`BASE1` WHERE ZAKNUM IN ({ph}) GROUP BY ZAKNUM",
                        t_batch,
                    )
                    for r in cur.fetchall():
                        zk = clean_str(r.get('ZAKNUM'))
                        if zk:
                            base1_color[zk] = clean_str(r.get('COLORNAME'))
                except Exception:
                    pass

                sel_bcizd = "BARCODEIZD" if b7_has_barcodeizd else "NULL AS BARCODEIZD"
                sel_cd = "CODE_DETAL" if b7_has_code_detal else "'' AS CODE_DETAL"
                sel_raz = "RAZDEL" if b7_has_razdel else "'' AS RAZDEL"
                cur.execute(
                    f"""
                    SELECT ZAKNUM, KONNUM, KONID, NUMIZDELIE, RAMAID, OBJID, ELEMID,
                           {sel_bcizd}, {sel_cd}, {sel_raz}, PROFILTYPE, MATART, MATNAME, MATCOLOR,
                           LENGTH, ANGLE_L, ANGLE_R, ORIENT, ORIENT2, DUGA, GEOMETRYB, GEOMETRY
                    FROM `{SRC_DB}`.`BASE7`
                    WHERE ZAKNUM IN ({ph})
                      AND (
                          PROFILTYPE IN (1, 2, 3, 4, 5)
                          OR (COALESCE(PROFILTYPE, 0) = 0 AND LOWER(COALESCE(MATNAME, '')) LIKE '%арм%')
                      )
                    """,
                    t_batch,
                )
                base7_by_kon = {}
                for r in cur.fetchall():
                    zk = clean_str(r.get('ZAKNUM'))
                    knum = _extract_kon_num(r)
                    if zk and knum is not None:
                        base7_by_kon.setdefault((zk, knum), []).append(r)

                sel_b3_col = f"`{b3_color_col}` AS MATCOLOR" if b3_color_col else "'' AS MATCOLOR"
                cur.execute(
                    f"""
                    SELECT ZAKNUM, KONNUM, KONID, RAZDEL, MATART, MATNAME, EDIZM,
                           KOLVOCLEAR, KOLVO, {sel_b3_col}
                    FROM `{SRC_DB}`.`BASE3`
                    WHERE ZAKNUM IN ({ph})
                    """,
                    t_batch,
                )
                base3_by_kon = {}
                for r in cur.fetchall():
                    zk = clean_str(r.get('ZAKNUM'))
                    knum = _extract_kon_num(r)
                    if zk and knum is not None:
                        base3_by_kon.setdefault((zk, knum), []).append(r)

                base6_by_kon = {}
                try:
                    cur.execute(
                        f"SELECT ZAKNUM, KONNUM, KONID, SPNAME, L, H, PLMKV, KOLVO "
                        f"FROM `{SRC_DB}`.`BASE6` WHERE ZAKNUM IN ({ph})",
                        t_batch,
                    )
                    for r in cur.fetchall():
                        zk = clean_str(r.get('ZAKNUM'))
                        knum = _extract_kon_num(r)
                        if zk and knum is not None:
                            base6_by_kon.setdefault((zk, knum), []).append(r)
                except Exception:
                    pass

                base8_by_kon = {}
                try:
                    cur.execute(
                        f"SELECT ZAKNUM, KONNUM, KONID, CODE_DETAL, NAME, TYPENAME "
                        f"FROM `{SRC_DB}`.`BASE8` WHERE ZAKNUM IN ({ph})",
                        t_batch,
                    )
                    for r in cur.fetchall():
                        zk = clean_str(r.get('ZAKNUM'))
                        knum = _extract_kon_num(r)
                        if zk and knum is not None:
                            base8_by_kon.setdefault((zk, knum), []).append(r)
                except Exception:
                    pass

                # BASE10: москитные сетки (NAME + KOLVO для разделения оконных и дверных)
                base10_by_kon = {}
                if has_base10:
                    try:
                        sel_b10_name = f"`{b10_name_col}` AS NAME" if b10_name_col else "'' AS NAME"
                        cur.execute(
                            f"SELECT ZAKNUM, KONNUM, KONID, {sel_b10_name}, KOLVO "
                            f"FROM `{SRC_DB}`.`BASE10` WHERE ZAKNUM IN ({ph})",
                            t_batch,
                        )
                        for r in cur.fetchall():
                            zk = clean_str(r.get('ZAKNUM'))
                            knum = _extract_kon_num(r)
                            if zk and knum is not None:
                                base10_by_kon.setdefault((zk, knum), []).append(r)
                    except Exception:
                        pass

                base14_area = {}
                base14_rows_by_kon = {}
                if has_base14:
                    try:
                        sel_b14_rid = f"`{b14_meta['ramaid']}` AS RAMAID" if b14_meta.get('ramaid') else "NULL AS RAMAID"
                        sel_b14_art = f"`{b14_meta['matart']}` AS MATART" if b14_meta.get('matart') else "'' AS MATART"
                        sel_b14_name = f"`{b14_meta['matname']}` AS MATNAME" if b14_meta.get('matname') else "'' AS MATNAME"
                        sel_b14_kol = f"`{b14_meta['kolvo']}` AS KOLVO" if b14_meta.get('kolvo') else "NULL AS KOLVO"
                        sel_b14_l = f"`{b14_meta['l']}` AS L" if b14_meta.get('l') else "NULL AS L"

                        cur.execute(
                            f"SELECT ZAKNUM, KONNUM, KONID, {sel_b14_rid}, {sel_b14_art}, "
                            f"{sel_b14_name}, {sel_b14_kol}, {sel_b14_l} "
                            f"FROM `{SRC_DB}`.`BASE14` WHERE ZAKNUM IN ({ph})",
                            t_batch,
                        )
                        for r in cur.fetchall():
                            zk = clean_str(r.get('ZAKNUM'))
                            knum = _extract_kon_num(r)
                            if not zk or knum is None:
                                continue
                            if clean_str(r.get('MATART')).upper() == 'ТР-ОКН':
                                rid = r.get('RAMAID')
                                area = _to_float(r.get('L'), 0.0)
                                if rid is not None and 0.01 < area < 50.0:
                                    base14_area[(zk, knum, int(rid))] = area
                            base14_rows_by_kon.setdefault((zk, knum), []).append(r)
                    except Exception:
                        pass

                all_keys = sorted(set(base7_by_kon.keys()) | set(base4_map.keys()))

                for key in all_keys:
                    zk, knum = key
                    row_res = _compute_single_construction_zp(
                        zk=zk,
                        knum=knum,
                        date_ship=ship_map.get(zk),
                        date_zay=zay_map.get(zk),
                        b4=base4_map.get(key) or {},
                        b1_color=base1_color.get(zk, ''),
                        b7_rows=base7_by_kon.get(key) or [],
                        b3_rows=base3_by_kon.get(key) or [],
                        b6_rows=base6_by_kon.get(key) or [],
                        b8_rows=base8_by_kon.get(key) or [],
                        b10_rows=base10_by_kon.get(key) or [],
                        b14_rows=base14_rows_by_kon.get(key) or [],
                        b14_area=base14_area,
                        glass_formulas_map=glass_formulas_map,
                        rules=rules,
                        missing_formulas_out=missing_formulas_set,
                    )
                    all_zp_rows.append(row_res)

        stats['constructions'] = len(all_zp_rows)
        stats['missing_formulas'] = sorted(missing_formulas_set)
        if all_zp_rows:
            _upsert_zp_rows(conn, all_zp_rows)
            stats['saved'] = len(all_zp_rows)

        return stats
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def _compute_single_construction_zp(zk, knum, date_ship, b4, b1_color,
                                    b7_rows, b3_rows, b6_rows, b8_rows, b10_rows, b14_rows,
                                    b14_area, glass_formulas_map, rules,
                                    missing_formulas_out=None, date_zay=None):
    konid = int(b4.get('KONID') or 0)
    numizd_set = set()
    rama_colors = []
    sash_colors = []
    for r in b7_rows:
        if not konid and r.get('KONID') not in (None, '', 0, '0'):
            konid = int(r['KONID'])
        if r.get('NUMIZDELIE') is not None:
            numizd_set.add(int(r['NUMIZDELIE']))
        pt = int(r.get('PROFILTYPE') or 0)
        mc = clean_str(r.get('MATCOLOR'))
        if pt == 1 and mc:
            rama_colors.append(mc)
        elif pt == 2 and mc:
            sash_colors.append(mc)
    if not konid:
        konid = knum

    kolvo_kon = len(numizd_set) or int(round(_to_float(b4.get('KOLVO'), 1.0))) or 1
    color_val = (
        clean_str(b4.get('COLOR'))
        or b1_color
        or (rama_colors[0] if rama_colors else (sash_colors[0] if sash_colors else ''))
    )

    b8_door_codes = set()
    for b8 in b8_rows:
        cd = clean_str(b8.get('CODE_DETAL'))
        if cd and 'двер' in _norm_spaces(b8.get('NAME')):
            b8_door_codes.add(cd)

    r_door_sash = rules.get('DOOR_SASH')
    r_arm_dver = rules.get('ARM_DVER_M')

    units = {}
    sash_contours = set()

    rama_m = stvorka_m = impost_m = shtulp_m = porog_m = 0.0
    shtapik_m = distanciya_m = arm_std_m_b7 = arm_dver_m_b7 = 0.0
    impost_sht = shtulp_sht = porog_sht = 0
    has_b7_arm = False

    def _unit_key_of(row):
        izd = int(row.get('NUMIZDELIE') or 1)
        bc = clean_str(row.get('BARCODEIZD'))
        rid = int(row.get('RAMAID') or 0)
        if bc:
            return (izd, bc, rid)
        if rid > 0:
            return (izd, f"R{rid}", rid)
        oid = int(row.get('OBJID') or 0)
        return (izd, f"S{oid}", 0)

    for r in b7_rows:
        ptype = int(r.get('PROFILTYPE') or 0)
        mname = clean_str(r.get('MATNAME'))
        m_low = mname.lower()
        length_m = _to_float(r.get('LENGTH'), 0.0) / 1000.0
        rid = int(r.get('RAMAID') or 0)
        ukey = _unit_key_of(r)

        if 'уплотн' in m_low:
            continue

        if ptype == 0:
            if 'арм' in m_low and 'саморез' not in m_low and 'винт' not in m_low:
                has_b7_arm = True
                if _rule_matches(r_arm_dver, mname, normalizer=_norm_dim_text):
                    arm_dver_m_b7 += length_m
                else:
                    arm_std_m_b7 += length_m
            continue

        if ptype == 4:
            distanciya_m += length_m
            continue

        if ptype == 5:
            shtapik_m += length_m
            continue

        if rid > 0 or ptype == 2:
            u = units.setdefault(ukey, {
                'rama_id': rid, 'frame_rows': [], 'sash_rows': [],
                'has_sash': False, 'is_door': False, 'is_arch': False, 'is_nosq': False,
            })
            if is_non_zero_flag(r.get('DUGA')):
                u['is_arch'] = True
            if _is_non_standard_angle(r.get('ANGLE_L')) or _is_non_standard_angle(r.get('ANGLE_R')):
                u['is_nosq'] = True

        if ptype == 1:
            if rid > 0:
                units[ukey]['frame_rows'].append(r)
            if 'порог' in m_low:
                porog_sht += 1
                porog_m += length_m
            else:
                rama_m += length_m

        elif ptype == 2:
            stvorka_m += length_m
            sash_contours.add((ukey, int(r.get('OBJID') or 0)))
            u = units[ukey]
            u['sash_rows'].append(r)
            u['has_sash'] = True
            cd_base = clean_str(r.get('CODE_DETAL')).split()[0] if clean_str(r.get('CODE_DETAL')) else ''
            if _rule_matches(r_door_sash, mname) or (cd_base and cd_base in b8_door_codes):
                u['is_door'] = True

        elif ptype == 3:
            raz_low = clean_str(r.get('RAZDEL')).lower()
            art_low = clean_str(r.get('MATART')).lower()
            if (
                raz_low == 'остекление'
                or any(tok in m_low for tok in ('шпрос', 'шпр ', 'шпр.', 'shpros', 'раскладк', 'фальш'))
                or ('шпр' in art_low)
                or ('shpr' in art_low)
            ):
                # Шпрос учитывается в СП (SHPR_SHT), а не в импостах ПВХ
                continue
            if 'штульп' in m_low or 'shtulp' in m_low:
                shtulp_sht += 1
                shtulp_m += length_m
            elif 'порог' not in m_low:
                impost_sht += 1
                impost_m += length_m

    okna_sht = dveri_sht = gluhar_sht = rama_sht = arki_sht = nepryamye_sht = 0
    okna_mkv = dveri_mkv = gluhar_mkv = 0.0

    for u in units.values():
        has_frame = bool(u['frame_rows'])
        has_sash_only = (not has_frame) and bool(u['sash_rows'])
        if not has_frame and not has_sash_only:
            continue

        rid = u['rama_id']
        if has_frame:
            rama_sht += 1
            area_m2 = b14_area.get((zk, knum, rid))
            if not area_m2 or area_m2 <= 0.01:
                area_m2 = _calc_frame_geom_area_m2(u['frame_rows'])
        else:
            area_m2 = b14_area.get((zk, knum, rid)) if rid > 0 else None
            if not area_m2 or area_m2 <= 0.01:
                area_m2 = _calc_frame_geom_area_m2(u['sash_rows'])

        if u['has_sash']:
            if u['is_door']:
                dveri_sht += 1
                dveri_mkv += area_m2
            else:
                okna_sht += 1
                okna_mkv += area_m2
        else:
            gluhar_sht += 1
            gluhar_mkv += area_m2

        if u['is_arch']:
            arki_sht += 1
        elif u['is_nosq']:
            nepryamye_sht += 1

    if arki_sht == 0 and is_non_zero_flag(b4.get('KONISARKA')):
        arki_sht = kolvo_kon
    if nepryamye_sht == 0 and arki_sht == 0 and is_non_zero_flag(b4.get('KONISNOSQ')):
        nepryamye_sht = kolvo_kon

    stvorka_sht = len(sash_contours)

    # --- АНАЛИЗ BASE10: МОСКИТНЫЕ СЕТКИ ОКОННЫЕ И ДВЕРНЫЕ ---
    r_ms_dver = rules.get('MS_DVER_SHT')
    ms_okn_qty = 0.0
    ms_dver_qty = 0.0
    for b10 in (b10_rows or []):
        q_ms = _to_float(b10.get('KOLVO'), 0.0)
        if q_ms == 0.0:
            continue
        b10_name = clean_str(b10.get('NAME'))
        is_door_ms = (
            _rule_matches(r_ms_dver, b10_name)
            if r_ms_dver is not None
            else ('дверн' in _norm_spaces(b10_name))
        )
        if is_door_ms:
            ms_dver_qty += q_ms
        else:
            ms_okn_qty += q_ms

    # --- АНАЛИЗ BASE3 ---
    arm_std_m_b3 = arm_dver_m_b3 = rezina_m = brus_m = shtapik_m_b3 = distanciya_m_b3 = 0.0
    doborki_m = otliv_m = otliv_spec_m = podokonnik_m = 0.0
    drenazh_raw = petli_dver_sht = kopyta_raw = zamki_dver_sht = tual_garn_sht = 0.0
    shping_dver_sht = nazhim_sht = ofis_ruchka_sht = ruchka_okn_sht = razdvizh_sht = 0.0
    nestandart_pvh = peredelka_pvh = nestandart_sp = peredelka_sp = 0.0

    r_doborki = rules.get('DOBORKI_M')
    r_otliv_base = rules.get('OTLIV_BASE')
    r_otliv_spec = rules.get('OTLIV_SPEC_M')
    r_podok = rules.get('PODOKONNIK_M')
    r_rezina = rules.get('REZINA_M')
    r_brus = rules.get('BRUS_M')
    r_drenazh = rules.get('DRENAZH_SHT')
    r_petli = rules.get('PETLI_DVER_SHT')
    r_kopyta = rules.get('KOPYTA_DVER_SHT')
    r_zamki = rules.get('ZAMKI_DVER_SHT')
    r_tual = rules.get('TUAL_GARN_SHT')
    r_shping = rules.get('SHPING_DVER_SHT')
    r_nazhim = rules.get('NAZHIM_SHT')
    r_ofis = rules.get('OFIS_RUCHKA_SHT')
    r_ruchka_okn = rules.get('RUCHKA_OKN_SHT')
    r_razdvizh = rules.get('RAZDVIZH_SHT')
    r_nest_pvh = rules.get('NESTANDART_PVH')
    r_per_pvh = rules.get('PEREDELKA_PVH')
    r_nest_sp = rules.get('NESTANDART_SP')
    r_per_sp = rules.get('PEREDELKA_SP')

    for r in b3_rows:
        matname = clean_str(r.get('MATNAME'))
        matart = clean_str(r.get('MATART'))
        matcolor = clean_str(r.get('MATCOLOR'))
        razdel = _norm_spaces(r.get('RAZDEL'))
        edizm = clean_str(r.get('EDIZM'))
        m_low = _norm_spaces(matname)
        name_and_art = f"{matart} {matname}"

        qty = _to_float(r.get('KOLVOCLEAR'), None)
        if qty is None:
            qty = _to_float(r.get('KOLVO'), 0.0)

        # Переделки и нестандарт (AT..AW): строго из KOLVO, е.и. штуки
        if _rule_matches(r_nest_pvh, matname):
            nestandart_pvh += _extract_base3_work_qty(r)
            continue
        if _rule_matches(r_per_pvh, matname):
            peredelka_pvh += _extract_base3_work_qty(r)
            continue
        if _rule_matches(r_nest_sp, matname):
            nestandart_sp += _extract_base3_work_qty(r)
            continue
        if _rule_matches(r_per_sp, matname):
            peredelka_sp += _extract_base3_work_qty(r)
            continue

        if qty == 0.0:
            continue

        is_mp = _is_mp_edizm(edizm)
        is_sht = _is_sht_edizm(edizm)

        if is_mp:
            if 'арм' in m_low and 'саморез' not in m_low and 'винт' not in m_low:
                if _rule_matches(r_arm_dver, matname, normalizer=_norm_dim_text):
                    arm_dver_m_b3 += qty
                else:
                    arm_std_m_b3 += qty
            if 'штапик' in m_low:
                shtapik_m_b3 += qty
            if 'дистанц' in m_low:
                distanciya_m_b3 += qty

            if razdel == 'уплотнители' or _rule_matches(r_rezina, name_and_art):
                if not _match_any_token(name_and_art, (r_rezina or {}).get('exclude_text', 'шнур|м/с|моск|под брус|561013-005уп')):
                    rezina_m += qty

            if _rule_matches(r_brus, name_and_art):
                brus_m += qty

            if _rule_matches(r_doborki, matname):
                doborki_m += qty

            if _rule_matches(r_otliv_base, matname):
                if _rule_matches(r_otliv_spec, matcolor):
                    otliv_spec_m += qty
                else:
                    otliv_m += qty

            if 'подоконник' in m_low and not _match_any_token(matname, (r_podok or {}).get('exclude_text', 'заглуш|накладк')):
                if _rule_matches(r_podok, matcolor, normalizer=_norm_exact_color, exact=True):
                    podokonnik_m += qty

        if is_sht:
            if _rule_matches(r_drenazh, name_and_art):
                drenazh_raw += qty
            if _rule_matches(r_petli, matname):
                petli_dver_sht += qty
            if _rule_matches(r_kopyta, name_and_art):
                kopyta_raw += qty
            if razdel == 'фурнитура' and _rule_matches(r_zamki, matname):
                zamki_dver_sht += qty
            if _rule_matches(r_tual, name_and_art):
                tual_garn_sht += qty
            if _rule_matches(r_shping, matart, exact=True):
                shping_dver_sht += qty
            if _rule_matches(r_nazhim, matname):
                nazhim_sht += qty
            if _rule_matches(r_ofis, matname):
                ofis_ruchka_sht += qty
            if _rule_matches(r_ruchka_okn, matname):
                ruchka_okn_sht += qty
            if _rule_matches(r_razdvizh, matname):
                razdvizh_sht += qty

    arm_std_m = arm_std_m_b7 if has_b7_arm else arm_std_m_b3
    arm_dver_m = arm_dver_m_b7 if has_b7_arm else arm_dver_m_b3
    if shtapik_m == 0.0 and shtapik_m_b3 > 0.0:
        shtapik_m = shtapik_m_b3
    if distanciya_m == 0.0 and distanciya_m_b3 > 0.0:
        distanciya_m = distanciya_m_b3

    shtulp_mech_per_copy = sum(
        1 for b8 in b8_rows
        if 'штульпов' in _norm_spaces(b8.get('NAME')) and 'механизм' in _norm_spaces(b8.get('NAME'))
    )
    shtulp_mech_sht = shtulp_mech_per_copy * kolvo_kon

    r_shpr = rules.get('SHPR_SHT')
    shpr_sht_per_copy = 0.0
    for b14 in (b14_rows or []):
        mname_14 = clean_str(b14.get('MATNAME'))
        if not mname_14:
            continue
        if _rule_matches(r_shpr, mname_14, normalizer=_norm_dot_spaces):
            q_val = _to_float(b14.get('KOLVO'), None)
            if q_val is None or q_val == 0.0:
                q_val = _to_float(b14.get('L'), None)
            if q_val is None or q_val == 0.0:
                q_val = 1.0
            shpr_sht_per_copy += q_val
    shpr_sht = shpr_sht_per_copy * kolvo_kon

    r_skip_custom = rules.get('SP_SKIP_CUSTOM')
    r_sn_std = rules.get('SN_STANDARD_GLASS')
    std_glass_set = {
        _norm_glass_token(tok)
        for tok in _split_tokens((r_sn_std or {}).get('pattern_text', '4|4i'))
        if _norm_glass_token(tok)
    } or {'4', '4i'}
    sn_active = (not r_sn_std) or bool(int(r_sn_std.get('is_active', 1)))

    sp_1kam = sp_2kam = sendvich = st_mkv = sf_mkv = sn_mkv = 0.0
    sp_1kam_sht = sp_2kam_sht = sendvich_sht = st_sht = sf_sht = 0

    for b6 in b6_rows:
        spname = clean_str(b6.get('SPNAME'))
        if not spname:
            continue

        if r_skip_custom is not None:
            if _rule_matches(r_skip_custom, spname, normalizer=_norm_spname_key):
                continue
        elif '-z-' in _norm_spname_key(spname):
            continue

        base_kind, is_sf = _classify_base6_infill(spname)
        area = _to_float(b6.get('PLMKV'), 0.0)
        cnt = int(round(_to_float(b6.get('KOLVO'), 0.0)))

        if is_sf:
            sf_mkv += area
            sf_sht += cnt

        if base_kind == 'st':
            st_mkv += area
            st_sht += cnt
        elif base_kind == 'sandwich':
            sendvich += area
            sendvich_sht += cnt
        elif base_kind == '2k':
            sp_2kam += area
            sp_2kam_sht += cnt
        elif base_kind == '1k':
            sp_1kam += area
            sp_1kam_sht += cnt

        if sn_active and base_kind in ('1k', '2k', 'st') and area > 0.0:
            nonstd_cnt, found = _count_nonstd_glasses(spname, glass_formulas_map, std_glass_set)
            if found:
                if nonstd_cnt > 0:
                    sn_mkv += area * nonstd_cnt
            elif (not is_sf) and missing_formulas_out is not None:
                missing_formulas_out.add(spname)

    return {
        'ZAKNUM': zk,
        'KONNUM': int(knum),
        'KONID': int(konid),
        'KOLVO_KON': int(kolvo_kon),
        'DATE_ZAY': date_zay,
        'DATE_SHIP': date_ship,
        'COLOR': color_val[:100],
        'OKNA_SHT': int(okna_sht),
        'OKNA_MKV': round(okna_mkv, 3),
        'DVERI_SHT': int(dveri_sht),
        'DVERI_MKV': round(dveri_mkv, 3),
        'GLUHAR_SHT': int(gluhar_sht),
        'GLUHAR_MKV': round(gluhar_mkv, 3),
        'RAMA_SHT': int(rama_sht),
        'RAMA_M': round(rama_m, 3),
        'STVORKA_SHT': int(stvorka_sht),
        'STVORKA_M': round(stvorka_m, 3),
        'IMPOST_SHT': int(impost_sht),
        'IMPOST_M': round(impost_m, 3),
        'SHTULP_SHT': int(shtulp_sht),
        'SHTULP_M': round(shtulp_m, 3),
        'POROG_SHT': int(porog_sht),
        'POROG_M': round(porog_m, 3),
        'ARM_STD_M': round(arm_std_m, 3),
        'ARM_DVER_M': round(arm_dver_m, 3),
        'REZINA_M': round(rezina_m, 3),
        'BRUS_M': round(brus_m, 3),
        'SHTAPIK_M': round(shtapik_m, 3),
        'DOBORKI_M': round(doborki_m, 3),
        'OTLIV_M': round(otliv_m, 3),
        'OTLIV_SPEC_M': round(otliv_spec_m, 3),
        'PODOKONNIK_M': round(podokonnik_m, 3),
        'MS_SHT': int(round(ms_okn_qty)),
        'MS_DVER_SHT': int(round(ms_dver_qty)),
        'DRENAZH_SHT': int(round(drenazh_raw * 2.0)),
        'PETLI_DVER_SHT': int(round(petli_dver_sht)),
        'KOPYTA_DVER_SHT': int(round(kopyta_raw / 2.0)),
        'ZAMKI_DVER_SHT': int(round(zamki_dver_sht)),
        'TUAL_GARN_SHT': int(round(tual_garn_sht)),
        'SHPING_DVER_SHT': int(round(shping_dver_sht)),
        'SHTULP_MECH_SHT': int(round(shtulp_mech_sht)),
        'NAZHIM_SHT': int(round(nazhim_sht)),
        'OFIS_RUCHKA_SHT': int(round(ofis_ruchka_sht)),
        'RUCHKA_OKN_SHT': int(round(ruchka_okn_sht)),
        'RAZDVIZH_SHT': int(round(razdvizh_sht)),
        'SP_1KAM': round(sp_1kam, 3),
        'SP_1KAM_SHT': int(sp_1kam_sht),
        'SP_2KAM': round(sp_2kam, 3),
        'SP_2KAM_SHT': int(sp_2kam_sht),
        'SENDVICH': round(sendvich, 3),
        'SENDVICH_SHT': int(sendvich_sht),
        'ST_MKV': round(st_mkv, 3),
        'ST_SHT': int(st_sht),
        'SF_MKV': round(sf_mkv, 3),
        'SF_SHT': int(sf_sht),
        'SHPR_SHT': int(round(shpr_sht)),
        'SN_MKV': round(sn_mkv, 3),
        'DISTANCIYA_M': round(distanciya_m, 3),
        'NESTANDART_PVH': int(round(nestandart_pvh)),
        'PEREDELKA_PVH': int(round(peredelka_pvh)),
        'NESTANDART_SP': int(round(nestandart_sp)),
        'PEREDELKA_SP': int(round(peredelka_sp)),
        'ARKI_SHT': int(arki_sht),
        'NEPRYAMYE_SHT': int(nepryamye_sht),
    }


def _upsert_zp_rows(conn, rows):
    if not rows:
        return
    cols = [
        'ZAKNUM', 'KONNUM', 'KONID', 'KOLVO_KON', 'DATE_ZAY', 'DATE_SHIP', 'COLOR',
        'OKNA_SHT', 'OKNA_MKV', 'DVERI_SHT', 'DVERI_MKV', 'GLUHAR_SHT', 'GLUHAR_MKV',
        'RAMA_SHT', 'RAMA_M', 'STVORKA_SHT', 'STVORKA_M', 'IMPOST_SHT', 'IMPOST_M',
        'SHTULP_SHT', 'SHTULP_M', 'POROG_SHT', 'POROG_M', 'ARM_STD_M', 'ARM_DVER_M',
        'REZINA_M', 'BRUS_M', 'SHTAPIK_M', 'DOBORKI_M', 'OTLIV_M', 'OTLIV_SPEC_M',
        'PODOKONNIK_M', 'MS_SHT', 'MS_DVER_SHT', 'DRENAZH_SHT', 'PETLI_DVER_SHT', 'KOPYTA_DVER_SHT',
        'ZAMKI_DVER_SHT', 'TUAL_GARN_SHT', 'SHPING_DVER_SHT', 'SHTULP_MECH_SHT',
        'NAZHIM_SHT', 'OFIS_RUCHKA_SHT', 'RUCHKA_OKN_SHT', 'RAZDVIZH_SHT',
        'SP_1KAM', 'SP_1KAM_SHT', 'SP_2KAM', 'SP_2KAM_SHT', 'SENDVICH', 'SENDVICH_SHT',
        'ST_MKV', 'ST_SHT', 'SF_MKV', 'SF_SHT', 'SHPR_SHT', 'SN_MKV',
        'DISTANCIYA_M', 'NESTANDART_PVH', 'PEREDELKA_PVH', 'NESTANDART_SP', 'PEREDELKA_SP',
        'ARKI_SHT', 'NEPRYAMYE_SHT',
    ]
    protected = {'NESTANDART_PVH', 'PEREDELKA_PVH', 'NESTANDART_SP', 'PEREDELKA_SP'}

    col_sql = ", ".join(f"`{c}`" for c in cols)
    ph_sql = ", ".join(["%s"] * len(cols))
    upd_parts = []
    for c in cols:
        if c in ('ZAKNUM', 'KONNUM'):
            continue
        if c in protected:
            upd_parts.append(f"`{c}` = IF(`MANUAL_LOCK` = 1, `{c}`, VALUES(`{c}`))")
        else:
            upd_parts.append(f"`{c}` = VALUES(`{c}`)")

    sql = f"INSERT INTO `{SRC_DB}`.`ZP` ({col_sql}) VALUES ({ph_sql}) ON DUPLICATE KEY UPDATE " + ", ".join(upd_parts)
    params = [tuple(r[c] for c in cols) for r in rows]

    with conn.cursor() as cur:
        cur.executemany(sql, params)
    conn.commit()


def fetch_zp_rows(date_from=None, date_to=None, zaknum_filter=None,
                  zp_num_filter=None, only_unnumbered=False, limit=5000):
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        where = ["1=1"]
        params = []
        if date_from:
            where.append("(`DATE_SHIP` IS NULL OR `DATE_SHIP` >= %s)")
            params.append(date_from)
        if date_to:
            where.append("(`DATE_SHIP` IS NULL OR `DATE_SHIP` <= %s)")
            params.append(date_to)
        if zaknum_filter:
            zf = clean_str(zaknum_filter)
            if zf:
                where.append("LOWER(`ZAKNUM`) LIKE %s")
                params.append(f"%{zf.lower()}%")
        if only_unnumbered:
            where.append("TRIM(COALESCE(`ZP_NUM`, '')) = ''")
        elif zp_num_filter:
            znf = clean_str(zp_num_filter)
            if znf:
                where.append("LOWER(TRIM(`ZP_NUM`)) LIKE %s")
                params.append(f"%{znf.lower()}%")

        sql = (
            f"SELECT * FROM `{SRC_DB}`.`ZP` "
            f"WHERE {' AND '.join(where)} "
            f"ORDER BY `DATE_SHIP` DESC, `ZAKNUM` DESC, `KONNUM` ASC "
            f"LIMIT %s"
        )
        params.append(int(limit))

        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(sql, tuple(params))
            return cur.fetchall()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_orders_like_zakazy(min_ship_date=None, include_empty_ship_date=True, min_zay_date=None):
    """
    Возвращает словарь {ZAKNUM: {"date_ship": date|None, "date_zay": date|None}} по тем же правилам, что и экран «Заказы»
    (объединение LIST1 и LIST11, исключение Проф IN ('ав', 'алюминий'), учёт порогов дат).
    Используется как резервный источник при автономном запуске ЗП или до загрузки «Заказы».
    """
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`LIST11`")
            rows11 = cur.fetchall()
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`LIST1`")
            rows1 = cur.fetchall()

        list1_by_zak = {}
        c1_date = c1_ship = None
        if rows1:
            c1_keys = list(rows1[0].keys())
            c1_zak = _find_col(c1_keys, ['Заказчи', 'Заказчик'], ['заказч', 'zakaz']) or c1_keys[0]
            c1_date = _find_col(c1_keys, ['Дата заявки', 'дата заявки', 'Дата'], ['дата заяв'])
            c1_ship = _find_col(c1_keys, ['Дата отгрузки', 'дата отгрузки'], ['отгруз'])
            for r1 in rows1:
                zk = clean_str(r1.get(c1_zak))
                if zk:
                    list1_by_zak[zk] = r1

        list11_by_zak = {}
        c11_ship = c11_date = None
        if rows11:
            c11_keys = list(rows11[0].keys())
            c11_zak = _find_col(c11_keys, ['Заказчи', 'Заказчик', 'Заказ', 'ZAKNUM'], ['заказ', 'zak']) or c11_keys[0]
            c11_ship = _find_col(c11_keys, ['Дата отгрузки', 'дата отгрузки', 'Отгрузка'], ['отгруз', 'ship'])
            c11_date = _find_col(c11_keys, ['дата заявки', 'Дата заявки', 'Дата'], ['дата заяв', 'дата'])
            for r11 in rows11:
                zk = clean_str(r11.get(c11_zak))
                if zk and zk not in list11_by_zak:
                    list11_by_zak[zk] = r11

        eff_min_ship = MIN_SHIP_DATE if min_ship_date is None else min_ship_date
        all_zaks = list(dict.fromkeys(list(list1_by_zak.keys()) + list(list11_by_zak.keys())))
        result = {}
        for zk in all_zaks:
            r1 = list1_by_zak.get(zk, {})
            r11 = list11_by_zak.get(zk, {})

            d_ship = (parse_db_date(r11.get(c11_ship)) if (r11 and c11_ship) else None) or (
                parse_db_date(r1.get(c1_ship)) if (r1 and c1_ship) else None
            )
            d_zay = (parse_db_date(r1.get(c1_date)) if (r1 and c1_date) else None) or (
                parse_db_date(r11.get(c11_date)) if (r11 and c11_date) else None
            )

            if eff_min_ship is not None:
                if d_ship is not None:
                    if d_ship < eff_min_ship:
                        continue
                else:
                    if not include_empty_ship_date:
                        continue
                    if d_zay is not None and d_zay < eff_min_ship:
                        continue

            if min_zay_date is not None:
                if d_zay is None or d_zay < min_zay_date:
                    continue

            proizvod = clean_str(r11.get('Проф')) or clean_str(r1.get('Проф'))
            if proizvod.lower() in ('ав', 'алюминий'):
                continue

            result[zk] = {'date_ship': d_ship, 'date_zay': d_zay}
        return result
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_zp_rows_for_zaknums(zaknums):
    """Загружает все строки из CCALC.ZP для указанного списка заказов (батчами)."""
    clean_zaks = list(dict.fromkeys(clean_str(z) for z in (zaknums or []) if clean_str(z)))
    if not clean_zaks:
        return []
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        rows = []
        batch_size = 250
        with conn.cursor(dictionary=True, buffered=True) as cur:
            for i in range(0, len(clean_zaks), batch_size):
                batch = clean_zaks[i:i + batch_size]
                ph = ", ".join(["%s"] * len(batch))
                cur.execute(
                    f"""
                    SELECT * FROM `{SRC_DB}`.`ZP`
                    WHERE `ZAKNUM` IN ({ph})
                    ORDER BY `DATE_SHIP` DESC, `ZAKNUM` DESC, `KONNUM` ASC
                    """,
                    tuple(batch),
                )
                rows.extend(cur.fetchall())
        rows.sort(
            key=lambda r: (
                parse_db_date(r.get('DATE_SHIP')) or date.min,
                clean_str(r.get('ZAKNUM')).lower(),
                -int(r.get('KONNUM') or 0),
            ),
            reverse=True,
        )
        return rows
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def sync_order_dates(orders_dates_map):
    """
    Синхронизирует `DATE_SHIP` и `DATE_ZAY` в CCALC.ZP по данным из экрана «Заказы»:
      - для строк БЕЗ присвоенного `ZP_NUM`: обновляет `DATE_SHIP` и `DATE_ZAY` при изменении;
      - для строк С присвоенным `ZP_NUM`: не перезаписывает существующие даты,
        но однократно заполняет `DATE_ZAY`, если оно ещё NULL (после миграции колонки).
    orders_dates_map: {zaknum: {'date_ship': date|None, 'date_zay': date|None}}
    """
    if not orders_dates_map:
        return 0
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_tables(conn)
        zaks = list(orders_dates_map.keys())
        upd_unnumbered = []
        backfill_zay_numbered = []
        batch_size = 250
        with conn.cursor(buffered=True) as cur:
            for i in range(0, len(zaks), batch_size):
                batch = zaks[i:i + batch_size]
                ph = ", ".join(["%s"] * len(batch))
                cur.execute(
                    f"""
                    SELECT DISTINCT
                        `ZAKNUM`,
                        CASE WHEN TRIM(COALESCE(`ZP_NUM`, '')) = '' THEN 0 ELSE 1 END AS has_zp,
                        `DATE_SHIP`,
                        `DATE_ZAY`
                    FROM `{SRC_DB}`.`ZP`
                    WHERE `ZAKNUM` IN ({ph})
                    """,
                    tuple(batch),
                )
                for zk_raw, has_zp, cur_ship_raw, cur_zay_raw in cur.fetchall():
                    zk = clean_str(zk_raw)
                    info = orders_dates_map.get(zk)
                    if not info:
                        continue
                    new_ship = parse_db_date(info.get('date_ship'))
                    new_zay = parse_db_date(info.get('date_zay'))
                    cur_ship = parse_db_date(cur_ship_raw)
                    cur_zay = parse_db_date(cur_zay_raw)

                    if not has_zp:
                        if cur_ship != new_ship or cur_zay != new_zay:
                            upd_unnumbered.append((new_ship, new_zay, zk))
                    else:
                        if cur_zay is None and new_zay is not None:
                            backfill_zay_numbered.append((new_zay, zk))

            if upd_unnumbered:
                cur.executemany(
                    f"""
                    UPDATE `{SRC_DB}`.`ZP`
                    SET `DATE_SHIP` = %s, `DATE_ZAY` = %s
                    WHERE `ZAKNUM` = %s AND TRIM(COALESCE(`ZP_NUM`, '')) = ''
                    """,
                    upd_unnumbered,
                )
            if backfill_zay_numbered:
                cur.executemany(
                    f"""
                    UPDATE `{SRC_DB}`.`ZP`
                    SET `DATE_ZAY` = %s
                    WHERE `ZAKNUM` = %s AND `DATE_ZAY` IS NULL
                    """,
                    backfill_zay_numbered,
                )
            if upd_unnumbered or backfill_zay_numbered:
                conn.commit()
        return len(upd_unnumbered) + len(backfill_zay_numbered)
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def sync_unnumbered_ship_dates(date_ship_map):
    """Обратная совместимость: обновляет DATE_SHIP для строк без ZP_NUM."""
    if not date_ship_map:
        return 0
    return sync_order_dates({zk: {'date_ship': dt, 'date_zay': None} for zk, dt in date_ship_map.items()})


def update_zp_manual_field(row_id, col_name, new_value):
    allowed = {'NESTANDART_PVH', 'PEREDELKA_PVH', 'NESTANDART_SP', 'PEREDELKA_SP'}
    if col_name not in allowed:
        raise ValueError(f"Поле {col_name} не предназначено для ручной правки.")
    val = int(round(_to_float(new_value, 0.0)))
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor() as cur:
            cur.execute(
                f"UPDATE `{SRC_DB}`.`ZP` SET `{col_name}` = %s, `MANUAL_LOCK` = 1 WHERE `id` = %s",
                (val, int(row_id)),
            )
            conn.commit()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= ЭКСПОРТ В EXCEL (.XLSX) С РАЗБИВКОЙ «# белый» / «Цветной» =================
def _unit_label_from_fmt(col_key, title, fmt):
    if 'м²' in title:
        return 'м²'
    if '₽' in title:
        return 'руб.'
    if 'шт' in title or fmt == 'int':
        return 'шт.'
    if fmt == 'f3':
        return 'м.п.'
    return ''


def export_zp_to_excel(rows, filepath, zp_num=None):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active

    zp_tag = clean_str(zp_num)
    sheet1_name = f"Список ЗП № {zp_tag}"[:31] if zp_tag else "Список ЗП"
    sheet1_name = re.sub(r'[\[\]:*?/\\]', '_', sheet1_name)
    ws.title = sheet1_name

    export_cols = []
    for col_def in ZP_DISPLAY_COLUMNS:
        export_cols.append(col_def)
        if col_def[0] == "COLOR":
            export_cols.append(("COLOR_GROUP", "Группа цвета", 92, "cgrp"))

    col_idx_by_key = {c[0]: idx for idx, c in enumerate(export_cols, start=1)}
    color_grp_col_idx = col_idx_by_key["COLOR_GROUP"]
    color_grp_let = get_column_letter(color_grp_col_idx)
    first_sum_idx = col_idx_by_key[FIRST_SUM_COL]

    title_fill = PatternFill("solid", fgColor="0F172A")
    title_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1E293B")
    header_split_fill = PatternFill("solid", fgColor="1E3A8A")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    body_font = Font(name="Calibri", size=10, color="0F172A")

    total_fill = PatternFill("solid", fgColor="CBD5E1")
    total_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    white_font = Font(name="Calibri", size=10, bold=True, color="1E293B")
    colored_fill = PatternFill("solid", fgColor="FEF3C7")
    colored_font = Font(name="Calibri", size=10, bold=True, color="92400E")

    thin = Side(style="thin", color="CBD5E1")
    med_top = Side(style="medium", color="475569")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(left=thin, right=thin, top=med_top, bottom=thin)

    uniq_orders = len({clean_str(r.get("ZAKNUM")) for r in rows if clean_str(r.get("ZAKNUM"))})
    hdr_caption = (
        f"Расчёт ЗП № {zp_tag}  |  " if zp_tag else "Выгрузка расчёта ЗП  |  "
    ) + f"Заказов: {uniq_orders}  |  Конструкций: {len(rows)}  |  Дата: {date.today().strftime('%d.%m.%Y')}"

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
    t_cell = ws.cell(row=1, column=1, value=hdr_caption)
    t_cell.fill = title_fill
    t_cell.font = title_font
    t_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    header_row = 2
    for c_idx, (col_key, title, width_px, _fmt) in enumerate(export_cols, start=1):
        cell = ws.cell(row=header_row, column=c_idx, value=title)
        cell.fill = header_split_fill if col_key in COLOR_SPLIT_COL_SET else header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(c_idx)].width = max(10, round(width_px / 7.2, 1))
    ws.row_dimensions[header_row].height = 28

    data_start = header_row + 1
    for offset, row in enumerate(rows):
        r_num = data_start + offset
        is_odd = (offset % 2 == 1)
        grp_val = WHITE_LABEL if is_exact_white_color(row.get("COLOR")) else COLORED_LABEL

        for c_idx, (col_key, _title, _w, fmt) in enumerate(export_cols, start=1):
            if col_key == "COLOR_GROUP":
                val = grp_val
            else:
                raw = row.get(col_key)
                if fmt == "date":
                    val = format_date_obj(parse_db_date(raw)) if raw else ""
                elif fmt == "int":
                    val = int(round(_to_float(raw, 0.0)))
                elif fmt in ("f2", "f3"):
                    val = round(_to_float(raw, 0.0), 2 if fmt == "f2" else 3)
                else:
                    val = clean_str(raw)

            cell = ws.cell(row=r_num, column=c_idx, value=val)
            cell.font = body_font
            cell.border = border
            if is_odd:
                cell.fill = zebra_fill
            if fmt == "int":
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            elif fmt == "f3":
                cell.number_format = "#,##0.000"
                cell.alignment = Alignment(horizontal="right")
            elif fmt == "f2":
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            elif fmt in ("date", "zpnum", "cgrp"):
                cell.alignment = Alignment(horizontal="center")

    data_end = data_start + len(rows) - 1
    row_total = data_end + 1 if rows else data_start
    row_white = row_total + 1
    row_color = row_total + 2

    # 1) ИТОГО (всего) — суммы по ВСЕМ столбцам начиная с «Окна шт»
    ws.cell(row=row_total, column=2, value=f"ИТОГО ({len(rows)} констр.)")
    for c_idx, (col_key, _title, _w, fmt) in enumerate(export_cols, start=1):
        cell = ws.cell(row=row_total, column=c_idx)
        cell.fill = total_fill
        cell.font = total_font
        cell.border = border_total
        if c_idx >= first_sum_idx and fmt in ("int", "f2", "f3"):
            col_let = get_column_letter(c_idx)
            cell.value = f"=SUM({col_let}{data_start}:{col_let}{data_end})" if rows else 0
            cell.number_format = "#,##0" if fmt == "int" else ("#,##0.00" if fmt == "f2" else "#,##0.000")
            cell.alignment = Alignment(horizontal="right")

    # 2) в т.ч. "# белый" — блок с «Окна шт» до «Штл. м»
    ws.cell(row=row_white, column=2, value=f"в т.ч. {WHITE_LABEL}")
    ws.cell(row=row_white, column=color_grp_col_idx, value=f'=COUNTIF(${color_grp_let}${data_start}:${color_grp_let}${data_end},"{WHITE_LABEL}")' if rows else 0)
    for c_idx, (col_key, _title, _w, fmt) in enumerate(export_cols, start=1):
        cell = ws.cell(row=row_white, column=c_idx)
        cell.fill = white_fill
        cell.font = white_font
        cell.border = border
        if c_idx == color_grp_col_idx:
            cell.number_format = '#,##0" констр."'
            cell.alignment = Alignment(horizontal="center")
        elif col_key in COLOR_SPLIT_COL_SET and fmt in ("int", "f2", "f3"):
            col_let = get_column_letter(c_idx)
            cell.value = (
                f'=SUMIF(${color_grp_let}${data_start}:${color_grp_let}${data_end},"{WHITE_LABEL}",'
                f'{col_let}{data_start}:{col_let}{data_end})'
            ) if rows else 0
            cell.number_format = "#,##0" if fmt == "int" else ("#,##0.00" if fmt == "f2" else "#,##0.000")
            cell.alignment = Alignment(horizontal="right")

    # 3) в т.ч. "Цветной" (все кроме "# белый") — блок с «Окна шт» до «Штл. м»
    ws.cell(row=row_color, column=2, value=f"в т.ч. {COLORED_LABEL}")
    ws.cell(row=row_color, column=color_grp_col_idx, value=f'=COUNTIF(${color_grp_let}${data_start}:${color_grp_let}${data_end},"{COLORED_LABEL}")' if rows else 0)
    for c_idx, (col_key, _title, _w, fmt) in enumerate(export_cols, start=1):
        cell = ws.cell(row=row_color, column=c_idx)
        cell.fill = colored_fill
        cell.font = colored_font
        cell.border = border
        if c_idx == color_grp_col_idx:
            cell.number_format = '#,##0" констр."'
            cell.alignment = Alignment(horizontal="center")
        elif col_key in COLOR_SPLIT_COL_SET and fmt in ("int", "f2", "f3"):
            col_let = get_column_letter(c_idx)
            cell.value = (
                f'=SUMIF(${color_grp_let}${data_start}:${color_grp_let}${data_end},"{COLORED_LABEL}",'
                f'{col_let}{data_start}:{col_let}{data_end})'
            ) if rows else 0
            cell.number_format = "#,##0" if fmt == "int" else ("#,##0.00" if fmt == "f2" else "#,##0.000")
            cell.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "D3"
    if rows:
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(export_cols))}{data_end}"

    # ================= ЛИСТ 2: «Сводка ЗП» =================
    ws_sum = wb.create_sheet(title="Сводка ЗП")
    s1_ref = f"'{sheet1_name}'"

    ws_sum.merge_cells("A1:E1")
    st_cell = ws_sum.cell(row=1, column=1, value=hdr_caption)
    st_cell.fill = title_fill
    st_cell.font = title_font
    st_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws_sum.row_dimensions[1].height = 24

    ws_sum.merge_cells("A3:E3")
    sec1 = ws_sum.cell(row=3, column=1, value=f"1. Блок «Окна шт — Штл. м» с разбивкой на «{WHITE_LABEL}» и «{COLORED_LABEL}»")
    sec1.fill = header_split_fill
    sec1.font = header_font
    sec1.alignment = Alignment(horizontal="left", vertical="center")
    ws_sum.row_dimensions[3].height = 22

    for ci, htxt in enumerate(("Показатель", "Ед. изм.", WHITE_LABEL, COLORED_LABEL, "ИТОГО"), start=1):
        c = ws_sum.cell(row=4, column=ci, value=htxt)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws_sum.row_dimensions[4].height = 22

    r_ptr = 5
    for col_key, title, _w, fmt in export_cols:
        if col_key not in COLOR_SPLIT_COL_SET:
            continue
        col_let = get_column_letter(col_idx_by_key[col_key])
        num_fmt = "#,##0" if fmt == "int" else ("#,##0.00" if fmt == "f2" else "#,##0.000")

        c1 = ws_sum.cell(row=r_ptr, column=1, value=title)
        c2 = ws_sum.cell(row=r_ptr, column=2, value=_unit_label_from_fmt(col_key, title, fmt))
        c3 = ws_sum.cell(row=r_ptr, column=3, value=f"={s1_ref}!{col_let}{row_white}")
        c4 = ws_sum.cell(row=r_ptr, column=4, value=f"={s1_ref}!{col_let}{row_color}")
        c5 = ws_sum.cell(row=r_ptr, column=5, value=f"=C{r_ptr}+D{r_ptr}")

        c1.font, c2.font = body_font, body_font
        c3.font, c4.font, c5.font = white_font, colored_font, total_font
        c3.fill, c4.fill, c5.fill = white_fill, colored_fill, total_fill
        c2.alignment = Alignment(horizontal="center")
        for c_num in (c3, c4, c5):
            c_num.number_format = num_fmt
            c_num.alignment = Alignment(horizontal="right")
        for c_all in (c1, c2, c3, c4, c5):
            c_all.border = border
        r_ptr += 1

    r_ptr += 1
    ws_sum.merge_cells(start_row=r_ptr, start_column=1, end_row=r_ptr, end_column=3)
    sec2 = ws_sum.cell(row=r_ptr, column=1, value="2. Остальные показатели (от «Пор. шт» до «Непр. шт»)")
    sec2.fill = header_fill
    sec2.font = header_font
    sec2.alignment = Alignment(horizontal="left", vertical="center")
    ws_sum.row_dimensions[r_ptr].height = 22
    r_ptr += 1

    for ci, htxt in enumerate(("Показатель", "Ед. изм.", "ИТОГО"), start=1):
        c = ws_sum.cell(row=r_ptr, column=ci, value=htxt)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    r_ptr += 1

    for c_idx, (col_key, title, _w, fmt) in enumerate(export_cols, start=1):
        if c_idx < first_sum_idx or col_key in COLOR_SPLIT_COL_SET or fmt not in ("int", "f2", "f3"):
            continue
        col_let = get_column_letter(c_idx)
        num_fmt = "#,##0" if fmt == "int" else ("#,##0.00" if fmt == "f2" else "#,##0.000")

        c1 = ws_sum.cell(row=r_ptr, column=1, value=title)
        c2 = ws_sum.cell(row=r_ptr, column=2, value=_unit_label_from_fmt(col_key, title, fmt))
        c3 = ws_sum.cell(row=r_ptr, column=3, value=f"={s1_ref}!{col_let}{row_total}")

        c1.font, c2.font, c3.font = body_font, body_font, total_font
        c2.alignment = Alignment(horizontal="center")
        c3.number_format = num_fmt
        c3.alignment = Alignment(horizontal="right")
        for c_all in (c1, c2, c3):
            c_all.border = border
        r_ptr += 1

    ws_sum.column_dimensions["A"].width = 24
    ws_sum.column_dimensions["B"].width = 10
    ws_sum.column_dimensions["C"].width = 16
    ws_sum.column_dimensions["D"].width = 16
    ws_sum.column_dimensions["E"].width = 16
    ws_sum.freeze_panes = "A5"

    wb.save(filepath)


def export_zp_num_to_excel(zp_num, filepath):
    rows = fetch_zp_rows_by_zp_num(zp_num)
    if not rows:
        return 0
    export_zp_to_excel(rows, filepath, zp_num=zp_num)
    return len(rows)


# ==============================================================================
# ВКЛАДКА «ЗП СЕЙЧАС»: РАСЦЕНКИ (CCALC.ZP_NOW_RATES), РАСЧЁТ И ЭКСПОРТ EXCEL
# ==============================================================================
# (rate_code, title, unit, default_rate_rub, qty_fmt, group_tag, col_w, rule_desc)
ZP_NOW_OPTIONS = [
    ("OKNO_WHITE",     "Окно белое",     "кв.м.",  522.100, "f3",  "PVH", 90, "Квадратура белого изделия (Окна + Двери + Глухари м²) при Цвет = #белый"),
    ("OKNO_COLOR",     "Окно цветное",   "кв.м.",  548.205, "f3",  "PVH", 92, "Квадратура цветного изделия (Окна + Двери + Глухари м²) при Цвет ≠ #белый"),
    ("METALL_2MM",     "Металл 2мм",     "дверь",  200.000, "int", "PVH", 82, "Количество дверей (изделий DVERI_SHT)"),
    ("PETLI_DVER",     "Петля дверная",  "шт.",    100.000, "int", "PVH", 86, "Количество дверных петель (PETLI_DVER_SHT)"),
    ("ZAMOK_DVER",     "Замок дверной",  "шт.",    100.000, "int", "PVH", 86, "Количество дверных замков (ZAMKI_DVER_SHT)"),
    ("ARKA",           "Арка",           "шт.",    300.000, "int", "PVH", 72, "Количество арок (ARKI_SHT)"),
    ("NEPRYAMOY",      "Непрямой",       "шт.",    300.000, "int", "PVH", 78, "Количество непрямоугольных изделий (NEPRYAMYE_SHT)"),
    ("NESTANDART_PVH", "Нестандарт ПВХ", "шт.",    580.000, "int", "PVH", 96, "Нестандарт ПВХ в штуках (NESTANDART_PVH, ручная правка)"),
    ("PEREDELKA_PVH",  "Переделка ПВХ",  "шт.",    800.000, "int", "PVH", 96, "Переделка ПВХ в штуках (PEREDELKA_PVH, ручная правка)"),
    ("OTLIV",          "Отлив",          "м.п.",    47.900, "f3",  "DOP", 74, "Метраж отливов (OTLIV_M)"),
    ("OTLIV_SPEC",     "Отл.спец",       "м.п.",    71.900, "f3",  "DOP", 78, "Метраж спецотливов (OTLIV_SPEC_M)"),
    ("DOBORKI",        "Доборки",        "м.п.",     8.600, "f3",  "DOP", 76, "Метраж доборных профилей (DOBORKI_M)"),
    ("PODOKONNIK",     "Подоконники",    "м.п.",    23.600, "f3",  "DOP", 88, "Метраж подоконников (PODOKONNIK_M)"),
    ("MS_OKN",         "М/С окон",       "шт.",     82.600, "int", "DOP", 78, "Количество оконных москитных сеток (MS_SHT)"),
    ("MS_DVER",        "М/С двер",       "шт.",    162.500, "int", "DOP", 78, "Количество дверных москитных сеток (MS_DVER_SHT)"),
    ("SP_1K",          "СП 1К",          "кв.м.",  171.430, "f3",  "SP",  78, "Площадь 1-камерных стеклопакетов (SP_1KAM)"),
    ("SP_2K",          "СП 2К",          "кв.м.",  260.880, "f3",  "SP",  78, "Площадь 2-камерных стеклопакетов (SP_2KAM)"),
    ("SP_FAKT",        "СП Факт",        "кв.м.",  260.880, "f3",  "SP",  78, "Площадь стеклопакетов Факт (SF_MKV)"),
    ("ST_GLASS",       "СТ",             "кв.м.",   17.890, "f3",  "SP",  70, "Площадь одиночного стекла СТ (ST_MKV)"),
    ("SHPR",           "ШПР",            "шт.",     46.210, "int", "SP",  72, "Количество шпросов (SHPR_SHT)"),
    ("SN_GLASS",       "Стекло нестанд", "кв.м.",   71.740, "f3",  "SP",  96, "Площадь нестандартных стёкол SN (SN_MKV)"),
    ("NESTANDART_SP",  "Нестандарт СП",  "шт.",    380.000, "int", "SP",  94, "Нестандарт СП в штуках (NESTANDART_SP, ручная правка)"),
    ("PEREDELKA_SP",   "Переделка СП",   "шт.",    400.000, "int", "SP",  94, "Переделка СП в штуках (PEREDELKA_SP, ручная правка)"),
]

DEFAULT_ZP_NOW_RATES = [
    (code, title, unit, rate, idx * 10, desc)
    for idx, (code, title, unit, rate, _qf, _grp, _w, desc) in enumerate(ZP_NOW_OPTIONS, start=1)
]

ZP_NOW_BASE_COLUMNS = [
    ("ZP_NUM",    "ЗП №",        74, "zpnum"),
    ("ZAKNUM",    "Заказ",      110, "str"),
    ("KONNUM",    "Констр.",     62, "int"),
    ("KOLVO_KON", "Кол-во к.",   68, "int"),
    ("DATE_ZAY",  "Дата заявки", 88, "date"),
    ("DATE_SHIP", "Отгрузка",    86, "date"),
    ("COLOR",     "Цвет",       115, "str"),
]

ZP_NOW_DISPLAY_COLUMNS = (
    ZP_NOW_BASE_COLUMNS[:-1]
    + [("TOTAL_RUB", "ИТОГО", 104, "f2"), ZP_NOW_BASE_COLUMNS[-1]]
    + [(code, title, col_w, "f2") for code, title, _u, _r, _qf, _g, col_w, _d in ZP_NOW_OPTIONS]
)

ZP_NOW_QTY_FMT_MAP = {code: qf for code, _t, _u, _r, qf, _g, _w, _d in ZP_NOW_OPTIONS}
ZP_NOW_GROUP_MAP = {code: grp for code, _t, _u, _r, _qf, grp, _w, _d in ZP_NOW_OPTIONS}
ZP_NOW_OPT_CODES = [code for code, *_ in ZP_NOW_OPTIONS]
ZP_NOW_OPT_SET = set(ZP_NOW_OPT_CODES)
ZP_NOW_MANUAL_TO_ZP_COL = {
    "NESTANDART_PVH": "NESTANDART_PVH",
    "PEREDELKA_PVH":  "PEREDELKA_PVH",
    "NESTANDART_SP":  "NESTANDART_SP",
    "PEREDELKA_SP":   "PEREDELKA_SP",
}


def format_rate_3dec(val):
    """Форматирует расценку с сохранением 3-го знака после запятой (например, 548.205, а 522.10)."""
    f = round(_to_float(val, 0.0), 3)
    s3 = f"{f:.3f}"
    return s3[:-1] if s3.endswith("0") else s3


def ensure_zp_now_rates_table(conn=None):
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        with conn.cursor(buffered=True) as cur:
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ZP_NOW_RATES` (
                    `id` INT AUTO_INCREMENT PRIMARY KEY,
                    `rate_code` VARCHAR(48) NOT NULL,
                    `title` VARCHAR(120) NOT NULL,
                    `unit` VARCHAR(24) NOT NULL DEFAULT 'шт.',
                    `rate_rub` DECIMAL(12,3) NOT NULL DEFAULT 0.000,
                    `sort_order` INT NOT NULL DEFAULT 100,
                    `is_active` TINYINT(1) NOT NULL DEFAULT 1,
                    `comment_text` VARCHAR(255) NOT NULL DEFAULT '',
                    UNIQUE KEY `uq_zpnow_code` (`rate_code`),
                    KEY `idx_zpnow_sort` (`sort_order`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)
            cur.executemany(
                f"""
                INSERT IGNORE INTO `{SRC_DB}`.`ZP_NOW_RATES`
                (`rate_code`, `title`, `unit`, `rate_rub`, `sort_order`, `is_active`, `comment_text`)
                VALUES (%s, %s, %s, %s, %s, 1, %s)
                """,
                DEFAULT_ZP_NOW_RATES,
            )
            conn.commit()
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def load_zp_now_rates(conn=None):
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        ensure_zp_now_rates_table(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`ZP_NOW_RATES` ORDER BY `sort_order` ASC, `id` ASC")
            return {r['rate_code']: r for r in cur.fetchall()}
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def save_zp_now_rates_batch(rate_updates):
    if not rate_updates:
        return 0
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_now_rates_table(conn)
        params = [
            (
                round(_to_float(item.get('rate_rub'), 0.0), 3),
                1 if int(bool(item.get('is_active', 1))) else 0,
                clean_str(item.get('comment_text'))[:255],
                clean_str(item.get('rate_code')),
            )
            for item in rate_updates
            if clean_str(item.get('rate_code'))
        ]
        if not params:
            return 0
        with conn.cursor() as cur:
            cur.executemany(
                f"""
                UPDATE `{SRC_DB}`.`ZP_NOW_RATES`
                SET `rate_rub` = %s, `is_active` = %s, `comment_text` = %s
                WHERE `rate_code` = %s
                """,
                params,
            )
            conn.commit()
            return len(params)
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def reset_zp_now_rates_to_defaults():
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_now_rates_table(conn)
        with conn.cursor() as cur:
            cur.executemany(
                f"""
                INSERT INTO `{SRC_DB}`.`ZP_NOW_RATES`
                (`rate_code`, `title`, `unit`, `rate_rub`, `sort_order`, `is_active`, `comment_text`)
                VALUES (%s, %s, %s, %s, %s, 1, %s)
                ON DUPLICATE KEY UPDATE
                    `title` = VALUES(`title`),
                    `unit` = VALUES(`unit`),
                    `rate_rub` = VALUES(`rate_rub`),
                    `sort_order` = VALUES(`sort_order`),
                    `is_active` = 1,
                    `comment_text` = VALUES(`comment_text`)
                """,
                DEFAULT_ZP_NOW_RATES,
            )
            conn.commit()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def _zp_now_rate_val(rates_map, code):
    r = (rates_map or {}).get(code)
    if not r or not int(r.get('is_active', 1)):
        return 0.0
    return _to_float(r.get('rate_rub'), 0.0)


def compute_zp_now_row(zp_row, rates_map):
    """
    Рассчитывает строку вкладки «ЗП сейчас» из записи CCALC.ZP и расценок CCALC.ZP_NOW_RATES.
    Возвращает словарь с базовыми полями, рублёвыми суммами по 23 опциям, исходными кол-вами
    (`QTY_<CODE>`) и итогами (`TOTAL_PVH`, `TOTAL_DOP`, `TOTAL_SP`, `TOTAL_RUB`).
    """
    is_white = is_exact_white_color(zp_row.get('COLOR'))
    total_area_m2 = round(
        _to_float(zp_row.get('OKNA_MKV'), 0.0)
        + _to_float(zp_row.get('DVERI_MKV'), 0.0)
        + _to_float(zp_row.get('GLUHAR_MKV'), 0.0),
        3,
    )

    qtys = {
        'OKNO_WHITE':     total_area_m2 if is_white else 0.0,
        'OKNO_COLOR':     0.0 if is_white else total_area_m2,
        'METALL_2MM':     int(round(_to_float(zp_row.get('DVERI_SHT'), 0.0))),
        'PETLI_DVER':     int(round(_to_float(zp_row.get('PETLI_DVER_SHT'), 0.0))),
        'ZAMOK_DVER':     int(round(_to_float(zp_row.get('ZAMKI_DVER_SHT'), 0.0))),
        'ARKA':           int(round(_to_float(zp_row.get('ARKI_SHT'), 0.0))),
        'NEPRYAMOY':      int(round(_to_float(zp_row.get('NEPRYAMYE_SHT'), 0.0))),
        'NESTANDART_PVH': int(round(_to_float(zp_row.get('NESTANDART_PVH'), 0.0))),
        'PEREDELKA_PVH':  int(round(_to_float(zp_row.get('PEREDELKA_PVH'), 0.0))),
        'OTLIV':          round(_to_float(zp_row.get('OTLIV_M'), 0.0), 3),
        'OTLIV_SPEC':     round(_to_float(zp_row.get('OTLIV_SPEC_M'), 0.0), 3),
        'DOBORKI':        round(_to_float(zp_row.get('DOBORKI_M'), 0.0), 3),
        'PODOKONNIK':     round(_to_float(zp_row.get('PODOKONNIK_M'), 0.0), 3),
        'MS_OKN':         int(round(_to_float(zp_row.get('MS_SHT'), 0.0))),
        'MS_DVER':        int(round(_to_float(zp_row.get('MS_DVER_SHT'), 0.0))),
        'SP_1K':          round(_to_float(zp_row.get('SP_1KAM'), 0.0), 3),
        'SP_2K':          round(_to_float(zp_row.get('SP_2KAM'), 0.0), 3),
        'SP_FAKT':        round(_to_float(zp_row.get('SF_MKV'), 0.0), 3),
        'ST_GLASS':       round(_to_float(zp_row.get('ST_MKV'), 0.0), 3),
        'SHPR':           int(round(_to_float(zp_row.get('SHPR_SHT'), 0.0))),
        'SN_GLASS':       round(_to_float(zp_row.get('SN_MKV'), 0.0), 3),
        'NESTANDART_SP':  int(round(_to_float(zp_row.get('NESTANDART_SP'), 0.0))),
        'PEREDELKA_SP':   int(round(_to_float(zp_row.get('PEREDELKA_SP'), 0.0))),
    }

    out = {
        'id':        zp_row.get('id'),
        'ZP_NUM':    clean_str(zp_row.get('ZP_NUM')),
        'ZAKNUM':    clean_str(zp_row.get('ZAKNUM')),
        'KONNUM':    int(round(_to_float(zp_row.get('KONNUM'), 0.0))),
        'KONID':     int(round(_to_float(zp_row.get('KONID'), 0.0))),
        'KOLVO_KON': int(round(_to_float(zp_row.get('KOLVO_KON'), 1.0))),
        'DATE_ZAY':  zp_row.get('DATE_ZAY'),
        'DATE_SHIP': zp_row.get('DATE_SHIP'),
        'COLOR':     clean_str(zp_row.get('COLOR')),
        'IS_WHITE':  1 if is_white else 0,
    }

    tot_pvh = tot_dop = tot_sp = 0.0
    for code in ZP_NOW_OPT_CODES:
        q = qtys[code]
        rub = round(float(q) * _zp_now_rate_val(rates_map, code), 2)
        out[f"QTY_{code}"] = q
        out[code] = rub
        grp = ZP_NOW_GROUP_MAP[code]
        if grp == 'PVH':
            tot_pvh += rub
        elif grp == 'DOP':
            tot_dop += rub
        else:
            tot_sp += rub

    out['TOTAL_PVH'] = round(tot_pvh, 2)
    out['TOTAL_DOP'] = round(tot_dop, 2)
    out['TOTAL_SP'] = round(tot_sp, 2)
    out['TOTAL_RUB'] = round(tot_pvh + tot_dop + tot_sp, 2)
    return out


def export_zp_now_to_excel(computed_rows, filepath, rates_map, zp_num=None):
    """
    Экспортирует расчёт «ЗП сейчас» в Excel (.xlsx) с 3 связанными листами:
      1) «ЗП сейчас (₽)» — таблица по конструкциям (все 23 опции в ₽ + ИТОГО с формулами SUM);
      2) «Сводка и Расценки» — сводная таблица (Кол-во × Расценка = Сумма ₽ с разбивкой ПВХ / Допы / СП);
      3) «Исходные кол-ва» — исходные количества (м², м, шт) по каждой конструкции для аудита.
    """
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()

    title_fill = PatternFill("solid", fgColor="0F172A")
    title_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_tot_fill = PatternFill("solid", fgColor="1E3A8A")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    tot_fill = PatternFill("solid", fgColor="DBEAFE")
    tot_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    rate_fill = PatternFill("solid", fgColor="FEF9C3")
    rate_font = Font(name="Calibri", size=10, bold=True, color="92400E")
    sec_fill = PatternFill("solid", fgColor="E2E8F0")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    uniq_orders = len({clean_str(r.get("ZAKNUM")) for r in computed_rows if clean_str(r.get("ZAKNUM"))})
    zp_tag = f"ЗП № {clean_str(zp_num)}" if clean_str(zp_num) else "Текущая выборка"
    caption = (
        f"ЗП сейчас — {zp_tag} | Заказов: {uniq_orders} | Конструкций: {len(computed_rows)} | "
        f"Дата: {date.today().strftime('%d.%m.%Y')}"
    )

    # --- Лист 1: ЗП сейчас (₽) ---
    ws1 = wb.active
    ws1.title = "ЗП сейчас (₽)"
    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
    c_t1 = ws1.cell(row=1, column=1, value=caption)
    c_t1.fill, c_t1.font = title_fill, title_font
    c_t1.alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[1].height = 24

    first_opt_idx = next(
        idx for idx, col in enumerate(ZP_NOW_DISPLAY_COLUMNS, start=1) if col[0] in ZP_NOW_OPT_SET
    )
    last_opt_idx = first_opt_idx + len(ZP_NOW_OPT_CODES) - 1
    last_col_idx = len(ZP_NOW_DISPLAY_COLUMNS)
    first_opt_let = get_column_letter(first_opt_idx)
    last_opt_let = get_column_letter(last_opt_idx)

    for ci, (ckey, title, w_px, _fmt) in enumerate(ZP_NOW_DISPLAY_COLUMNS, start=1):
        c = ws1.cell(row=2, column=ci, value=title)
        c.fill = hdr_tot_fill if ckey == "TOTAL_RUB" else hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
        ws1.column_dimensions[get_column_letter(ci)].width = max(10, round(w_px / 7.2, 1))
    ws1.row_dimensions[2].height = 28

    data_start = 3
    for off, r in enumerate(computed_rows):
        rn = data_start + off
        for ci, (ckey, _t, _w, fmt) in enumerate(ZP_NOW_DISPLAY_COLUMNS, start=1):
            if ckey == "TOTAL_RUB":
                val = f"=SUM({first_opt_let}{rn}:{last_opt_let}{rn})"
            elif fmt == "date":
                val = format_date_obj(parse_db_date(r.get(ckey))) if r.get(ckey) else ""
            elif fmt == "int":
                val = int(round(_to_float(r.get(ckey), 0.0)))
            elif fmt == "f2":
                val = round(_to_float(r.get(ckey), 0.0), 2)
            else:
                val = clean_str(r.get(ckey))
            cell = ws1.cell(row=rn, column=ci, value=val)
            cell.font = bold_font if ckey == "TOTAL_RUB" else body_font
            if ckey == "TOTAL_RUB":
                cell.fill = tot_fill
            cell.border = border
            if off % 2 == 1:
                cell.fill = zebra_fill
            if fmt == "int":
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            elif fmt == "f2":
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            elif fmt in ("date", "zpnum"):
                cell.alignment = Alignment(horizontal="center")

    data_end = data_start + len(computed_rows) - 1
    row_tot = data_end + 1 if computed_rows else data_start
    ws1.cell(row=row_tot, column=2, value=f"ИТОГО ({len(computed_rows)} констр.)")
    for ci, (ckey, _t, _w, fmt) in enumerate(ZP_NOW_DISPLAY_COLUMNS, start=1):
        cell = ws1.cell(row=row_tot, column=ci)
        cell.fill, cell.font, cell.border = tot_fill, tot_font, border
        if ckey == "TOTAL_RUB" or ci >= first_opt_idx:
            col_l = get_column_letter(ci)
            cell.value = f"=SUM({col_l}{data_start}:{col_l}{data_end})" if computed_rows else 0
            cell.number_format = "#,##0.00"
            cell.alignment = Alignment(horizontal="right")
        elif ckey == "KOLVO_KON":
            col_l = get_column_letter(ci)
            cell.value = f"=SUM({col_l}{data_start}:{col_l}{data_end})" if computed_rows else 0
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right")

    ws1.freeze_panes = "I3"
    if computed_rows:
        ws1.auto_filter.ref = f"A2:{get_column_letter(last_col_idx)}{data_end}"

    # --- Лист 3 (создадим данные, но в книге поставим 3-м): Исходные кол-ва ---
    ws_qty = wb.create_sheet(title="Исходные кол-ва")
    ws_qty.merge_cells(start_row=1, start_column=1, end_row=1, end_column=12)
    c_tq = ws_qty.cell(row=1, column=1, value=f"Исходные количества (м², м.п., шт.) — {zp_tag}")
    c_tq.fill, c_tq.font = title_fill, title_font
    ws_qty.row_dimensions[1].height = 24

    qty_cols = ZP_NOW_BASE_COLUMNS + [
        (code, f"{title}\n({unit})", col_w, qf)
        for code, title, unit, _r, qf, _g, col_w, _d in ZP_NOW_OPTIONS
    ]
    for ci, (_ck, title, w_px, _fmt) in enumerate(qty_cols, start=1):
        c = ws_qty.cell(row=2, column=ci, value=title)
        c.fill, c.font, c.border = hdr_fill, hdr_font, border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws_qty.column_dimensions[get_column_letter(ci)].width = max(10, round(w_px / 7.2, 1))
    ws_qty.row_dimensions[2].height = 30

    for off, r in enumerate(computed_rows):
        rn = data_start + off
        for ci, (ckey, _t, _w, fmt) in enumerate(qty_cols, start=1):
            raw = r.get(f"QTY_{ckey}") if ckey in ZP_NOW_OPT_SET else r.get(ckey)
            if fmt == "date":
                val = format_date_obj(parse_db_date(raw)) if raw else ""
            elif fmt == "int":
                val = int(round(_to_float(raw, 0.0)))
            elif fmt == "f3":
                val = round(_to_float(raw, 0.0), 3)
            else:
                val = clean_str(raw)
            cell = ws_qty.cell(row=rn, column=ci, value=val)
            cell.font, cell.border = body_font, border
            if off % 2 == 1:
                cell.fill = zebra_fill
            if fmt == "int":
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            elif fmt == "f3":
                cell.number_format = "#,##0.000"
                cell.alignment = Alignment(horizontal="right")
            elif fmt in ("date", "zpnum"):
                cell.alignment = Alignment(horizontal="center")

    ws_qty.cell(row=row_tot, column=2, value=f"ИТОГО ({len(computed_rows)} констр.)")
    qty_first_opt_idx = len(ZP_NOW_BASE_COLUMNS) + 1
    qty_col_letter = {}
    for ci, (ckey, _t, _w, fmt) in enumerate(qty_cols, start=1):
        cell = ws_qty.cell(row=row_tot, column=ci)
        cell.fill, cell.font, cell.border = tot_fill, tot_font, border
        if ci >= qty_first_opt_idx or ckey == "KOLVO_KON":
            col_l = get_column_letter(ci)
            qty_col_letter[ckey] = col_l
            cell.value = f"=SUM({col_l}{data_start}:{col_l}{data_end})" if computed_rows else 0
            cell.number_format = "#,##0" if fmt == "int" else "#,##0.000"
            cell.alignment = Alignment(horizontal="right")
    ws_qty.freeze_panes = "H3"

    # --- Лист 2: Сводка и Расценки (ставим 2-й вкладкой книги) ---
    ws2 = wb.create_sheet(title="Сводка и Расценки", index=1)
    ws2.merge_cells("A1:F1")
    c_t2 = ws2.cell(row=1, column=1, value=f"Сводка «ЗП сейчас» и действующие расценки — {zp_tag}")
    c_t2.fill, c_t2.font = title_fill, title_font
    ws2.row_dimensions[1].height = 24

    for ci, htxt in enumerate(("№", "Наименование опции", "Ед. изм.", "Кол-во", "Расценка, ₽", "Сумма, ₽"), start=1):
        c = ws2.cell(row=3, column=ci, value=htxt)
        c.fill = hdr_tot_fill if ci == 6 else hdr_fill
        c.font, c.border = hdr_font, border
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[3].height = 24

    q_ref = "'Исходные кол-ва'"
    r_p = 4
    grp_rows = {"PVH": [], "DOP": [], "SP": []}
    for idx_o, (code, title, unit, _def_r, qf, grp, _w, _desc) in enumerate(ZP_NOW_OPTIONS, start=1):
        q_let = qty_col_letter.get(code, "H")
        rate_v = _zp_now_rate_val(rates_map, code)

        c1 = ws2.cell(row=r_p, column=1, value=idx_o)
        c2 = ws2.cell(row=r_p, column=2, value=title)
        c3 = ws2.cell(row=r_p, column=3, value=unit)
        c4 = ws2.cell(row=r_p, column=4, value=f"={q_ref}!{q_let}{row_tot}")
        c5 = ws2.cell(row=r_p, column=5, value=round(rate_v, 3))
        c6 = ws2.cell(row=r_p, column=6, value=f"=ROUND(D{r_p}*E{r_p},2)")

        for c in (c1, c2, c3, c4, c5, c6):
            c.font, c.border = body_font, border
        c1.alignment = Alignment(horizontal="center")
        c3.alignment = Alignment(horizontal="center")
        c4.number_format = "#,##0" if qf == "int" else "#,##0.000"
        c4.alignment = Alignment(horizontal="right")
        c5.fill, c5.font = rate_fill, rate_font
        c5.number_format = "#,##0.000"
        c5.alignment = Alignment(horizontal="right")
        c6.font = bold_font
        c6.number_format = "#,##0.00"
        c6.alignment = Alignment(horizontal="right")
        grp_rows[grp].append(r_p)
        r_p += 1

    # Итого по группам + Общий ИТОГО
    for glbl, gkey in (("Итого ПВХ (изделия и работы)", "PVH"), ("Итого Доп. комплектующие и М/С", "DOP"), ("Итого Стеклопакеты и ШПР", "SP")):
        rows_g = grp_rows[gkey]
        ws2.cell(row=r_p, column=2, value=glbl)
        ws2.cell(row=r_p, column=6, value=f"=SUM(F{rows_g[0]}:F{rows_g[-1]})")
        for ci in range(1, 7):
            c = ws2.cell(row=r_p, column=ci)
            c.fill, c.font, c.border = sec_fill, bold_font, border
        ws2.cell(row=r_p, column=6).number_format = "#,##0.00"
        ws2.cell(row=r_p, column=6).alignment = Alignment(horizontal="right")
        r_p += 1

    ws2.cell(row=r_p, column=2, value="ВСЕГО ИТОГО К ОПЛАТЕ, ₽")
    ws2.cell(row=r_p, column=6, value=f"=SUM(F4:F{4 + len(ZP_NOW_OPTIONS) - 1})")
    for ci in range(1, 7):
        c = ws2.cell(row=r_p, column=ci)
        c.fill, c.font, c.border = tot_fill, tot_font, border
    ws2.cell(row=r_p, column=6).number_format = "#,##0.00"
    ws2.cell(row=r_p, column=6).alignment = Alignment(horizontal="right")

    for col_l, w in (("A", 6), ("B", 30), ("C", 10), ("D", 14), ("E", 14), ("F", 16)):
        ws2.column_dimensions[col_l].width = w
    ws2.freeze_panes = "A4"

    wb.save(filepath)


def export_zp_now_num_to_excel(zp_num, filepath):
    rows = fetch_zp_rows_by_zp_num(zp_num)
    rates_map = load_zp_now_rates()
    computed = [compute_zp_now_row(r, rates_map) for r in rows]
    export_zp_now_to_excel(computed, filepath, rates_map, zp_num=zp_num)
    return len(computed)
