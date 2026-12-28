# -*- coding: utf-8 -*-
"""
Модуль 28: zp_izdel_engine.py (Версия 2.5 — Шпрос исключён по RAZDEL=остекление, MATNAME и MATART в SQL и Python)
Движок расчёта сдельной ЗП по изделиям и справочник расценок (`CCALC.ZP_RATES`),
таблица изделий (`CCALC.ZP_IZDEL`) и настройка ПК фиксации (`CCALC.ZP_STAGE_CFG`).

Реализованные этапы (цеха):
  1. Цех 1 «Подготовка» (Рама и Створка отдельно, 2 ПК фиксации):
     • Пила (кол-во деталей рамы, створки, импоста; белый / цветной)
     • Армирование (оконный металл м, дверной металл м, копыта / 8, замки)
     • Дренажи (правила CNC: W0201 / W1801 / W1101 / W1601 по рамам, створкам и импостам; оконные/нажимные/офисные ручки)
     • Сварка (сварные углы без углов с порогом; рама/створка × белый/цветной)
     • Зачистка (углы; рама/створка × белый/цветной)
  2. Цех 2 «Импост / Резина» (Рама и Створка отдельно, 2 ПК фиксации):
     • Импост: точки соединения (= кол-во импостов × 2), металл импоста отдельно
       стандарт (245536/1/5, 245536/R/5, 244506/1/5) и остальной, пороги (= кол-во порогов × 2)
     • Подставочник: метраж подставочного бруса (низ рамы)
     • Резина: метраж уплотнения; покраска углов шт. (только цветные: 1-ст. нар/вн и 2-ст. ламинация)
  3. Цех 3 «Фурнитура» (собранное изделие, 1 ПК фиксации):
     • Комплект фурнитуры по створке, петли дверные, фрезеровка ответки под замок,
       монтаж штульпа (= кол-во штульпов × 2)
  4. Цех 4 «Штапиковка / ОТК» (изделие в сборе, 1 ПК фиксации):
     • Штапиковка: кол-во стеклопакетов весом ≤ 25 кг и > 25 кг (шт.), периметр сэндвича (м)
     • ОТК: кол-во изделий отдельно глухари и изделия со створками
  5. «Погрузка» (изделие в сборе, 1 ПК фиксации опционально):
     • Подсчёт изделий весом ≤ 100 кг и > 100 кг отдельно
"""

import json
import math
import re
from datetime import date, datetime

from config_db import (
    SRC_DB,
    DST_DB,
    MIN_SHIP_DATE,
    connect_db,
    parse_db_date,
    format_date_obj,
    is_non_zero_flag,
    clean_str,
)
import zp_engine as ze

try:
    from cutting_engine import enrich_parts_with_works
except Exception:
    enrich_parts_with_works = None

try:
    import cnc_engine as _cnc_mod
except Exception:
    _cnc_mod = None


# Стандартные артикулы армирования импоста (нормализуются: верхний регистр, русская Р -> латинская R)
IMP_ARM_STD_ARTICLES = {"245536/1/5", "245536/R/5", "244506/1/5"}

# Плотность стекла: 2.5 кг / м² на 1 мм толщины стекла
GLASS_KG_PER_M2_MM = 2.5
SP_HEAVY_KG_THRESHOLD = 25.0
LOAD_HEAVY_KG_THRESHOLD = 100.0


# ================= ОПИСАНИЕ РЕЖИМОВ ПРОСМОТРА (ЦЕХОВ) =================
WORKSHOP_VIEWS = [
    ("PREP",     "Цех 1: Подготовка",        "ZP_NUM",     "STAGE1_DATE", "STAGE1_DONE", "SUM_PREP_TOTAL",  False),
    ("IMP",      "Цех 2: Импост / Резина",   "ZP_NUM_2",   "STAGE2_DATE", "STAGE2_DONE", "SUM_IMP_TOTAL",   False),
    ("FURN",     "Цех 3: Фурнитура",         "ZP_NUM_3",   "STAGE3_DATE", "STAGE3_DONE", "SUM_FURN_TOTAL",  True),
    ("GLAZE",    "Цех 4: Штапиковка / ОТК",  "ZP_NUM_4",   "STAGE4_DATE", "STAGE4_DONE", "SUM_GLAZE_TOTAL", True),
    ("LOAD",     "Погрузка",                 "ZP_NUM_5",   "STAGE5_DATE", "STAGE5_DONE", "SUM_LOAD_TOTAL",  True),
    ("ALL_WORK", "Все цеха",                 "ZP_NOW_NUM", "STAGE4_DATE", "STAGE4_DONE", "SUM_ALL_NO_LOAD", False),
    ("SUMMARY",  "Сводка (Все цеха)",        "ZP_NUM",     "STAGE4_DATE", "STAGE4_DONE", "SUM_ALL_TOTAL",   True),
]
WORKSHOP_VIEW_MAP = {v[0]: v for v in WORKSHOP_VIEWS}


# ================= КОЛОНКИ ОТОБРАЖЕНИЯ ДЛЯ КАЖДОГО ЦЕХА =================
# (db_col, title, width_px, fmt_type)
ZP_IZDEL_COLUMNS_BY_VIEW = {
    "PREP": [
        ("ZP_NUM",            "ЗП №",            70, "zpnum"),
        ("ZAKNUM",            "Заказ",          104, "str"),
        ("KONNUM",            "Констр.",         56, "int"),
        ("NUMIZDELIE",        "Экз.",            44, "int"),
        ("ITEM_LABEL",        "Изделие",         90, "str"),
        ("COLOR_GROUP",       "Бел/Цв",          72, "str"),
        ("COLOR",             "Цвет",           102, "str"),
        ("DATE_ZAY",          "Дата заявки",     82, "date"),
        ("DATE_SHIP",         "Отгрузка",        82, "date"),
        ("STAGE1_DATE",       "Подгот. факт",   110, "dt"),
        ("SAW_RAMA_CNT",      "Пила рама",       66, "int"),
        ("SAW_STV_CNT",       "Пила ств.",       64, "int"),
        ("SAW_IMP_CNT",       "Пила имп.",       64, "int"),
        ("SUM_SAW",           "Пила ₽",          72, "f2"),
        ("ARM_STD_M",         "Арм. окн м",      74, "f3"),
        ("ARM_DVER_M",        "Арм. дв м",       72, "f3"),
        ("KOPYTA_VAL",        "Копыта/8",        66, "f3"),
        ("ZAMKI_CNT",         "Замки",           54, "int"),
        ("SUM_ARM",           "Арм. ₽",          72, "f2"),
        ("DRENAZH_CNT",       "Дрен./вент.",     74, "int"),
        ("RUCHKA_OKN_CNT",    "Ручка окн",       68, "int"),
        ("NAZHIM_CNT",        "Нажимн.",         62, "int"),
        ("OFIS_RUCHKA_CNT",   "Офисн. р.",       66, "int"),
        ("SUM_DREN",          "Дрен. ₽",         72, "f2"),
        ("WELD_CORNERS_CNT",  "Сварка угл.",     74, "int"),
        ("SUM_WELD",          "Сварка ₽",        74, "f2"),
        ("CLEAN_CORNERS_CNT", "Зачист. угл.",    76, "int"),
        ("SUM_CLEAN",         "Зачист. ₽",       74, "f2"),
        ("SUM_PREP_TOTAL",    "Итого Цех 1 ₽",   94, "f2"),
    ],
    "IMP": [
        ("ZP_NUM_2",             "ЗП №",             70, "zpnum"),
        ("ZAKNUM",               "Заказ",           104, "str"),
        ("KONNUM",               "Констр.",          56, "int"),
        ("NUMIZDELIE",           "Экз.",             44, "int"),
        ("ITEM_LABEL",           "Изделие",          90, "str"),
        ("COLOR_GROUP",          "Бел/Цв",           72, "str"),
        ("LAM_LABEL",            "Ламинация",        82, "str"),
        ("COLOR",                "Цвет",            102, "str"),
        ("DATE_ZAY",             "Дата заявки",      82, "date"),
        ("DATE_SHIP",            "Отгрузка",         82, "date"),
        ("STAGE2_DATE",          "Цех 2 факт",      110, "dt"),
        ("IMP_JOINTS_CNT",       "Импост т.с.",      76, "int"),
        ("IMP_ARM_STD_M",        "Мет. имп. стд м",  92, "f3"),
        ("IMP_ARM_OTHER_M",      "Мет. имп. ост м",  92, "f3"),
        ("POROG_POINTS_CNT",     "Пороги ×2",        72, "int"),
        ("SUM_IMPOST",           "Импост ₽",         76, "f2"),
        ("BRUS_M",               "Подставочн. м",    88, "f3"),
        ("SUM_BRUS",             "Подст. ₽",         74, "f2"),
        ("REZINA_M",             "Резина м",         76, "f3"),
        ("SUM_REZINA",           "Резина ₽",         74, "f2"),
        ("PAINT_CORNERS_1S_CNT", "Покр. 1-ст угл",   88, "int"),
        ("PAINT_CORNERS_2S_CNT", "Покр. 2-ст угл",   88, "int"),
        ("SUM_PAINT",            "Покраска ₽",       80, "f2"),
        ("SUM_IMP_TOTAL",        "Итого Цех 2 ₽",    96, "f2"),
    ],
    "FURN": [
        ("ZP_NUM_3",          "ЗП №",              70, "zpnum"),
        ("ZAKNUM",            "Заказ",            108, "str"),
        ("KONNUM",            "Констр.",           58, "int"),
        ("NUMIZDELIE",        "Экз.",              46, "int"),
        ("UNIT_LABEL",        "Изделие в сборе",  135, "str"),
        ("COLOR_GROUP",       "Бел/Цв",            74, "str"),
        ("COLOR",             "Цвет",             108, "str"),
        ("DATE_ZAY",          "Дата заявки",       84, "date"),
        ("DATE_SHIP",         "Отгрузка",          84, "date"),
        ("STAGE3_DATE",       "Фурн. факт",       112, "dt"),
        ("FURN_KOMPL_CNT",    "Компл. фурн.",      86, "int"),
        ("PETLI_DVER_CNT",    "Петли дв.",         74, "int"),
        ("OTVETKA_ZAMOK_CNT", "Ответка зам.",      86, "int"),
        ("SHTULP_POINTS_CNT", "Штульп ×2",         78, "int"),
        ("SUM_FURN_TOTAL",    "Итого Цех 3 ₽",    102, "f2"),
    ],
    "GLAZE": [
        ("ZP_NUM_4",          "ЗП №",              70, "zpnum"),
        ("ZAKNUM",            "Заказ",            108, "str"),
        ("KONNUM",            "Констр.",           58, "int"),
        ("NUMIZDELIE",        "Экз.",              46, "int"),
        ("UNIT_LABEL",        "Изделие в сборе",  135, "str"),
        ("COLOR_GROUP",       "Бел/Цв",            74, "str"),
        ("DATE_ZAY",          "Дата заявки",       84, "date"),
        ("DATE_SHIP",         "Отгрузка",          84, "date"),
        ("STAGE4_DATE",       "Штап./ОТК факт",   114, "dt"),
        ("SP_LE25_CNT",       "СП ≤25 кг шт",      86, "int"),
        ("SP_GT25_CNT",       "СП >25 кг шт",      86, "int"),
        ("SENDVICH_PERIM_M",  "Сэндв. перим. м",   96, "f3"),
        ("SUM_SHTAP",         "Штапик. ₽",         82, "f2"),
        ("OTK_GLUHAR_CNT",    "ОТК глух.",         74, "int"),
        ("OTK_STV_CNT",       "ОТК со ств.",       82, "int"),
        ("SUM_OTK",           "ОТК ₽",             78, "f2"),
        ("SUM_GLAZE_TOTAL",   "Итого Цех 4 ₽",    102, "f2"),
    ],
    "LOAD": [
        ("ZP_NUM_5",          "ЗП №",              70, "zpnum"),
        ("ZAKNUM",            "Заказ",            110, "str"),
        ("KONNUM",            "Констр.",           58, "int"),
        ("NUMIZDELIE",        "Экз.",              46, "int"),
        ("UNIT_LABEL",        "Изделие в сборе",  145, "str"),
        ("COLOR_GROUP",       "Бел/Цв",            74, "str"),
        ("DATE_ZAY",          "Дата заявки",       86, "date"),
        ("DATE_SHIP",         "Отгрузка",          86, "date"),
        ("STAGE5_DATE",       "Погрузка факт",    114, "dt"),
        ("UNIT_VES_KG",       "Вес изд. кг",       86, "f2"),
        ("LOAD_LE100_CNT",    "До 100 кг шт",      88, "int"),
        ("LOAD_GT100_CNT",    "Свыше 100 кг шт",   96, "int"),
        ("SUM_LOAD_TOTAL",    "Погрузка ₽",        96, "f2"),
    ],
    "ALL_WORK": [
        ("ZP_NOW_NUM",           "ЗП №",             72, "zpnum"),
        ("ZAKNUM",               "Заказ",           104, "str"),
        ("KONNUM",               "Констр.",          56, "int"),
        ("NUMIZDELIE",           "Экз.",             44, "int"),
        ("ITEM_LABEL",           "Изделие",          90, "str"),
        ("COLOR_GROUP",          "Бел/Цв",           72, "str"),
        ("LAM_LABEL",            "Ламинация",        82, "str"),
        ("COLOR",                "Цвет",            102, "str"),
        ("DATE_ZAY",             "Дата заявки",      82, "date"),
        ("DATE_SHIP",            "Отгрузка",         82, "date"),
        # --- Цех 1: Подготовка ---
        ("SAW_RAMA_CNT",         "Пила рама",        66, "int"),
        ("SAW_STV_CNT",          "Пила ств.",        64, "int"),
        ("SAW_IMP_CNT",          "Пила имп.",        64, "int"),
        ("SUM_SAW",              "Пила ₽",           72, "f2"),
        ("ARM_STD_M",            "Арм. окн м",       74, "f3"),
        ("ARM_DVER_M",           "Арм. дв м",        72, "f3"),
        ("KOPYTA_VAL",           "Копыта/8",         66, "f3"),
        ("ZAMKI_CNT",            "Замки",            54, "int"),
        ("SUM_ARM",              "Арм. ₽",           72, "f2"),
        ("DRENAZH_CNT",          "Дрен./вент.",      74, "int"),
        ("RUCHKA_OKN_CNT",       "Ручка окн",        68, "int"),
        ("NAZHIM_CNT",           "Нажимн.",          62, "int"),
        ("OFIS_RUCHKA_CNT",      "Офисн. р.",        66, "int"),
        ("SUM_DREN",             "Дрен. ₽",          72, "f2"),
        ("WELD_CORNERS_CNT",     "Сварка угл.",      74, "int"),
        ("SUM_WELD",             "Сварка ₽",         74, "f2"),
        ("CLEAN_CORNERS_CNT",    "Зачист. угл.",     76, "int"),
        ("SUM_CLEAN",            "Зачист. ₽",        74, "f2"),
        ("SUM_PREP_TOTAL",       "Итого Цех 1 ₽",    94, "f2"),
        # --- Цех 2: Импост / Резина ---
        ("IMP_JOINTS_CNT",       "Импост т.с.",      76, "int"),
        ("IMP_ARM_STD_M",        "Мет. имп. стд м",  92, "f3"),
        ("IMP_ARM_OTHER_M",      "Мет. имп. ост м",  92, "f3"),
        ("POROG_POINTS_CNT",     "Пороги ×2",        72, "int"),
        ("SUM_IMPOST",           "Импост ₽",         76, "f2"),
        ("BRUS_M",               "Подставочн. м",    88, "f3"),
        ("SUM_BRUS",             "Подст. ₽",         74, "f2"),
        ("REZINA_M",             "Резина м",         76, "f3"),
        ("SUM_REZINA",           "Резина ₽",         74, "f2"),
        ("PAINT_CORNERS_1S_CNT", "Покр. 1-ст угл",   88, "int"),
        ("PAINT_CORNERS_2S_CNT", "Покр. 2-ст угл",   88, "int"),
        ("SUM_PAINT",            "Покраска ₽",       80, "f2"),
        ("SUM_IMP_TOTAL",        "Итого Цех 2 ₽",    96, "f2"),
        # --- Цех 3: Фурнитура ---
        ("FURN_KOMPL_CNT",       "Компл. фурн.",     86, "int"),
        ("PETLI_DVER_CNT",       "Петли дв.",        74, "int"),
        ("OTVETKA_ZAMOK_CNT",    "Ответка зам.",     86, "int"),
        ("SHTULP_POINTS_CNT",    "Штульп ×2",        78, "int"),
        ("SUM_FURN_TOTAL",       "Итого Цех 3 ₽",   100, "f2"),
        # --- Цех 4: Штапиковка / ОТК ---
        ("SP_LE25_CNT",          "СП ≤25 кг шт",     86, "int"),
        ("SP_GT25_CNT",          "СП >25 кг шт",     86, "int"),
        ("SENDVICH_PERIM_M",     "Сэндв. перим. м",  96, "f3"),
        ("SUM_SHTAP",            "Штапик. ₽",        82, "f2"),
        ("OTK_GLUHAR_CNT",       "ОТК глух.",        74, "int"),
        ("OTK_STV_CNT",          "ОТК со ств.",      82, "int"),
        ("SUM_OTK",              "ОТК ₽",            78, "f2"),
        ("SUM_GLAZE_TOTAL",      "Итого Цех 4 ₽",   100, "f2"),
        # --- Общий итог без Погрузки ---
        ("SUM_ALL_NO_LOAD",      "Итого Все цеха ₽", 110, "f2"),
    ],
    "SUMMARY": [
        ("ZP_NUM",            "ЗП № (Ц1)",         74, "zpnum"),
        ("ZAKNUM",            "Заказ",            108, "str"),
        ("KONNUM",            "Констр.",           56, "int"),
        ("NUMIZDELIE",        "Экз.",              44, "int"),
        ("UNIT_LABEL",        "Изделие в сборе",  140, "str"),
        ("COLOR_GROUP",       "Бел/Цв",            72, "str"),
        ("DATE_ZAY",          "Дата заявки",       82, "date"),
        ("DATE_SHIP",         "Отгрузка",          82, "date"),
        ("UNIT_VES_KG",       "Вес кг",            68, "f2"),
        ("UNIT_SUM_PREP",     "Цех 1 Подг. ₽",     92, "f2"),
        ("UNIT_SUM_IMP",      "Цех 2 Имп. ₽",      92, "f2"),
        ("SUM_FURN_TOTAL",    "Цех 3 Фурн. ₽",     92, "f2"),
        ("SUM_GLAZE_TOTAL",   "Цех 4 Штап. ₽",     92, "f2"),
        ("SUM_LOAD_TOTAL",    "Погрузка ₽",        86, "f2"),
        ("SUM_ALL_TOTAL",     "ВСЕГО ₽",           98, "f2"),
    ],
}

# Обратная совместимость
ZP_IZDEL_COLUMNS = ZP_IZDEL_COLUMNS_BY_VIEW["PREP"]

FIRST_SUM_COL_BY_VIEW = {
    "PREP":    "SAW_RAMA_CNT",
    "IMP":     "IMP_JOINTS_CNT",
    "FURN":    "FURN_KOMPL_CNT",
    "GLAZE":   "SP_LE25_CNT",
    "LOAD":     "UNIT_VES_KG",
    "ALL_WORK": "SAW_RAMA_CNT",
    "SUMMARY":  "UNIT_VES_KG",
}
FIRST_SUM_IZDEL_COL = FIRST_SUM_COL_BY_VIEW["PREP"]


# ================= СТАРТОВЫЙ СПРАВОЧНИК РАСЦЕНОК CCALC.ZP_RATES =================
# (workshop_code, workshop_name, op_group, op_group_name, rate_code, title, unit, item_scope, color_scope, rate_rub, sort_order, comment)
DEFAULT_ZP_RATES = [
    # --- Цех 1: Подготовка ---
    ("PREP",  "Цех 1: Подготовка",       "SAW",     "Пила",          "SAW_RAMA_W",      "Пила — Рама (белый)",                              "распил", "RAMA",    "WHITE", 0.00, 10, "Количество деталей рамы (белый)"),
    ("PREP",  "Цех 1: Подготовка",       "SAW",     "Пила",          "SAW_RAMA_C",      "Пила — Рама (цветной)",                            "распил", "RAMA",    "COLOR", 0.00, 11, "Количество деталей рамы (цветной)"),
    ("PREP",  "Цех 1: Подготовка",       "SAW",     "Пила",          "SAW_STV_W",       "Пила — Створка (белый)",                           "распил", "STVORKA", "WHITE", 0.00, 12, "Количество деталей створки (белый)"),
    ("PREP",  "Цех 1: Подготовка",       "SAW",     "Пила",          "SAW_STV_C",       "Пила — Створка (цветной)",                         "распил", "STVORKA", "COLOR", 0.00, 13, "Количество деталей створки (цветной)"),
    ("PREP",  "Цех 1: Подготовка",       "SAW",     "Пила",          "SAW_IMP_W",       "Пила — Импост (белый)",                            "распил", "ALL",     "WHITE", 0.00, 14, "Количество деталей импоста (белый)"),
    ("PREP",  "Цех 1: Подготовка",       "SAW",     "Пила",          "SAW_IMP_C",       "Пила — Импост (цветной)",                          "распил", "ALL",     "COLOR", 0.00, 15, "Количество деталей импоста (цветной)"),
    ("PREP",  "Цех 1: Подготовка",       "ARM",     "Армирование",   "ARM_STD_RAMA",    "Армирование — Рама оконная",                       "м.п.",   "RAMA",    "ALL",   0.00, 20, "Оконное армирование рамы в метрах"),
    ("PREP",  "Цех 1: Подготовка",       "ARM",     "Армирование",   "ARM_STD_STV",     "Армирование — Створка оконная",                    "м.п.",   "STVORKA", "ALL",   0.00, 21, "Оконное армирование створки в метрах"),
    ("PREP",  "Цех 1: Подготовка",       "ARM",     "Армирование",   "ARM_DVER_RAMA",   "Армирование — Дверное (рама)",                     "м.п.",   "RAMA",    "ALL",   0.00, 22, "Дверное армирование рамы (40x50/50x40/35x42) в метрах"),
    ("PREP",  "Цех 1: Подготовка",       "ARM",     "Армирование",   "ARM_DVER_STV",    "Армирование — Дверное (створка)",                  "м.п.",   "STVORKA", "ALL",   0.00, 23, "Дверное армирование створки (40x50/50x40/35x42) в метрах"),
    ("PREP",  "Цех 1: Подготовка",       "ARM",     "Армирование",   "ARM_KOPYTA",      "Армирование — Копыта (кол-во / 8)",                "компл.", "ALL",     "ALL",   0.00, 24, "Количество копыт из BASE3, делённое на 8"),
    ("PREP",  "Цех 1: Подготовка",       "ARM",     "Армирование",   "ARM_ZAMOK",       "Армирование — Замок дверной",                      "шт.",    "STVORKA", "ALL",   0.00, 25, "Количество дверных замков"),
    ("PREP",  "Цех 1: Подготовка",       "DREN",    "Дренажи",       "DREN_HOLE",       "Дренажи и вент. отверстия",                        "отв.",   "ALL",     "ALL",   0.00, 30, "Расчёт из cutting_engine (W0301)"),
    ("PREP",  "Цех 1: Подготовка",       "DREN",    "Дренажи",       "DREN_RUCHKA_OKN", "Ручка оконная",                                    "шт.",    "STVORKA", "ALL",   0.00, 31, "Подготовка под оконную ручку"),
    ("PREP",  "Цех 1: Подготовка",       "DREN",    "Дренажи",       "DREN_NAZHIM",     "Нажимной гарнитур",                                "шт.",    "STVORKA", "ALL",   0.00, 32, "Подготовка под нажимной гарнитур"),
    ("PREP",  "Цех 1: Подготовка",       "DREN",    "Дренажи",       "DREN_OFIS",       "Офисная ручка",                                    "шт.",    "STVORKA", "ALL",   0.00, 33, "Подготовка под офисную ручку"),
    ("PREP",  "Цех 1: Подготовка",       "WELD",    "Сварка",        "WELD_RAMA_W",     "Сварка — Угол рамы (белый)",                       "угол",   "RAMA",    "WHITE", 0.00, 40, "Сварные углы рамы без углов с порогом (белый)"),
    ("PREP",  "Цех 1: Подготовка",       "WELD",    "Сварка",        "WELD_RAMA_C",     "Сварка — Угол рамы (цветной)",                     "угол",   "RAMA",    "COLOR", 0.00, 41, "Сварные углы рамы без углов с порогом (цветной)"),
    ("PREP",  "Цех 1: Подготовка",       "WELD",    "Сварка",        "WELD_STV_W",      "Сварка — Угол створки (белый)",                    "угол",   "STVORKA", "WHITE", 0.00, 42, "Сварные углы створки (белый)"),
    ("PREP",  "Цех 1: Подготовка",       "WELD",    "Сварка",        "WELD_STV_C",      "Сварка — Угол створки (цветной)",                  "угол",   "STVORKA", "COLOR", 0.00, 43, "Сварные углы створки (цветной)"),
    ("PREP",  "Цех 1: Подготовка",       "CLEAN",   "Зачистка",      "CLEAN_RAMA_W",    "Зачистка — Угол рамы (белый)",                     "угол",   "RAMA",    "WHITE", 0.00, 50, "Зачистка углов рамы (белый)"),
    ("PREP",  "Цех 1: Подготовка",       "CLEAN",   "Зачистка",      "CLEAN_RAMA_C",    "Зачистка — Угол рамы (цветной)",                   "угол",   "RAMA",    "COLOR", 0.00, 51, "Зачистка углов рамы (цветной)"),
    ("PREP",  "Цех 1: Подготовка",       "CLEAN",   "Зачистка",      "CLEAN_STV_W",     "Зачистка — Угол створки (белый)",                  "угол",   "STVORKA", "WHITE", 0.00, 52, "Зачистка углов створки (белый)"),
    ("PREP",  "Цех 1: Подготовка",       "CLEAN",   "Зачистка",      "CLEAN_STV_C",     "Зачистка — Угол створки (цветной)",                "угол",   "STVORKA", "COLOR", 0.00, 53, "Зачистка углов створки (цветной)"),

    # --- Цех 2: Импост / Резина ---
    ("IMP",   "Цех 2: Импост / Резина",  "IMPOST",  "Импост",        "IMP_JOINT",       "Импост — Точка соединения (импосты × 2)",          "т.с.",   "ALL",     "ALL",   0.00, 110, "Количество импостов × 2"),
    ("IMP",   "Цех 2: Импост / Резина",  "IMPOST",  "Импост",        "IMP_ARM_STD",     "Импост — Металл стандарт (245536/1/5, R/5, 244506)","м.п.",   "ALL",     "ALL",   0.00, 111, "Артикулы 245536/1/5, 245536/R/5, 244506/1/5"),
    ("IMP",   "Цех 2: Импост / Резина",  "IMPOST",  "Импост",        "IMP_ARM_OTHER",   "Импост — Металл остальной",                        "м.п.",   "ALL",     "ALL",   0.00, 112, "Остальное армирование импоста"),
    ("IMP",   "Цех 2: Импост / Резина",  "IMPOST",  "Импост",        "IMP_POROG",       "Импост — Порог (пороги × 2)",                      "т.с.",   "RAMA",    "ALL",   0.00, 113, "Количество порогов × 2"),
    ("IMP",   "Цех 2: Импост / Резина",  "PODSTAV", "Подставочник",  "PODSTAV_M",       "Подставочник — Брус подставочный (низ рамы)",      "м.п.",   "RAMA",    "ALL",   0.00, 120, "Метраж подставочного бруса по низу рамы"),
    ("IMP",   "Цех 2: Импост / Резина",  "REZINA",  "Резина",        "REZINA_RAMA",     "Резина — Уплотнение рамы",                         "м.п.",   "RAMA",    "ALL",   0.00, 130, "Метраж уплотнения по раме"),
    ("IMP",   "Цех 2: Импост / Резина",  "REZINA",  "Резина",        "REZINA_STV",      "Резина — Уплотнение створки",                      "м.п.",   "STVORKA", "ALL",   0.00, 131, "Метраж уплотнения по створке"),
    ("IMP",   "Цех 2: Импост / Резина",  "PAINT",   "Покраска",      "PAINT_RAMA_1S",   "Покраска углов рамы — 1-ст. ламинация (нар/вн)",   "угол",   "RAMA",    "COLOR", 0.00, 140, "Только цветные с односторонней ламинацией"),
    ("IMP",   "Цех 2: Импост / Резина",  "PAINT",   "Покраска",      "PAINT_RAMA_2S",   "Покраска углов рамы — 2-ст. ламинация",            "угол",   "RAMA",    "COLOR", 0.00, 141, "Только цветные с двухсторонней ламинацией"),
    ("IMP",   "Цех 2: Импост / Резина",  "PAINT",   "Покраска",      "PAINT_STV_1S",    "Покраска углов створки — 1-ст. ламинация (нар/вн)","угол",   "STVORKA", "COLOR", 0.00, 142, "Только цветные с односторонней ламинацией"),
    ("IMP",   "Цех 2: Импост / Резина",  "PAINT",   "Покраска",      "PAINT_STV_2S",    "Покраска углов створки — 2-ст. ламинация",         "угол",   "STVORKA", "COLOR", 0.00, 143, "Только цветные с двухсторонней ламинацией"),

    # --- Цех 3: Фурнитура ---
    ("FURN",  "Цех 3: Фурнитура",        "FURN",    "Фурнитура",     "FURN_KOMPL",      "Фурнитура — Комплект фурнитуры по створке",        "компл.", "UNIT",    "ALL",   0.00, 210, "Количество створок с фурнитурой в изделии"),
    ("FURN",  "Цех 3: Фурнитура",        "FURN",    "Фурнитура",     "FURN_PETLI_DVER", "Фурнитура — Петли дверные",                        "шт.",    "UNIT",    "ALL",   0.00, 211, "Количество дверных петель (BASE3)"),
    ("FURN",  "Цех 3: Фурнитура",        "FURN",    "Фурнитура",     "FURN_OTVETKA",    "Фурнитура — Фрезеровка ответки под замок",         "шт.",    "UNIT",    "ALL",   0.00, 212, "По числу дверных замков в изделии"),
    ("FURN",  "Цех 3: Фурнитура",        "FURN",    "Фурнитура",     "FURN_SHTULP",     "Фурнитура — Монтаж штульпа (штульпы × 2)",         "т.с.",   "UNIT",    "ALL",   0.00, 213, "Количество штульпов × 2"),

    # --- Цех 4: Штапиковка / ОТК ---
    ("GLAZE", "Цех 4: Штапиковка / ОТК", "SHTAP",   "Штапиковка",    "GLAZE_SP_LE25",   "Штапиковка — Стеклопакет до 25 кг",                "шт.",    "UNIT",    "ALL",   0.00, 310, "Количество стеклопакетов весом ≤ 25 кг"),
    ("GLAZE", "Цех 4: Штапиковка / ОТК", "SHTAP",   "Штапиковка",    "GLAZE_SP_GT25",   "Штапиковка — Стеклопакет свыше 25 кг",             "шт.",    "UNIT",    "ALL",   0.00, 311, "Количество стеклопакетов весом > 25 кг"),
    ("GLAZE", "Цех 4: Штапиковка / ОТК", "SHTAP",   "Штапиковка",    "GLAZE_SENDVICH_M","Штапиковка — Периметр сэндвича",                   "м.п.",   "UNIT",    "ALL",   0.00, 312, "Периметр сэндвич-панелей в метрах"),
    ("GLAZE", "Цех 4: Штапиковка / ОТК", "OTK",     "ОТК",           "OTK_GLUHAR",      "ОТК — Глухое изделие (глухарь)",                   "изд.",   "UNIT",    "ALL",   0.00, 320, "Изделие без створок"),
    ("GLAZE", "Цех 4: Штапиковка / ОТК", "OTK",     "ОТК",           "OTK_STV",         "ОТК — Изделие со створкой",                        "изд.",   "UNIT",    "ALL",   0.00, 321, "Изделие с 1 и более створками"),

    # --- Погрузка ---
    ("LOAD",  "Погрузка",                "LOAD",    "Погрузка",      "LOAD_LE100",      "Погрузка — Изделие до 100 кг",                     "изд.",   "UNIT",    "ALL",   0.00, 410, "Собранное изделие весом ≤ 100 кг"),
    ("LOAD",  "Погрузка",                "LOAD",    "Погрузка",      "LOAD_GT100",      "Погрузка — Изделие свыше 100 кг",                  "изд.",   "UNIT",    "ALL",   0.00, 411, "Собранное изделие весом > 100 кг"),
]

DEFAULT_STAGE_CFG = [
    ("PREP_RAMA",    "PREP",  "Цех 1 (Подготовка) — ПК фиксации РАМ",            None, "", "IP рабочего места для фиксации рам в Цехе 1"),
    ("PREP_STVORKA", "PREP",  "Цех 1 (Подготовка) — ПК фиксации СТВОРОК",        None, "", "IP рабочего места для фиксации створок в Цехе 1"),
    ("IMP_RAMA",     "IMP",   "Цех 2 (Импост/Резина) — ПК фиксации РАМ",         None, "", "IP рабочего места для фиксации рам в Цехе 2"),
    ("IMP_STVORKA",  "IMP",   "Цех 2 (Импост/Резина) — ПК фиксации СТВОРОК",     None, "", "IP рабочего места для фиксации створок в Цехе 2"),
    ("FURN_UNIT",    "FURN",  "Цех 3 (Фурнитура) — ПК фиксации изделия в сборе", None, "", "IP рабочего места для фиксации собранного изделия в Цехе 3"),
    ("GLAZE_UNIT",   "GLAZE", "Цех 4 (Штапиковка/ОТК) — ПК фиксации в сборе",    None, "", "IP рабочего места для фиксации изделия в Цехе 4"),
    ("LOAD_UNIT",    "LOAD",  "Погрузка — ПК фиксации отгрузки/погрузки",        None, "", "IP рабочего места для фиксации погрузки (опционально)"),
]


# ================= DDL И АВТО-МИГРАЦИЯ ТАБЛИЦ =================
def ensure_zp_izdel_tables(conn=None):
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        with conn.cursor(buffered=True) as cur:
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ZP_RATES` (
                    `id` INT AUTO_INCREMENT PRIMARY KEY,
                    `workshop_code` VARCHAR(32) NOT NULL DEFAULT 'PREP',
                    `workshop_name` VARCHAR(80) NOT NULL DEFAULT 'Цех 1: Подготовка',
                    `op_group` VARCHAR(32) NOT NULL,
                    `op_group_name` VARCHAR(64) NOT NULL,
                    `rate_code` VARCHAR(48) NOT NULL,
                    `title` VARCHAR(160) NOT NULL,
                    `unit` VARCHAR(24) NOT NULL DEFAULT 'шт.',
                    `item_scope` VARCHAR(16) NOT NULL DEFAULT 'ALL',
                    `color_scope` VARCHAR(16) NOT NULL DEFAULT 'ALL',
                    `rate_rub` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `sort_order` INT NOT NULL DEFAULT 100,
                    `is_active` TINYINT(1) NOT NULL DEFAULT 1,
                    `comment_text` VARCHAR(255) NOT NULL DEFAULT '',
                    UNIQUE KEY `uq_zprates_code` (`rate_code`),
                    KEY `idx_zprates_ws` (`workshop_code`, `sort_order`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)
            cur.executemany(
                f"""
                INSERT IGNORE INTO `{SRC_DB}`.`ZP_RATES`
                (`workshop_code`, `workshop_name`, `op_group`, `op_group_name`,
                 `rate_code`, `title`, `unit`, `item_scope`, `color_scope`,
                 `rate_rub`, `sort_order`, `is_active`, `comment_text`)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, 1, %s)
                """,
                DEFAULT_ZP_RATES,
            )

            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ZP_STAGE_CFG` (
                    `stage_code` VARCHAR(32) NOT NULL PRIMARY KEY,
                    `workshop_code` VARCHAR(32) NOT NULL DEFAULT 'PREP',
                    `title` VARCHAR(120) NOT NULL,
                    `workplace_ip` INT DEFAULT NULL,
                    `workplace_name` VARCHAR(120) NOT NULL DEFAULT '',
                    `comment_text` VARCHAR(255) NOT NULL DEFAULT ''
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)
            cur.executemany(
                f"""
                INSERT IGNORE INTO `{SRC_DB}`.`ZP_STAGE_CFG`
                (`stage_code`, `workshop_code`, `title`, `workplace_ip`, `workplace_name`, `comment_text`)
                VALUES (%s, %s, %s, %s, %s, %s)
                """,
                DEFAULT_STAGE_CFG,
            )

            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ZP_IZDEL` (
                    `id` BIGINT AUTO_INCREMENT PRIMARY KEY,
                    `ZP_NUM` VARCHAR(32) NOT NULL DEFAULT '',
                    `ZP_NUM_2` VARCHAR(32) NOT NULL DEFAULT '',
                    `ZP_NUM_3` VARCHAR(32) NOT NULL DEFAULT '',
                    `ZP_NUM_4` VARCHAR(32) NOT NULL DEFAULT '',
                    `ZP_NUM_5` VARCHAR(32) NOT NULL DEFAULT '',
                    `ZAKNUM` VARCHAR(64) NOT NULL,
                    `KONNUM` INT NOT NULL,
                    `KONID` INT NOT NULL DEFAULT 0,
                    `NUMIZDELIE` INT NOT NULL DEFAULT 1,
                    `RAMAID` INT NOT NULL DEFAULT 0,
                    `OBJID` INT NOT NULL DEFAULT 0,
                    `ITEM_TYPE` VARCHAR(16) NOT NULL,
                    `ITEM_LABEL` VARCHAR(48) NOT NULL DEFAULT '',
                    `IS_UNIT_ANCHOR` TINYINT(1) NOT NULL DEFAULT 0,
                    `UNIT_LABEL` VARCHAR(64) NOT NULL DEFAULT '',
                    `UNIT_SASH_CNT` INT NOT NULL DEFAULT 0,
                    `UNIT_VES_KG` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `IS_DOOR` TINYINT(1) NOT NULL DEFAULT 0,
                    `DATE_ZAY` DATE DEFAULT NULL,
                    `DATE_SHIP` DATE DEFAULT NULL,
                    `COLOR` VARCHAR(100) NOT NULL DEFAULT '',
                    `IS_COLORED` TINYINT(1) NOT NULL DEFAULT 0,
                    `LAM_SIDE` TINYINT(1) NOT NULL DEFAULT 0,
                    `DETALS_JSON` TEXT DEFAULT NULL,
                    `UNIT_DETALS_JSON` TEXT DEFAULT NULL,
                    -- Цех 1: Подготовка
                    `SAW_RAMA_CNT` INT NOT NULL DEFAULT 0,
                    `SAW_STV_CNT` INT NOT NULL DEFAULT 0,
                    `SAW_IMP_CNT` INT NOT NULL DEFAULT 0,
                    `SAW_TOTAL_CNT` INT NOT NULL DEFAULT 0,
                    `ARM_STD_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `ARM_DVER_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `KOPYTA_VAL` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `ZAMKI_CNT` INT NOT NULL DEFAULT 0,
                    `DRENAZH_CNT` INT NOT NULL DEFAULT 0,
                    `RUCHKA_OKN_CNT` INT NOT NULL DEFAULT 0,
                    `NAZHIM_CNT` INT NOT NULL DEFAULT 0,
                    `OFIS_RUCHKA_CNT` INT NOT NULL DEFAULT 0,
                    `WELD_CORNERS_CNT` INT NOT NULL DEFAULT 0,
                    `CLEAN_CORNERS_CNT` INT NOT NULL DEFAULT 0,
                    `STAGE1_DONE` TINYINT(1) NOT NULL DEFAULT 0,
                    `STAGE1_DATE` DATETIME DEFAULT NULL,
                    `STAGE1_IP` INT DEFAULT NULL,
                    `SUM_SAW` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_ARM` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_DREN` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_WELD` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_CLEAN` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_PREP_TOTAL` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    -- Цех 2: Импост / Подставочник / Резина / Покраска углов
                    `IMP_JOINTS_CNT` INT NOT NULL DEFAULT 0,
                    `IMP_ARM_STD_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `IMP_ARM_OTHER_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `POROG_POINTS_CNT` INT NOT NULL DEFAULT 0,
                    `BRUS_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `REZINA_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `PAINT_CORNERS_1S_CNT` INT NOT NULL DEFAULT 0,
                    `PAINT_CORNERS_2S_CNT` INT NOT NULL DEFAULT 0,
                    `STAGE2_DONE` TINYINT(1) NOT NULL DEFAULT 0,
                    `STAGE2_DATE` DATETIME DEFAULT NULL,
                    `STAGE2_IP` INT DEFAULT NULL,
                    `SUM_IMPOST` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_BRUS` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_REZINA` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_PAINT` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_IMP_TOTAL` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    -- Цех 3: Фурнитура (собранное изделие)
                    `FURN_KOMPL_CNT` INT NOT NULL DEFAULT 0,
                    `PETLI_DVER_CNT` INT NOT NULL DEFAULT 0,
                    `OTVETKA_ZAMOK_CNT` INT NOT NULL DEFAULT 0,
                    `SHTULP_POINTS_CNT` INT NOT NULL DEFAULT 0,
                    `STAGE3_DONE` TINYINT(1) NOT NULL DEFAULT 0,
                    `STAGE3_DATE` DATETIME DEFAULT NULL,
                    `STAGE3_IP` INT DEFAULT NULL,
                    `SUM_FURN_TOTAL` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    -- Цех 4: Штапиковка / ОТК (изделие в сборе)
                    `SP_LE25_CNT` INT NOT NULL DEFAULT 0,
                    `SP_GT25_CNT` INT NOT NULL DEFAULT 0,
                    `SENDVICH_PERIM_M` DECIMAL(10,3) NOT NULL DEFAULT 0.000,
                    `OTK_GLUHAR_CNT` INT NOT NULL DEFAULT 0,
                    `OTK_STV_CNT` INT NOT NULL DEFAULT 0,
                    `STAGE4_DONE` TINYINT(1) NOT NULL DEFAULT 0,
                    `STAGE4_DATE` DATETIME DEFAULT NULL,
                    `STAGE4_IP` INT DEFAULT NULL,
                    `SUM_SHTAP` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_OTK` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `SUM_GLAZE_TOTAL` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    -- Погрузка (изделие в сборе)
                    `LOAD_LE100_CNT` INT NOT NULL DEFAULT 0,
                    `LOAD_GT100_CNT` INT NOT NULL DEFAULT 0,
                    `STAGE5_DONE` TINYINT(1) NOT NULL DEFAULT 0,
                    `STAGE5_DATE` DATETIME DEFAULT NULL,
                    `STAGE5_IP` INT DEFAULT NULL,
                    `SUM_LOAD_TOTAL` DECIMAL(10,2) NOT NULL DEFAULT 0.00,
                    `UPDATED_AT` TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    UNIQUE KEY `uq_zp_izdel` (`ZAKNUM`, `KONNUM`, `NUMIZDELIE`, `RAMAID`, `ITEM_TYPE`, `OBJID`),
                    KEY `idx_zpi_zpnum` (`ZP_NUM`),
                    KEY `idx_zpi_zaknum` (`ZAKNUM`),
                    KEY `idx_zpi_dateship` (`DATE_SHIP`),
                    KEY `idx_zpi_datezay` (`DATE_ZAY`),
                    KEY `idx_zpi_stage1` (`STAGE1_DONE`, `STAGE1_DATE`),
                    KEY `idx_zpi_type` (`ITEM_TYPE`, `IS_COLORED`)
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)

            # Авто-миграция существующей таблицы ZP_IZDEL (если создана в v1.0)
            cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`ZP_IZDEL`")
            existing_cols = {r[0].upper() for r in cur.fetchall()}
            alter_defs = [
                ("ZP_NUM_2",             "VARCHAR(32) NOT NULL DEFAULT '' AFTER `ZP_NUM`"),
                ("ZP_NUM_3",             "VARCHAR(32) NOT NULL DEFAULT '' AFTER `ZP_NUM_2`"),
                ("ZP_NUM_4",             "VARCHAR(32) NOT NULL DEFAULT '' AFTER `ZP_NUM_3`"),
                ("ZP_NUM_5",             "VARCHAR(32) NOT NULL DEFAULT '' AFTER `ZP_NUM_4`"),
                ("IS_UNIT_ANCHOR",       "TINYINT(1) NOT NULL DEFAULT 0 AFTER `ITEM_LABEL`"),
                ("UNIT_LABEL",           "VARCHAR(64) NOT NULL DEFAULT '' AFTER `IS_UNIT_ANCHOR`"),
                ("UNIT_SASH_CNT",        "INT NOT NULL DEFAULT 0 AFTER `UNIT_LABEL`"),
                ("UNIT_VES_KG",          "DECIMAL(10,2) NOT NULL DEFAULT 0.00 AFTER `UNIT_SASH_CNT`"),
                ("LAM_SIDE",             "TINYINT(1) NOT NULL DEFAULT 0 AFTER `IS_COLORED`"),
                ("UNIT_DETALS_JSON",     "TEXT DEFAULT NULL AFTER `DETALS_JSON`"),
                ("IMP_JOINTS_CNT",       "INT NOT NULL DEFAULT 0"),
                ("IMP_ARM_STD_M",        "DECIMAL(10,3) NOT NULL DEFAULT 0.000"),
                ("IMP_ARM_OTHER_M",      "DECIMAL(10,3) NOT NULL DEFAULT 0.000"),
                ("POROG_POINTS_CNT",     "INT NOT NULL DEFAULT 0"),
                ("BRUS_M",               "DECIMAL(10,3) NOT NULL DEFAULT 0.000"),
                ("REZINA_M",             "DECIMAL(10,3) NOT NULL DEFAULT 0.000"),
                ("PAINT_CORNERS_1S_CNT", "INT NOT NULL DEFAULT 0"),
                ("PAINT_CORNERS_2S_CNT", "INT NOT NULL DEFAULT 0"),
                ("STAGE2_DONE",          "TINYINT(1) NOT NULL DEFAULT 0"),
                ("STAGE2_DATE",          "DATETIME DEFAULT NULL"),
                ("STAGE2_IP",            "INT DEFAULT NULL"),
                ("SUM_IMPOST",           "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("SUM_BRUS",             "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("SUM_REZINA",           "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("SUM_PAINT",            "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("SUM_IMP_TOTAL",        "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("FURN_KOMPL_CNT",       "INT NOT NULL DEFAULT 0"),
                ("PETLI_DVER_CNT",       "INT NOT NULL DEFAULT 0"),
                ("OTVETKA_ZAMOK_CNT",    "INT NOT NULL DEFAULT 0"),
                ("SHTULP_POINTS_CNT",    "INT NOT NULL DEFAULT 0"),
                ("STAGE3_DONE",          "TINYINT(1) NOT NULL DEFAULT 0"),
                ("STAGE3_DATE",          "DATETIME DEFAULT NULL"),
                ("STAGE3_IP",            "INT DEFAULT NULL"),
                ("SUM_FURN_TOTAL",       "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("SP_LE25_CNT",          "INT NOT NULL DEFAULT 0"),
                ("SP_GT25_CNT",          "INT NOT NULL DEFAULT 0"),
                ("SENDVICH_PERIM_M",     "DECIMAL(10,3) NOT NULL DEFAULT 0.000"),
                ("OTK_GLUHAR_CNT",       "INT NOT NULL DEFAULT 0"),
                ("OTK_STV_CNT",          "INT NOT NULL DEFAULT 0"),
                ("STAGE4_DONE",          "TINYINT(1) NOT NULL DEFAULT 0"),
                ("STAGE4_DATE",          "DATETIME DEFAULT NULL"),
                ("STAGE4_IP",            "INT DEFAULT NULL"),
                ("SUM_SHTAP",            "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("SUM_OTK",              "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("SUM_GLAZE_TOTAL",      "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
                ("LOAD_LE100_CNT",       "INT NOT NULL DEFAULT 0"),
                ("LOAD_GT100_CNT",       "INT NOT NULL DEFAULT 0"),
                ("STAGE5_DONE",          "TINYINT(1) NOT NULL DEFAULT 0"),
                ("STAGE5_DATE",          "DATETIME DEFAULT NULL"),
                ("STAGE5_IP",            "INT DEFAULT NULL"),
                ("SUM_LOAD_TOTAL",       "DECIMAL(10,2) NOT NULL DEFAULT 0.00"),
            ]
            for cname, cdef in alter_defs:
                if cname not in existing_cols:
                    cur.execute(f"ALTER TABLE `{SRC_DB}`.`ZP_IZDEL` ADD COLUMN `{cname}` {cdef}")

            conn.commit()
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= CRUD РАСЦЕНОК И НАСТРОЙКИ ПК ФИКСАЦИИ =================
def load_zp_rates(conn=None):
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        ensure_zp_izdel_tables(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`ZP_RATES` ORDER BY `sort_order` ASC, `id` ASC")
            return {r['rate_code']: r for r in cur.fetchall()}
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def save_zp_rates_batch(rate_updates):
    if not rate_updates:
        return 0
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        params = [
            (
                round(ze._to_float(item.get('rate_rub'), 0.0), 2),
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
                UPDATE `{SRC_DB}`.`ZP_RATES`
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


def load_stage_cfg(conn=None):
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        ensure_zp_izdel_tables(conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`ZP_STAGE_CFG` ORDER BY `stage_code` ASC")
            return {r['stage_code']: r for r in cur.fetchall()}
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def save_stage_cfg(stage_code, workplace_ip, workplace_name=''):
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        ip_val = int(workplace_ip) if (workplace_ip not in (None, '', 0, '0')) else None
        with conn.cursor() as cur:
            cur.execute(
                f"""
                UPDATE `{SRC_DB}`.`ZP_STAGE_CFG`
                SET `workplace_ip` = %s, `workplace_name` = %s
                WHERE `stage_code` = %s
                """,
                (ip_val, clean_str(workplace_name)[:120], clean_str(stage_code)),
            )
            conn.commit()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_workshop_workplaces():
    conn = None
    try:
        conn = connect_db(DST_DB)
        with conn.cursor(buffered=True) as cur:
            cur.execute(f"SELECT `IP`, `NAME` FROM `{DST_DB}`.`WORKPLACE` ORDER BY `IP` ASC")
            return [(int(r[0]), clean_str(r[1])) for r in cur.fetchall() if r[0] is not None]
    except Exception:
        return []
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ (ЛАМИНАЦИЯ, СТАНДАРТ ИМПОСТА, ВЕС СП) =================
def normalize_art_code(art_str):
    """Нормализует артикул: верхний регистр, удаление пробелов, кириллица Р -> латиница R."""
    s = re.sub(r'\s+', '', clean_str(art_str)).upper()
    return s.replace('Р', 'R').replace('С', 'C').replace('А', 'A')


def is_std_impost_arming(matart, matname=''):
    art_n = normalize_art_code(matart)
    if art_n in IMP_ARM_STD_ARTICLES:
        return True
    name_n = normalize_art_code(matname)
    return any(code in name_n for code in IMP_ARM_STD_ARTICLES)


def classify_lamination_sides(matcolor, b4_color='', b1_color=''):
    """
    Определяет тип ламинации цветного профиля для покраски углов (с приоритетом собственного MATCOLOR детали):
      0 — Белый (# белый) -> покраска не требуется
      1 — Односторонняя ламинация (наружная или внутренняя: 'нар', 'вн', '1 ст', '/бел', 'бел/')
      2 — Двухсторонняя ламинация (в массе, 2 ст., на кор/сер основе, два цвета через '/')
    """
    primary = clean_str(matcolor) or clean_str(b4_color) or clean_str(b1_color)
    if not primary or ze.is_exact_white_color(primary):
        return 0

    re_2s = re.compile(r'(?:2\s*-?\s*ст|двухст|двуст|в\s+масс|на\s+кор|на\s+сер|на\s+темн|2\s*сторо)', re.IGNORECASE)
    re_1s = re.compile(r'(?:1\s*-?\s*ст|одност|(?<![а-яё])нар(?:\.|[^а-яё]|$)|(?<![а-яё])вн(?:\.|утр|[^а-яё]|$)|/\s*#?\s*бел|бел[а-яё]*\s*/)', re.IGNORECASE)

    for src_txt in (clean_str(matcolor), clean_str(b4_color), clean_str(b1_color)):
        if not src_txt:
            continue
        low = src_txt.lower()
        if re_2s.search(low):
            return 2
        if re_1s.search(low):
            return 1
        if '/' in src_txt:
            parts = [p.strip().lower() for p in src_txt.split('/') if p.strip()]
            if len(parts) >= 2:
                return 1 if any('бел' in p for p in parts) else 2

    # По умолчанию для цветного профиля без указания "нар/вн" считаем 2-сторонней
    return 2


def lamination_label(lam_side):
    v = int(lam_side or 0)
    if v == 1:
        return "1-ст (нар/вн)"
    if v == 2:
        return "2-ст ламин."
    return "Белый"


def estimate_sp_unit_weight_kg(spname, l_mm, h_mm, area_m2, glass_formulas_map=None, base6_ves_per_unit=0.0):
    """
    Определяет вес ОДНОГО стеклопакета (кг):
      1) Если в BASE6 есть поле VES > 0 — использует его;
      2) Иначе считает точную сумму толщин стёкол из GLASS_FORMULAS или формулы SPNAME:
         вес = area_m2 * (сумма_толщин_мм) * 2.5 кг/(м²·мм).
    """
    if base6_ves_per_unit and base6_ves_per_unit > 0.1:
        return float(base6_ves_per_unit)

    eff_area = float(area_m2 or 0.0)
    if eff_area <= 0.0 and l_mm > 0 and h_mm > 0:
        eff_area = (l_mm * h_mm) / 1_000_000.0
    if eff_area <= 0.0:
        return 0.0

    total_glass_mm = 0.0
    if glass_formulas_map:
        layers = (
            glass_formulas_map.get(clean_str(spname))
            or glass_formulas_map.get(ze._norm_spaces(spname))
            or glass_formulas_map.get(ze._norm_spname_key(spname))
        )
        if layers:
            for g in layers:
                gn = ze._norm_glass_token(g)
                if gn in ze.EMPTY_GLASS_TOKENS:
                    continue
                m = re.match(r'^(\d+(?:[.,]\d+)?)', gn)
                if m:
                    val = float(m.group(1).replace(',', '.'))
                    if val > 0:
                        total_glass_mm += val

    if total_glass_mm <= 0.0:
        # Парсим формулу в скобках, например (4-16-4) или (6солар-10-4-10-4i)
        s = clean_str(spname)
        m_par = re.search(r'\(([^()]+)\)', s)
        core = m_par.group(1) if m_par else s
        tokens = [t.strip() for t in re.split(r'\s*-\s*', core) if t.strip()]
        if len(tokens) in (3, 5, 7):
            for glass_tok in tokens[0::2]:
                m_th = re.match(r'^(\d+(?:[.,]\d+)?)', glass_tok)
                if m_th:
                    total_glass_mm += float(m_th.group(1).replace(',', '.'))
        else:
            # Оценка по камерности
            kind, _ = ze._classify_base6_infill(spname)
            total_glass_mm = 12.0 if kind == '2k' else (4.0 if kind == 'st' else 8.0)

    return round(eff_area * total_glass_mm * GLASS_KG_PER_M2_MM, 2)


# ================= РАСЧЁТ СУММ ПО РАСЦЕНКАМ ДЛЯ ВСЕХ 5 ЭТАПОВ =================
def _rate_val(rates_map, code):
    r = rates_map.get(code)
    if not r or not int(r.get('is_active', 1)):
        return 0.0
    return ze._to_float(r.get('rate_rub'), 0.0)


def compute_all_workshop_sums(row, rates_map):
    """Вычисляет рублёвые суммы по всем 5 этапам (Цех 1..4 + Погрузка) для строки ZP_IZDEL."""
    is_col = bool(int(row.get('IS_COLORED') or 0))
    is_stv = (clean_str(row.get('ITEM_TYPE')).upper() == 'STVORKA')
    csuf = 'C' if is_col else 'W'
    item_tag = 'STV' if is_stv else 'RAMA'

    # --- Цех 1: Подготовка ---
    sum_saw = (
        ze._to_float(row.get('SAW_RAMA_CNT'), 0.0) * _rate_val(rates_map, f'SAW_RAMA_{csuf}')
        + ze._to_float(row.get('SAW_STV_CNT'), 0.0) * _rate_val(rates_map, f'SAW_STV_{csuf}')
        + ze._to_float(row.get('SAW_IMP_CNT'), 0.0) * _rate_val(rates_map, f'SAW_IMP_{csuf}')
    )
    sum_arm = (
        ze._to_float(row.get('ARM_STD_M'), 0.0) * _rate_val(rates_map, f'ARM_STD_{item_tag}')
        + ze._to_float(row.get('ARM_DVER_M'), 0.0) * _rate_val(rates_map, f'ARM_DVER_{item_tag}')
        + ze._to_float(row.get('KOPYTA_VAL'), 0.0) * _rate_val(rates_map, 'ARM_KOPYTA')
        + ze._to_float(row.get('ZAMKI_CNT'), 0.0) * _rate_val(rates_map, 'ARM_ZAMOK')
    )
    sum_dren = (
        ze._to_float(row.get('DRENAZH_CNT'), 0.0) * _rate_val(rates_map, 'DREN_HOLE')
        + ze._to_float(row.get('RUCHKA_OKN_CNT'), 0.0) * _rate_val(rates_map, 'DREN_RUCHKA_OKN')
        + ze._to_float(row.get('NAZHIM_CNT'), 0.0) * _rate_val(rates_map, 'DREN_NAZHIM')
        + ze._to_float(row.get('OFIS_RUCHKA_CNT'), 0.0) * _rate_val(rates_map, 'DREN_OFIS')
    )
    sum_weld = ze._to_float(row.get('WELD_CORNERS_CNT'), 0.0) * _rate_val(rates_map, f'WELD_{item_tag}_{csuf}')
    sum_clean = ze._to_float(row.get('CLEAN_CORNERS_CNT'), 0.0) * _rate_val(rates_map, f'CLEAN_{item_tag}_{csuf}')

    sum_saw, sum_arm, sum_dren, sum_weld, sum_clean = (
        round(sum_saw, 2), round(sum_arm, 2), round(sum_dren, 2), round(sum_weld, 2), round(sum_clean, 2)
    )
    sum_prep_total = round(sum_saw + sum_arm + sum_dren + sum_weld + sum_clean, 2)

    # --- Цех 2: Импост / Подставочник / Резина / Покраска углов ---
    sum_impost = (
        ze._to_float(row.get('IMP_JOINTS_CNT'), 0.0) * _rate_val(rates_map, 'IMP_JOINT')
        + ze._to_float(row.get('IMP_ARM_STD_M'), 0.0) * _rate_val(rates_map, 'IMP_ARM_STD')
        + ze._to_float(row.get('IMP_ARM_OTHER_M'), 0.0) * _rate_val(rates_map, 'IMP_ARM_OTHER')
        + ze._to_float(row.get('POROG_POINTS_CNT'), 0.0) * _rate_val(rates_map, 'IMP_POROG')
    )
    sum_brus = ze._to_float(row.get('BRUS_M'), 0.0) * _rate_val(rates_map, 'PODSTAV_M')
    sum_rezina = ze._to_float(row.get('REZINA_M'), 0.0) * _rate_val(rates_map, f'REZINA_{item_tag}')
    sum_paint = (
        ze._to_float(row.get('PAINT_CORNERS_1S_CNT'), 0.0) * _rate_val(rates_map, f'PAINT_{item_tag}_1S')
        + ze._to_float(row.get('PAINT_CORNERS_2S_CNT'), 0.0) * _rate_val(rates_map, f'PAINT_{item_tag}_2S')
    )
    sum_impost, sum_brus, sum_rezina, sum_paint = (
        round(sum_impost, 2), round(sum_brus, 2), round(sum_rezina, 2), round(sum_paint, 2)
    )
    sum_imp_total = round(sum_impost + sum_brus + sum_rezina + sum_paint, 2)

    # --- Цех 3: Фурнитура (на якорной строке собранного изделия) ---
    sum_furn_total = round(
        ze._to_float(row.get('FURN_KOMPL_CNT'), 0.0) * _rate_val(rates_map, 'FURN_KOMPL')
        + ze._to_float(row.get('PETLI_DVER_CNT'), 0.0) * _rate_val(rates_map, 'FURN_PETLI_DVER')
        + ze._to_float(row.get('OTVETKA_ZAMOK_CNT'), 0.0) * _rate_val(rates_map, 'FURN_OTVETKA')
        + ze._to_float(row.get('SHTULP_POINTS_CNT'), 0.0) * _rate_val(rates_map, 'FURN_SHTULP'),
        2,
    )

    # --- Цех 4: Штапиковка / ОТК (на якорной строке собранного изделия) ---
    sum_shtap = round(
        ze._to_float(row.get('SP_LE25_CNT'), 0.0) * _rate_val(rates_map, 'GLAZE_SP_LE25')
        + ze._to_float(row.get('SP_GT25_CNT'), 0.0) * _rate_val(rates_map, 'GLAZE_SP_GT25')
        + ze._to_float(row.get('SENDVICH_PERIM_M'), 0.0) * _rate_val(rates_map, 'GLAZE_SENDVICH_M'),
        2,
    )
    sum_otk = round(
        ze._to_float(row.get('OTK_GLUHAR_CNT'), 0.0) * _rate_val(rates_map, 'OTK_GLUHAR')
        + ze._to_float(row.get('OTK_STV_CNT'), 0.0) * _rate_val(rates_map, 'OTK_STV'),
        2,
    )
    sum_glaze_total = round(sum_shtap + sum_otk, 2)

    # --- Погрузка (на якорной строке собранного изделия) ---
    sum_load_total = round(
        ze._to_float(row.get('LOAD_LE100_CNT'), 0.0) * _rate_val(rates_map, 'LOAD_LE100')
        + ze._to_float(row.get('LOAD_GT100_CNT'), 0.0) * _rate_val(rates_map, 'LOAD_GT100'),
        2,
    )

    return {
        'SUM_SAW': sum_saw,
        'SUM_ARM': sum_arm,
        'SUM_DREN': sum_dren,
        'SUM_WELD': sum_weld,
        'SUM_CLEAN': sum_clean,
        'SUM_PREP_TOTAL': sum_prep_total,
        'SUM_IMPOST': sum_impost,
        'SUM_BRUS': sum_brus,
        'SUM_REZINA': sum_rezina,
        'SUM_PAINT': sum_paint,
        'SUM_IMP_TOTAL': sum_imp_total,
        'SUM_FURN_TOTAL': sum_furn_total,
        'SUM_SHTAP': sum_shtap,
        'SUM_OTK': sum_otk,
        'SUM_GLAZE_TOTAL': sum_glaze_total,
        'SUM_LOAD_TOTAL': sum_load_total,
    }


# Обратная совместимость имени
compute_prep_sums = compute_all_workshop_sums


def recompute_izdel_sums_in_db(include_numbered=False):
    """
    Пересчитывает рублёвые суммы в CCALC.ZP_IZDEL по актуальным расценкам CCALC.ZP_RATES.
    Если include_numbered=False, для каждого цеха не трогает строки, по которым уже присвоен ЗП № этого цеха.
    """
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        rates_map = load_zp_rates(conn)

        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`ZP_IZDEL`")
            rows = cur.fetchall()
            if not rows:
                return 0

            updates = []
            for r in rows:
                s = compute_all_workshop_sums(r, rates_map)
                has1 = bool(clean_str(r.get('ZP_NUM')))
                has2 = bool(clean_str(r.get('ZP_NUM_2')))
                has3 = bool(clean_str(r.get('ZP_NUM_3')))
                has4 = bool(clean_str(r.get('ZP_NUM_4')))
                has5 = bool(clean_str(r.get('ZP_NUM_5')))

                if not include_numbered and has1 and has2 and has3 and has4 and has5:
                    continue

                updates.append((
                    r['SUM_SAW'] if (has1 and not include_numbered) else s['SUM_SAW'],
                    r['SUM_ARM'] if (has1 and not include_numbered) else s['SUM_ARM'],
                    r['SUM_DREN'] if (has1 and not include_numbered) else s['SUM_DREN'],
                    r['SUM_WELD'] if (has1 and not include_numbered) else s['SUM_WELD'],
                    r['SUM_CLEAN'] if (has1 and not include_numbered) else s['SUM_CLEAN'],
                    r['SUM_PREP_TOTAL'] if (has1 and not include_numbered) else s['SUM_PREP_TOTAL'],
                    r['SUM_IMPOST'] if (has2 and not include_numbered) else s['SUM_IMPOST'],
                    r['SUM_BRUS'] if (has2 and not include_numbered) else s['SUM_BRUS'],
                    r['SUM_REZINA'] if (has2 and not include_numbered) else s['SUM_REZINA'],
                    r['SUM_PAINT'] if (has2 and not include_numbered) else s['SUM_PAINT'],
                    r['SUM_IMP_TOTAL'] if (has2 and not include_numbered) else s['SUM_IMP_TOTAL'],
                    r['SUM_FURN_TOTAL'] if (has3 and not include_numbered) else s['SUM_FURN_TOTAL'],
                    r['SUM_SHTAP'] if (has4 and not include_numbered) else s['SUM_SHTAP'],
                    r['SUM_OTK'] if (has4 and not include_numbered) else s['SUM_OTK'],
                    r['SUM_GLAZE_TOTAL'] if (has4 and not include_numbered) else s['SUM_GLAZE_TOTAL'],
                    r['SUM_LOAD_TOTAL'] if (has5 and not include_numbered) else s['SUM_LOAD_TOTAL'],
                    int(r['id']),
                ))

            if updates:
                sql_u = f"""
                    UPDATE `{SRC_DB}`.`ZP_IZDEL`
                    SET `SUM_SAW` = %s, `SUM_ARM` = %s, `SUM_DREN` = %s,
                        `SUM_WELD` = %s, `SUM_CLEAN` = %s, `SUM_PREP_TOTAL` = %s,
                        `SUM_IMPOST` = %s, `SUM_BRUS` = %s, `SUM_REZINA` = %s,
                        `SUM_PAINT` = %s, `SUM_IMP_TOTAL` = %s,
                        `SUM_FURN_TOTAL` = %s,
                        `SUM_SHTAP` = %s, `SUM_OTK` = %s, `SUM_GLAZE_TOTAL` = %s,
                        `SUM_LOAD_TOTAL` = %s
                    WHERE `id` = %s
                """
                for i in range(0, len(updates), 300):
                    cur.executemany(sql_u, updates[i:i + 300])
                conn.commit()
            return len(updates)
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= ГЕОМЕТРИЧЕСКИЕ ПОМОЩНИКИ ДЛЯ УГЛОВ И ИМПОСТОВ =================
def _bar_endpoints(bar_row):
    pts = ze._parse_geometry_points(bar_row.get('GEOMETRYB'))
    if len(pts) >= 2:
        return pts[0], pts[-1]
    pts2 = ze._parse_geometry_points(bar_row.get('GEOMETRY'))
    if len(pts2) >= 2:
        return pts2[0], pts2[-1]
    return None, None


def _bar_bbox(bars):
    xs, ys = [], []
    for r in bars:
        pts = ze._parse_geometry_points(r.get('GEOMETRYB')) or ze._parse_geometry_points(r.get('GEOMETRY'))
        for x, y in pts:
            xs.append(x)
            ys.append(y)
    if not xs or not ys:
        return None
    return (min(xs), min(ys), max(xs), max(ys))


def _bar_midpoint(bar_row):
    pts = ze._parse_geometry_points(bar_row.get('GEOMETRYB')) or ze._parse_geometry_points(bar_row.get('GEOMETRY'))
    if not pts:
        return None
    return (sum(p[0] for p in pts) / len(pts), sum(p[1] for p in pts) / len(pts))


def count_welded_corners(pvc_bars, has_porog=False, tol_mm=18.0):
    """Точный подсчёт сварных углов ПВХ-контура (рамы или створки) БЕЗ углов с порогом."""
    n = len(pvc_bars)
    if n < 2:
        return 0

    endpoints_list = []
    valid_geom = True
    for b in pvc_bars:
        p1, p2 = _bar_endpoints(b)
        if p1 is None or p2 is None:
            valid_geom = False
            break
        endpoints_list.append((p1, p2))

    if valid_geom:
        joints = 0
        for i in range(n):
            a1, a2 = endpoints_list[i]
            for j in range(i + 1, n):
                b1, b2 = endpoints_list[j]
                d_min = min(
                    math.hypot(a1[0] - b1[0], a1[1] - b1[1]),
                    math.hypot(a1[0] - b2[0], a1[1] - b2[1]),
                    math.hypot(a2[0] - b1[0], a2[1] - b1[1]),
                    math.hypot(a2[0] - b2[0], a2[1] - b2[1]),
                )
                if d_min <= tol_mm:
                    joints += 1
        if joints > 0:
            return joints

    orients = {clean_str(b.get('ORIENT')).upper() for b in pvc_bars}
    open_bottom = has_porog or ({'Л', 'В', 'П'}.issubset(orients) and 'Н' not in orients)
    if open_bottom:
        return max(0, n - 1)
    return n if n >= 3 else max(0, n - 1)


def _distribute_int_qty(total_qty, target_items):
    q = int(round(ze._to_float(total_qty, 0.0)))
    n = len(target_items)
    if q <= 0 or n <= 0:
        return [0] * n
    base, rem = divmod(q, n)
    return [base + (1 if i < rem else 0) for i in range(n)]


def _distribute_float_by_weights(total_val, weights):
    if total_val <= 0.0 or not weights:
        return [0.0] * len(weights)
    w_sum = sum(max(0.0, float(w)) for w in weights)
    if w_sum <= 1e-9:
        per = total_val / len(weights)
        return [per] * len(weights)
    return [total_val * (max(0.0, float(w)) / w_sum) for w in weights]


# ================= РАСЧЁТ РЕЗИНЫ ПО GEOMETRY (BASE7) И ДРЕНАЖЕЙ ПО ПРАВИЛАМ CNC =================
_RU_ORIENT_TO_EN = {'В': 'T', 'Н': 'B', 'Л': 'L', 'П': 'R', 'V': 'V', 'H': 'H'}
_SHPROS_TOKENS = ('шпрос', 'шпр ', 'шпр.', 'shpros', 'раскладк', 'фальш')


def _is_shpros_name(matname) -> bool:
    """Шпрос / декоративная раскладка учитывается в СП и НЕ является импостом ПВХ."""
    m = clean_str(matname).lower()
    return any(tok in m for tok in _SHPROS_TOKENS)


def _is_shpros_row(row) -> bool:
    """Надёжное определение шпроса по RAZDEL='остекление', MATNAME и MATART."""
    if clean_str(row.get('RAZDEL')).lower() == 'остекление':
        return True
    if _is_shpros_name(row.get('MATNAME')):
        return True
    art_low = clean_str(row.get('MATART')).lower()
    return ('шпр' in art_low) or ('shpr' in art_low)


def _calc_bar_trapezoid_bases_mm(bar_row):
    """
    Извлекает длины оснований трапеции (верхнее/короткое, нижнее/длинное) в мм из BASE7.GEOMETRY:
      - для 4-угольника (трапеции/прямоугольника): находит пару параллельных оснований и возвращает (min, max);
      - для многоточечной дуги (>4 точек): использует длину наружной дуги (GEOMETRYB) и длину внутренней дуги;
      - при отсутствии GEOMETRY возвращает (LENGTH, LENGTH).
    """
    fallback_len = ze._to_float(bar_row.get('LENGTH'), 0.0)
    poly = ze._parse_geometry_points(bar_row.get('GEOMETRY'))

    def _dist(p1, p2):
        return math.hypot(p2[0] - p1[0], p2[1] - p1[1])

    if len(poly) == 4:
        e0 = _dist(poly[0], poly[1])
        e1 = _dist(poly[1], poly[2])
        e2 = _dist(poly[2], poly[3])
        e3 = _dist(poly[3], poly[0])

        def _is_parallel(a, b, c, d):
            vx1, vy1 = b[0] - a[0], b[1] - a[1]
            vx2, vy2 = d[0] - c[0], d[1] - c[1]
            l1, l2 = math.hypot(vx1, vy1), math.hypot(vx2, vy2)
            if l1 < 1e-6 or l2 < 1e-6:
                return False
            return (abs(vx1 * vy2 - vy1 * vx2) / (l1 * l2)) < 0.08

        p02 = _is_parallel(poly[0], poly[1], poly[2], poly[3])
        p13 = _is_parallel(poly[1], poly[2], poly[3], poly[0])
        if p02 and not p13:
            return min(e0, e2), max(e0, e2)
        if p13 and not p02:
            return min(e1, e3), max(e1, e3)
        if (e0 + e2) >= (e1 + e3):
            return min(e0, e2), max(e0, e2)
        return min(e1, e3), max(e1, e3)

    if len(poly) > 4:
        n = len(poly)
        edge_lens = [_dist(poly[i], poly[(i + 1) % n]) for i in range(n)]
        perim = sum(edge_lens)
        base_pts = ze._parse_geometry_points(bar_row.get('GEOMETRYB'))
        l_out = (
            sum(_dist(base_pts[i], base_pts[i + 1]) for i in range(len(base_pts) - 1))
            if len(base_pts) >= 2 else fallback_len
        )
        if l_out <= 0.0:
            l_out = fallback_len
        # Оценка внутренней дуги: вычитаем наружную дугу и 2 торца профиля
        end_bevels = sorted(edge_lens)[:2] if len(edge_lens) >= 4 else [56.6, 56.6]
        l_in = max(0.0, perim - l_out - sum(end_bevels))
        if l_in <= 0.0 or l_in > l_out * 1.15:
            l_in = l_out
        return min(l_in, l_out), max(l_in, l_out)

    return fallback_len, fallback_len


def _calc_item_rezina_m(item_type, pvc_bars, imp_bars):
    """
    Подсчёт резины (м.п.) по геометрии BASE7 для каждого куска:
      • Рама (pvc_bars, без порога): трапеция — берём только верхнее (меньшее/внутреннее) основание;
      • Створка (pvc_bars): трапеция — берём верхнее и нижнее основания (short + long);
      • Импост (imp_bars): двойная длина (2 * LENGTH, либо short + long из GEOMETRY).
    """
    total_mm = 0.0
    for b in (pvc_bars or ()):
        b_short, b_long = _calc_bar_trapezoid_bases_mm(b)
        if item_type == 'STVORKA':
            total_mm += (b_short + b_long)
        else:
            total_mm += b_short

    for b in (imp_bars or ()):
        l_mm = ze._to_float(b.get('LENGTH'), 0.0)
        if l_mm > 0.0:
            total_mm += 2.0 * l_mm
        else:
            b_short, b_long = _calc_bar_trapezoid_bases_mm(b)
            total_mm += (b_short + b_long)

    return total_mm / 1000.0


def _resolve_bar_cnc_location(bar_row, ptype):
    """Определяет ориентацию профиля (T/B/L/R/H/V) по правилам cnc_engine.py."""
    orient_ru = clean_str(bar_row.get('ORIENT')).upper()
    orient2 = clean_str(bar_row.get('ORIENT2')).upper()
    code_det = clean_str(bar_row.get('CODE_DETAL'))
    if not orient_ru and code_det:
        last_tok = code_det.split()[-1].upper()
        if last_tok in ('В', 'Н', 'Л', 'П'):
            orient_ru = last_tok
    if ptype in (1, 2):
        loc_map = getattr(_cnc_mod, 'RU_ORIENT_TO_EN', _RU_ORIENT_TO_EN)
        return loc_map.get(orient_ru, 'L' if orient2 == 'V' else 'T')
    if orient2 in ('H', 'V'):
        return orient2
    p1, p2 = _bar_endpoints(bar_row)
    if p1 is not None and p2 is not None:
        return 'H' if abs(p2[0] - p1[0]) >= abs(p2[1] - p1[1]) else 'V'
    return 'V'


def _count_cnc_drainage_for_bar(bar_row, note_dn=False):
    """
    Подсчитывает количество дренажных и вентиляционных отверстий на одном профиле
    строго по правилам cnc_engine.py (W0201, W1801, W1101, W1601):
      • Рама (сторона B / низ):   W1101 (фальц 45°) + W0201/W1801 (наружу)
      • Створка (стороны T и B):  W0201 (наружу) + W1601 (фальц створки 45°)
      • Импост горизонтальный H:  W1101 (фальц 45°) + W1801 (наружу)
      • Импост вертикальный V:    W0201 (наружу)
    Пороги и штульпы дренажных отверстий не имеют.
    """
    ptype = int(bar_row.get('PROFILTYPE') or 0)
    if ptype not in (1, 2, 3):
        return 0
    m_low = clean_str(bar_row.get('MATNAME')).lower()
    if (
        'порог' in m_low
        or 'штульп' in m_low
        or 'shtulp' in m_low
        or 'уплотн' in m_low
        or _is_shpros_row(bar_row)
    ):
        return 0

    l_mm = ze._to_float(bar_row.get('LENGTH'), 0.0)
    l_10 = int(round(l_mm * 10.0))
    if l_10 <= 0:
        return 0

    loc = _resolve_bar_cnc_location(bar_row, ptype)
    w0301_pos = []
    for w in (bar_row.get('w0301_list') or ()):
        p_val = None
        if isinstance(w, dict):
            if w.get('pos_mm') is not None:
                p_val = int(round(float(w['pos_mm']) * 10.0))
            elif w.get('sob_code'):
                mw = re.match(r'W0301/00/(\d+)/', str(w['sob_code']))
                if mw:
                    p_val = int(mw.group(1))
        if p_val is not None and 0 < p_val < l_10:
            w0301_pos.append(p_val)

    if _cnc_mod is not None:
        fn_0201_r = _cnc_mod.compute_w0201_rama
        fn_0201_s = _cnc_mod.compute_w0201_stvorka
        fn_0201_i = _cnc_mod.compute_w0201_impost
        fn_1101 = _cnc_mod.compute_w1101_positions
        fn_1601 = _cnc_mod.compute_w1601_positions
    else:
        # Автономный резерв, полностью идентичный cnc_engine.py (v5.8)
        def fn_0201_r(L, w0301):
            if L < 3800:
                return []
            pos = [1900, L - 1900]
            if w0301:
                sw = sorted(w0301)
                pos.extend(sw)
                for i in range(len(sw) - 1):
                    if sw[i + 1] - sw[i] > 11000:
                        pos.append((sw[i] + sw[i + 1]) // 2)
            else:
                if L > 22000:
                    sp = L - 3800
                    pos.extend([1900 + sp // 3, 1900 + 2 * sp // 3])
                elif L > 11000:
                    pos.append(L // 2)
            return sorted(set(p for p in pos if 0 < p < L))

        def fn_0201_s(L):
            return [1950, L - 1950] if L >= 3900 else []

        def fn_0201_i(L):
            return [1850, L - 1850] if L >= 3700 else []

        def fn_1101(L, w0301):
            if L < 2200:
                return []
            pos = [1100, L - 1100]
            if w0301:
                for p in w0301:
                    pos.extend([p - 750, p + 750])
            else:
                if L > 22000:
                    sp = L - 2200
                    pos.extend([1100 + sp // 3, 1100 + 2 * sp // 3])
                elif L > 11000:
                    pos.append(L // 2)
            return sorted(set(p for p in pos if 0 < p < L))

        def fn_1601(L):
            if L < 2600:
                return []
            pos = [1300, L - 1300]
            if L > 11000:
                pos.append(L // 2)
            return sorted(set(pos))

    total = 0
    if ptype == 1:
        if loc == 'B':
            total += len([p for p in fn_1101(l_10, w0301_pos) if 0 < p < l_10])
            total += len([p for p in fn_0201_r(l_10, w0301_pos) if 0 < p < l_10])
    elif ptype == 2:
        if loc in ('T', 'B'):
            total += len([p for p in fn_0201_s(l_10) if 0 < p < l_10])
            total += len([p for p in fn_1601(l_10) if 0 < p < l_10])
    elif ptype == 3:
        if loc == 'H':
            total += len([p for p in fn_1101(l_10, w0301_pos) if 0 < p < l_10])
            total += len([p for p in fn_0201_i(l_10) if 0 < p < l_10])
        elif loc == 'V':
            total += len([p for p in fn_0201_i(l_10) if 0 < p < l_10])
    return total


# ================= ОСНОВНОЙ РАСЧЁТ ИЗДЕЛИЙ (ЦЕХ 1..4 + ПОГРУЗКА) =================
def _compute_construction_izdels(zk, knum, date_ship, date_zay, b4, b1_color,
                                 b7_rows, b3_rows, b6_rows, b8_rows,
                                 glass_formulas_map, rules, rates_map):
    """
    Разбивает конструкцию (ZAKNUM, KONNUM) на отдельные физические изделия:
      • Цех 1 и Цех 2: каждая Рама (NUMIZDELIE, RAMAID) и каждая Створка (NUMIZDELIE, RAMAID, OBJID).
      • Цех 3, Цех 4 и Погрузка: на якорной строке каждого собранного изделия (IS_UNIT_ANCHOR=1).
    """
    konid = int(b4.get('KONID') or 0)
    for r in b7_rows:
        if not konid and r.get('KONID') not in (None, '', 0, '0'):
            konid = int(r['KONID'])
    if not konid:
        konid = int(knum)

    # 1. Дренажи и вент. отверстия через cutting_engine.enrich_parts_with_works
    prof_123 = [
        r for r in b7_rows
        if int(r.get('PROFILTYPE') or 0) in (1, 2, 3)
        and 'уплотн' not in clean_str(r.get('MATNAME')).lower()
    ]
    if enrich_parts_with_works is not None and prof_123:
        try:
            enrich_parts_with_works(prof_123)
        except Exception:
            pass

    b8_door_codes = set()
    for b8 in (b8_rows or []):
        cd = clean_str(b8.get('CODE_DETAL'))
        if cd and 'двер' in ze._norm_spaces(b8.get('NAME')):
            b8_door_codes.add(cd)

    r_door_sash = rules.get('DOOR_SASH')
    r_arm_dver = rules.get('ARM_DVER_M')

    # 2. Группируем профили BASE7: Рамы, Створки, Импосты, Штульпы, Пороги, Армирование
    #    Для точной привязки армирования по (KONID, NUMIZDELIE, RAMAID, OBJID, ELEMID - 1)
    #    индексируем все родительские профили (PROFILTYPE 1/2/3).
    ramas = {}        # (izd, rid) -> dict
    stvs = {}         # (izd, rid, oid) -> dict
    imposts = []      # (izd, rid, oid, bar_row)
    shtulps = []      # (izd, rid, bar_row)
    arm_rows = []     # (konid_row, izd, rid, oid, elemid, matart, matname, is_dver, length_m)
    profile_by_kon_elem = {}  # (konid_row, izd, rid, oid, elemid) -> (kind, key)
    profile_by_elem = {}      # (izd, rid, oid, elemid) -> (kind, key)
    impost_obj_keys = set()   # (izd, rid, oid) импостов (резерв при отсутствии ELEMID)

    for r in b7_rows:
        ptype = int(r.get('PROFILTYPE') or 0)
        mname = clean_str(r.get('MATNAME'))
        matart = clean_str(r.get('MATART'))
        m_low = mname.lower()
        if 'уплотн' in m_low:
            continue

        konid_row = int(r.get('KONID') or 0) or konid
        izd = int(r.get('NUMIZDELIE') or 1)
        rid = int(r.get('RAMAID') or 0)
        oid = int(r.get('OBJID') or 0)
        elemid = int(r.get('ELEMID') or 0)
        length_m = ze._to_float(r.get('LENGTH'), 0.0) / 1000.0
        bc = clean_str(r.get('BARCODE'))

        if ptype == 0:
            if 'арм' in m_low and 'саморез' not in m_low and 'винт' not in m_low:
                is_dv = ze._rule_matches(r_arm_dver, mname, normalizer=ze._norm_dim_text)
                arm_rows.append((konid_row, izd, rid, oid, elemid, matart, mname, is_dv, length_m))
            continue

        if ptype == 1:
            rec_r = ramas.setdefault((izd, rid), {
                'pvc_bars': [], 'porog_bars': [], 'imp_bars': [], 'shtulp_bars': [],
                'arm_std_m': 0.0, 'arm_dver_m': 0.0,
                'imp_arm_std_m': 0.0, 'imp_arm_other_m': 0.0,
                'barcodes': set(),
            })
            if 'порог' in m_low:
                rec_r['porog_bars'].append(r)
            else:
                rec_r['pvc_bars'].append(r)
                if elemid > 0:
                    profile_by_kon_elem[(konid_row, izd, rid, oid, elemid)] = ('RAMA', (izd, rid))
                    profile_by_elem[(izd, rid, oid, elemid)] = ('RAMA', (izd, rid))
            if bc:
                rec_r['barcodes'].add(bc)

        elif ptype == 2:
            rec_s = stvs.setdefault((izd, rid, oid), {
                'bars': [], 'imp_bars': [],
                'arm_std_m': 0.0, 'arm_dver_m': 0.0,
                'imp_arm_std_m': 0.0, 'imp_arm_other_m': 0.0,
                'is_door': False, 'has_ruchka': False, 'has_zamok': False,
                'barcodes': set(),
            })
            rec_s['bars'].append(r)
            if elemid > 0:
                profile_by_kon_elem[(konid_row, izd, rid, oid, elemid)] = ('STV', (izd, rid, oid))
                profile_by_elem[(izd, rid, oid, elemid)] = ('STV', (izd, rid, oid))
            if bc:
                rec_s['barcodes'].add(bc)
            cd_base = clean_str(r.get('CODE_DETAL')).split()[0] if clean_str(r.get('CODE_DETAL')) else ''
            if ze._rule_matches(r_door_sash, mname) or (cd_base and cd_base in b8_door_codes):
                rec_s['is_door'] = True
            if is_non_zero_flag(r.get('RUCHKA')):
                rec_s['has_ruchka'] = True
            if is_non_zero_flag(r.get('ZAMOK')):
                rec_s['has_zamok'] = True

        elif ptype == 3:
            if _is_shpros_row(r):
                # Шпрос учитывается в СП и не является импостным соединением / распилом / резиной ПВХ
                continue
            if 'порог' in m_low:
                rec_r = ramas.setdefault((izd, rid), {
                    'pvc_bars': [], 'porog_bars': [], 'imp_bars': [], 'shtulp_bars': [],
                    'arm_std_m': 0.0, 'arm_dver_m': 0.0,
                    'imp_arm_std_m': 0.0, 'imp_arm_other_m': 0.0,
                    'barcodes': set(),
                })
                rec_r['porog_bars'].append(r)
                if bc:
                    rec_r['barcodes'].add(bc)
            elif 'штульп' in m_low or 'shtulp' in m_low:
                shtulps.append((izd, rid, r))
                if elemid > 0:
                    profile_by_kon_elem[(konid_row, izd, rid, oid, elemid)] = ('SHTULP', (izd, rid))
                    profile_by_elem[(izd, rid, oid, elemid)] = ('SHTULP', (izd, rid))
            else:
                imposts.append((izd, rid, oid, r))
                impost_obj_keys.add((izd, rid, oid))
                if elemid > 0:
                    profile_by_kon_elem[(konid_row, izd, rid, oid, elemid)] = ('IMP', (izd, rid, oid))
                    profile_by_elem[(izd, rid, oid, elemid)] = ('IMP', (izd, rid, oid))

    # 3. Распределяем импосты (в створку или в раму) и запоминаем принадлежность каждого импоста
    stv_bboxes = {skey: _bar_bbox(sdata['bars']) for skey, sdata in stvs.items()}
    impost_owner_by_obj = {}  # (izd, rid, oid) -> ('STV', skey) or ('RAMA', rkey)

    for izd, rid, oid, imp_row in imposts:
        mid = _bar_midpoint(imp_row)
        assigned_stv = None
        if mid is not None:
            for (s_izd, s_rid, s_oid), bbox in stv_bboxes.items():
                if s_izd == izd and s_rid == rid and bbox is not None:
                    if (bbox[0] + 10.0) <= mid[0] <= (bbox[2] - 10.0) and (bbox[1] + 10.0) <= mid[1] <= (bbox[3] - 10.0):
                        assigned_stv = (s_izd, s_rid, s_oid)
                        break
        bc = clean_str(imp_row.get('BARCODE'))
        if assigned_stv is not None:
            stvs[assigned_stv]['imp_bars'].append(imp_row)
            if bc:
                stvs[assigned_stv]['barcodes'].add(bc)
            impost_owner_by_obj[(izd, rid, oid)] = ('STV', assigned_stv)
        elif (izd, rid) in ramas:
            ramas[(izd, rid)]['imp_bars'].append(imp_row)
            if bc:
                ramas[(izd, rid)]['barcodes'].add(bc)
            impost_owner_by_obj[(izd, rid, oid)] = ('RAMA', (izd, rid))
        else:
            same_r = [k for k in ramas.keys() if k[0] == izd]
            if same_r:
                ramas[same_r[0]]['imp_bars'].append(imp_row)
                impost_owner_by_obj[(izd, rid, oid)] = ('RAMA', same_r[0])
            else:
                same_s = [k for k in stvs.keys() if k[0] == izd]
                if same_s:
                    stvs[same_s[0]]['imp_bars'].append(imp_row)
                    impost_owner_by_obj[(izd, rid, oid)] = ('STV', same_s[0])

    # Штульпы привязываем к раме (и собранному изделию)
    shtulp_by_unit = {}  # (izd, rid) -> count
    shtulp_barcodes_by_unit = {}
    for izd, rid, sh_row in shtulps:
        bc = clean_str(sh_row.get('BARCODE'))
        target_u = (izd, rid)
        if target_u not in ramas:
            same_r = [k for k in ramas.keys() if k[0] == izd]
            if same_r:
                target_u = same_r[0]
        shtulp_by_unit[target_u] = shtulp_by_unit.get(target_u, 0) + 1
        if bc:
            shtulp_barcodes_by_unit.setdefault(target_u, set()).add(bc)

    # 4. Распределяем армирование BASE7 (PROFILTYPE=0) строго по (KONID, NUMIZDELIE, RAMAID, OBJID, ELEMID - 1):
    #    • родитель Рама (PROFILTYPE=1)   -> Цех 1 (arm_std_m / arm_dver_m этой рамы);
    #    • родитель Створка (PROFILTYPE=2)-> Цех 1 (arm_std_m / arm_dver_m этой створки);
    #    • родитель Импост (PROFILTYPE=3) -> Цех 2 (imp_arm_std_m / imp_arm_other_m владельца импоста);
    #    • армирование соединителей/доборок (RAMAID=0 / родитель не в 1..3) НЕ приписывается рамам и импостам.
    has_b7_arm = False
    has_b7_imp_arm = False

    for konid_row, izd, rid, oid, elemid, matart, mname, is_dv, length_m in arm_rows:
        parent = None
        if elemid > 0:
            parent = (
                profile_by_kon_elem.get((konid_row, izd, rid, oid, elemid - 1))
                or profile_by_elem.get((izd, rid, oid, elemid - 1))
            )
            if parent is None:
                # Армирование не относится к раме/створке/импосту (например, соединитель/угловой профиль RAMAID=0)
                continue
        else:
            # Резерв только для устаревших записей без ELEMID (и строго при rid > 0)
            if rid <= 0:
                continue
            if (izd, rid, oid) in impost_obj_keys:
                parent = ('IMP', (izd, rid, oid))
            elif (izd, rid, oid) in stvs:
                parent = ('STV', (izd, rid, oid))
            elif (izd, rid) in ramas:
                parent = ('RAMA', (izd, rid))
            else:
                continue

        p_kind, p_key = parent
        if p_kind == 'IMP':
            has_b7_arm = True
            has_b7_imp_arm = True
            imp_key = 'imp_arm_std_m' if is_std_impost_arming(matart, mname) else 'imp_arm_other_m'
            owner = impost_owner_by_obj.get(p_key)
            if owner is not None:
                kind_o, key_o = owner
                (stvs if kind_o == 'STV' else ramas)[key_o][imp_key] += length_m
            elif (izd, rid) in ramas:
                ramas[(izd, rid)][imp_key] += length_m
        elif p_kind == 'STV':
            has_b7_arm = True
            field_key = 'arm_dver_m' if is_dv else 'arm_std_m'
            stvs[p_key][field_key] += length_m
        elif p_kind == 'RAMA':
            has_b7_arm = True
            field_key = 'arm_dver_m' if is_dv else 'arm_std_m'
            ramas[p_key][field_key] += length_m
        elif p_kind == 'SHTULP':
            has_b7_arm = True
            field_key = 'arm_dver_m' if is_dv else 'arm_std_m'
            if p_key in ramas:
                ramas[p_key][field_key] += length_m

    # 5. Читаем BASE3: резервное армирование, металл импоста, брус, резина, копыта, замки, ручки, петли дверные
    arm_std_b3 = arm_dver_b3 = imp_arm_std_b3 = imp_arm_other_b3 = 0.0
    brus_m_b3 = rezina_m_b3 = 0.0
    kopyta_raw = zamki_raw = ruchka_okn_raw = nazhim_raw = ofis_raw = petli_dver_raw = 0.0

    r_brus = rules.get('BRUS_M')
    r_rezina = rules.get('REZINA_M')
    r_kopyta = rules.get('KOPYTA_DVER_SHT')
    r_zamki = rules.get('ZAMKI_DVER_SHT')
    r_nazhim = rules.get('NAZHIM_SHT')
    r_ofis = rules.get('OFIS_RUCHKA_SHT')
    r_ruchka_okn = rules.get('RUCHKA_OKN_SHT')
    r_petli = rules.get('PETLI_DVER_SHT')

    for r3 in (b3_rows or []):
        matname = clean_str(r3.get('MATNAME'))
        matart = clean_str(r3.get('MATART'))
        razdel = ze._norm_spaces(r3.get('RAZDEL'))
        edizm = clean_str(r3.get('EDIZM'))
        m_low = ze._norm_spaces(matname)
        name_and_art = f"{matart} {matname}"

        qty = ze._to_float(r3.get('KOLVOCLEAR'), None)
        if qty is None:
            qty = ze._to_float(r3.get('KOLVO'), 0.0)
        if qty == 0.0:
            continue

        if ze._is_mp_edizm(edizm):
            if 'арм' in m_low and 'саморез' not in m_low and 'винт' not in m_low:
                if is_std_impost_arming(matart, matname):
                    imp_arm_std_b3 += qty
                elif 'имп' in m_low:
                    imp_arm_other_b3 += qty
                elif ze._rule_matches(r_arm_dver, matname, normalizer=ze._norm_dim_text):
                    arm_dver_b3 += qty
                else:
                    arm_std_b3 += qty

            if ze._rule_matches(r_brus, name_and_art):
                brus_m_b3 += qty

            if razdel == 'уплотнители' or ze._rule_matches(r_rezina, name_and_art):
                if not ze._match_any_token(name_and_art, (r_rezina or {}).get('exclude_text', 'шнур|м/с|моск|под брус|561013-005уп')):
                    rezina_m_b3 += qty

        if ze._is_sht_edizm(edizm):
            if ze._rule_matches(r_kopyta, name_and_art):
                kopyta_raw += qty
            if razdel == 'фурнитура' and ze._rule_matches(r_zamki, matname):
                zamki_raw += qty
            if ze._rule_matches(r_nazhim, matname):
                nazhim_raw += qty
            if ze._rule_matches(r_ofis, matname):
                ofis_raw += qty
            if ze._rule_matches(r_ruchka_okn, matname):
                ruchka_okn_raw += qty
            if ze._rule_matches(r_petli, matname):
                petli_dver_raw += qty

    # 6. Формируем строки изделий (Рамы и Створки)
    items_out = []
    b4_color = clean_str(b4.get('COLOR'))

    def _pick_color(bars_list):
        for b in bars_list:
            mc = clean_str(b.get('MATCOLOR'))
            if mc:
                return mc
        return b4_color or b1_color or ''

    note_dn = 'DN' in clean_str(b4.get('PRIMPROIZV'))

    def _count_cnc_dren(bars_list):
        return sum(_count_cnc_drainage_for_bar(b, note_dn=note_dn) for b in bars_list)

    def _bars_len_m(bars_list):
        return sum(ze._to_float(b.get('LENGTH'), 0.0) / 1000.0 for b in bars_list)

    def _bottom_bar_len_m(pvc_bars):
        bottoms = [ze._to_float(b.get('LENGTH'), 0.0) / 1000.0 for b in pvc_bars if clean_str(b.get('ORIENT')).upper() == 'Н']
        if bottoms:
            return sum(bottoms)
        horiz = [ze._to_float(b.get('LENGTH'), 0.0) / 1000.0 for b in pvc_bars if clean_str(b.get('ORIENT2')).upper() == 'H']
        if horiz:
            return min(horiz)
        return 0.0

    # 6a. Рамы
    for (izd, rid), rdata in sorted(ramas.items()):
        pvc_bars = rdata['pvc_bars']
        porog_bars = rdata['porog_bars']
        imp_bars = rdata['imp_bars']
        if not pvc_bars and not imp_bars:
            continue

        has_porog = bool(porog_bars)
        unit_sashes = [sd for (s_izd, s_rid, _), sd in stvs.items() if s_izd == izd and s_rid == rid]
        is_door_rama = has_porog or any(sd['is_door'] for sd in unit_sashes)

        col_val = _pick_color(pvc_bars or imp_bars)
        lam_side = classify_lamination_sides(col_val, b4_color, b1_color)
        is_col = 1 if lam_side > 0 else 0
        welded = count_welded_corners(pvc_bars, has_porog=has_porog)
        saw_rama = len(pvc_bars)
        saw_imp = len(imp_bars)
        dren_cnt = _count_cnc_dren(pvc_bars + imp_bars)
        rezina_m_geom = _calc_item_rezina_m('RAMA', pvc_bars, imp_bars)

        sash_n = len(unit_sashes)
        u_lbl = f"Рама {rid} ({sash_n} ств.)" if sash_n > 0 else f"Рама {rid} (глух.)"
        if rid <= 0:
            u_lbl = f"Изделие ({sash_n} ств.)" if sash_n > 0 else "Изделие (глух.)"

        row_dict = {
            'ZAKNUM': zk,
            'KONNUM': int(knum),
            'KONID': int(konid),
            'NUMIZDELIE': int(izd),
            'RAMAID': int(rid),
            'OBJID': 0,
            'ITEM_TYPE': 'RAMA',
            'ITEM_LABEL': f"Рама {rid}" if rid > 0 else "Рама",
            'IS_UNIT_ANCHOR': 1,
            'UNIT_LABEL': u_lbl,
            'UNIT_SASH_CNT': sash_n,
            'UNIT_VES_KG': 0.0,
            'IS_DOOR': 1 if is_door_rama else 0,
            'DATE_ZAY': date_zay,
            'DATE_SHIP': date_ship,
            'COLOR': col_val[:100],
            'IS_COLORED': is_col,
            'LAM_SIDE': lam_side,
            'DETALS_JSON': json.dumps(sorted(rdata['barcodes']), ensure_ascii=False),
            'UNIT_DETALS_JSON': '[]',
            # Цех 1
            'SAW_RAMA_CNT': saw_rama,
            'SAW_STV_CNT': 0,
            'SAW_IMP_CNT': saw_imp,
            'SAW_TOTAL_CNT': saw_rama + saw_imp,
            'ARM_STD_M': round(rdata['arm_std_m'], 3),
            'ARM_DVER_M': round(rdata['arm_dver_m'], 3),
            'KOPYTA_VAL': 0.0,
            'ZAMKI_CNT': 0,
            'DRENAZH_CNT': int(dren_cnt),
            'RUCHKA_OKN_CNT': 0,
            'NAZHIM_CNT': 0,
            'OFIS_RUCHKA_CNT': 0,
            'WELD_CORNERS_CNT': int(welded),
            'CLEAN_CORNERS_CNT': int(welded),
            # Цех 2
            'IMP_JOINTS_CNT': saw_imp * 2,
            'IMP_ARM_STD_M': round(rdata['imp_arm_std_m'], 3),
            'IMP_ARM_OTHER_M': round(rdata['imp_arm_other_m'], 3),
            'POROG_POINTS_CNT': len(porog_bars) * 2,
            'BRUS_M': 0.0,
            'REZINA_M': round(rezina_m_geom, 3),
            'PAINT_CORNERS_1S_CNT': int(welded) if lam_side == 1 else 0,
            'PAINT_CORNERS_2S_CNT': int(welded) if lam_side == 2 else 0,
            # Цех 3, 4, Погрузка (заполняются ниже для всех якорных строк)
            'FURN_KOMPL_CNT': sash_n,
            'PETLI_DVER_CNT': 0,
            'OTVETKA_ZAMOK_CNT': 0,
            'SHTULP_POINTS_CNT': shtulp_by_unit.get((izd, rid), 0) * 2,
            'SP_LE25_CNT': 0,
            'SP_GT25_CNT': 0,
            'SENDVICH_PERIM_M': 0.0,
            'OTK_GLUHAR_CNT': 0 if sash_n > 0 else 1,
            'OTK_STV_CNT': 1 if sash_n > 0 else 0,
            'LOAD_LE100_CNT': 0,
            'LOAD_GT100_CNT': 0,
            # Служебные поля
            '_prof_m': _bars_len_m(pvc_bars),
            '_imp_m': _bars_len_m(imp_bars),
            '_bottom_m': _bottom_bar_len_m(pvc_bars),
            '_has_porog': has_porog,
            '_area_m2': ze._calc_frame_geom_area_m2(pvc_bars + porog_bars),
            '_has_ruchka': False,
            '_has_zamok': False,
            '_barcodes_set': set(rdata['barcodes']),
        }
        items_out.append(row_dict)

    # 6b. Створки
    anchor_units = {(it['NUMIZDELIE'], it['RAMAID']) for it in items_out if it['IS_UNIT_ANCHOR']}
    for (izd, rid, oid), sdata in sorted(stvs.items()):
        s_bars = sdata['bars']
        imp_bars = sdata['imp_bars']
        if not s_bars:
            continue

        col_val = _pick_color(s_bars)
        lam_side = classify_lamination_sides(col_val, b4_color, b1_color)
        is_col = 1 if lam_side > 0 else 0
        welded = count_welded_corners(s_bars, has_porog=False)
        saw_stv = len(s_bars)
        saw_imp = len(imp_bars)
        dren_cnt = _count_cnc_dren(s_bars + imp_bars)
        rezina_m_geom = _calc_item_rezina_m('STVORKA', s_bars, imp_bars)

        lbl = f"Створка {rid}.{oid}" if rid > 0 else f"Створка {oid}"

        # Если створка заказана БЕЗ рамы — первая такая створка становится якорем собранного изделия
        is_orphan_anchor = (izd, rid) not in anchor_units
        if is_orphan_anchor:
            anchor_units.add((izd, rid))

        row_dict = {
            'ZAKNUM': zk,
            'KONNUM': int(knum),
            'KONID': int(konid),
            'NUMIZDELIE': int(izd),
            'RAMAID': int(rid),
            'OBJID': int(oid),
            'ITEM_TYPE': 'STVORKA',
            'ITEM_LABEL': lbl,
            'IS_UNIT_ANCHOR': 1 if is_orphan_anchor else 0,
            'UNIT_LABEL': f"{lbl} (без рамы)" if is_orphan_anchor else '',
            'UNIT_SASH_CNT': 1 if is_orphan_anchor else 0,
            'UNIT_VES_KG': 0.0,
            'IS_DOOR': 1 if sdata['is_door'] else 0,
            'DATE_ZAY': date_zay,
            'DATE_SHIP': date_ship,
            'COLOR': col_val[:100],
            'IS_COLORED': is_col,
            'LAM_SIDE': lam_side,
            'DETALS_JSON': json.dumps(sorted(sdata['barcodes']), ensure_ascii=False),
            'UNIT_DETALS_JSON': '[]',
            # Цех 1
            'SAW_RAMA_CNT': 0,
            'SAW_STV_CNT': saw_stv,
            'SAW_IMP_CNT': saw_imp,
            'SAW_TOTAL_CNT': saw_stv + saw_imp,
            'ARM_STD_M': round(sdata['arm_std_m'], 3),
            'ARM_DVER_M': round(sdata['arm_dver_m'], 3),
            'KOPYTA_VAL': 0.0,
            'ZAMKI_CNT': 0,
            'DRENAZH_CNT': int(dren_cnt),
            'RUCHKA_OKN_CNT': 0,
            'NAZHIM_CNT': 0,
            'OFIS_RUCHKA_CNT': 0,
            'WELD_CORNERS_CNT': int(welded),
            'CLEAN_CORNERS_CNT': int(welded),
            # Цех 2
            'IMP_JOINTS_CNT': saw_imp * 2,
            'IMP_ARM_STD_M': round(sdata['imp_arm_std_m'], 3),
            'IMP_ARM_OTHER_M': round(sdata['imp_arm_other_m'], 3),
            'POROG_POINTS_CNT': 0,
            'BRUS_M': 0.0,
            'REZINA_M': round(rezina_m_geom, 3),
            'PAINT_CORNERS_1S_CNT': int(welded) if lam_side == 1 else 0,
            'PAINT_CORNERS_2S_CNT': int(welded) if lam_side == 2 else 0,
            # Цех 3, 4, Погрузка
            'FURN_KOMPL_CNT': 1 if is_orphan_anchor else 0,
            'PETLI_DVER_CNT': 0,
            'OTVETKA_ZAMOK_CNT': 0,
            'SHTULP_POINTS_CNT': 0,
            'SP_LE25_CNT': 0,
            'SP_GT25_CNT': 0,
            'SENDVICH_PERIM_M': 0.0,
            'OTK_GLUHAR_CNT': 0,
            'OTK_STV_CNT': 1 if is_orphan_anchor else 0,
            'LOAD_LE100_CNT': 0,
            'LOAD_GT100_CNT': 0,
            # Служебные поля
            '_prof_m': _bars_len_m(s_bars),
            '_imp_m': _bars_len_m(imp_bars),
            '_bottom_m': 0.0,
            '_has_porog': False,
            '_area_m2': ze._calc_frame_geom_area_m2(s_bars),
            '_has_ruchka': bool(sdata['has_ruchka']),
            '_has_zamok': bool(sdata['has_zamok']),
            '_barcodes_set': set(sdata['barcodes']),
        }
        items_out.append(row_dict)

    if not items_out:
        return []

    # Собираем UNIT_DETALS_JSON для каждого собранного изделия (все штрих-коды рамы + всех её створок + штульпов)
    unit_barcodes = {}
    for it in items_out:
        uk = (it['NUMIZDELIE'], it['RAMAID'])
        unit_barcodes.setdefault(uk, set()).update(it['_barcodes_set'])
    for uk, bset in shtulp_barcodes_by_unit.items():
        unit_barcodes.setdefault(uk, set()).update(bset)

    anchors = [it for it in items_out if it['IS_UNIT_ANCHOR']]
    for anc in anchors:
        uk = (anc['NUMIZDELIE'], anc['RAMAID'])
        anc['UNIT_DETALS_JSON'] = json.dumps(sorted(unit_barcodes.get(uk, set())), ensure_ascii=False)

    # 7. Резервное распределение армирования из BASE3 (если не было в BASE7)
    if not has_b7_arm and (arm_std_b3 > 0.0 or arm_dver_b3 > 0.0):
        if arm_dver_b3 > 0.0:
            door_t = [it for it in items_out if it['IS_DOOR']] or items_out
            for it, val in zip(door_t, _distribute_float_by_weights(arm_dver_b3, [x['_prof_m'] for x in door_t])):
                it['ARM_DVER_M'] = round(val, 3)
        if arm_std_b3 > 0.0:
            std_t = [it for it in items_out if not (it['IS_DOOR'] and arm_dver_b3 > 0.0)] or items_out
            for it, val in zip(std_t, _distribute_float_by_weights(arm_std_b3, [x['_prof_m'] for x in std_t])):
                it['ARM_STD_M'] = round(val, 3)

    if (not has_b7_arm) and (not has_b7_imp_arm) and (imp_arm_std_b3 > 0.0 or imp_arm_other_b3 > 0.0):
        imp_t = [it for it in items_out if it['SAW_IMP_CNT'] > 0]
        if imp_t:
            if imp_arm_std_b3 > 0.0:
                for it, val in zip(imp_t, _distribute_float_by_weights(imp_arm_std_b3, [x['_imp_m'] for x in imp_t])):
                    it['IMP_ARM_STD_M'] = round(val, 3)
            if imp_arm_other_b3 > 0.0:
                for it, val in zip(imp_t, _distribute_float_by_weights(imp_arm_other_b3, [x['_imp_m'] for x in imp_t])):
                    it['IMP_ARM_OTHER_M'] = round(val, 3)

    # 8. Цех 2: Подставочный брус (низ рамы без порога) и резерв Резины (только если нет геометрии BASE7)
    if brus_m_b3 > 0.0:
        brus_ramas = [it for it in items_out if it['ITEM_TYPE'] == 'RAMA' and not it['_has_porog']]
        if not brus_ramas:
            brus_ramas = [it for it in items_out if it['ITEM_TYPE'] == 'RAMA']
        if brus_ramas:
            for it, val in zip(brus_ramas, _distribute_float_by_weights(brus_m_b3, [x['_bottom_m'] or x['_prof_m'] for x in brus_ramas])):
                it['BRUS_M'] = round(val, 3)

    if sum(it['REZINA_M'] for it in items_out) <= 1e-6 and rezina_m_b3 > 0.0:
        for it, val in zip(items_out, _distribute_float_by_weights(rezina_m_b3, [x['_prof_m'] for x in items_out])):
            it['REZINA_M'] = round(val, 3)

    # 9. Цех 1: Копыта/8, Замки, Оконные/Нажимные/Офисные ручки
    all_stvs = [it for it in items_out if it['ITEM_TYPE'] == 'STVORKA']
    door_stvs = [it for it in all_stvs if it['IS_DOOR']]
    win_stvs = [it for it in all_stvs if not it['IS_DOOR']]

    if kopyta_raw > 0.0:
        k_targets = door_stvs or all_stvs or items_out
        per_item = (kopyta_raw / 8.0) / len(k_targets)
        for it in k_targets:
            it['KOPYTA_VAL'] = round(per_item, 3)

    if zamki_raw > 0.0:
        z_targets = [it for it in all_stvs if it['_has_zamok']] or door_stvs or all_stvs or items_out
        for it, q in zip(z_targets, _distribute_int_qty(zamki_raw, z_targets)):
            it['ZAMKI_CNT'] = q

    if ruchka_okn_raw > 0.0:
        r_targets = [it for it in win_stvs if it['_has_ruchka']] or win_stvs or [it for it in all_stvs if it['_has_ruchka']] or all_stvs or items_out
        for it, q in zip(r_targets, _distribute_int_qty(ruchka_okn_raw, r_targets)):
            it['RUCHKA_OKN_CNT'] = q

    if nazhim_raw > 0.0:
        n_targets = [it for it in door_stvs if it['_has_ruchka'] or it['_has_zamok']] or door_stvs or [it for it in all_stvs if it['_has_ruchka']] or all_stvs or items_out
        for it, q in zip(n_targets, _distribute_int_qty(nazhim_raw, n_targets)):
            it['NAZHIM_CNT'] = q

    if ofis_raw > 0.0:
        o_targets = door_stvs or all_stvs or items_out
        for it, q in zip(o_targets, _distribute_int_qty(ofis_raw, o_targets)):
            it['OFIS_RUCHKA_CNT'] = q

    # 10. Цех 3: Петли дверные и Фрезеровка ответки под замок (на якорных строках собранных изделий)
    anchor_by_unit = {(a['NUMIZDELIE'], a['RAMAID']): a for a in anchors}
    if petli_dver_raw > 0.0 and anchors:
        door_anchors = [a for a in anchors if a['IS_DOOR']] or anchors
        for a, q in zip(door_anchors, _distribute_int_qty(petli_dver_raw, door_anchors)):
            a['PETLI_DVER_CNT'] = q

    # Ответка под замок = сумма замков по собранному изделию (если BASE3 не дал замков, но на створке флаг ZAMOK=1 -> 1)
    for it in items_out:
        if it['ZAMKI_CNT'] > 0:
            anc = anchor_by_unit.get((it['NUMIZDELIE'], it['RAMAID']))
            if anc is not None:
                anc['OTVETKA_ZAMOK_CNT'] += int(it['ZAMKI_CNT'])
    if zamki_raw == 0.0:
        for st in all_stvs:
            if st['_has_zamok']:
                anc = anchor_by_unit.get((st['NUMIZDELIE'], st['RAMAID']))
                if anc is not None:
                    anc['OTVETKA_ZAMOK_CNT'] += 1

    # 11. Цех 4: Штапиковка (пакеты ≤25 кг и >25 кг в шт., периметр сэндвича в м) из BASE6
    anchors_by_rama = {}
    for a in anchors:
        anchors_by_rama.setdefault(int(a['RAMAID']), []).append(a)

    unit_glass_kg = {id(a): 0.0 for a in anchors}
    for b6 in (b6_rows or []):
        spname = clean_str(b6.get('SPNAME'))
        if not spname:
            continue
        kolvo_b6 = int(round(ze._to_float(b6.get('KOLVO'), 0.0)))
        if kolvo_b6 <= 0:
            continue
        l_mm = ze._to_float(b6.get('L'), 0.0)
        h_mm = ze._to_float(b6.get('H'), 0.0)
        pl_tot = ze._to_float(b6.get('PLMKV'), 0.0)
        area_one = (pl_tot / kolvo_b6) if (pl_tot > 0.0) else ((l_mm * h_mm) / 1_000_000.0)
        ves_b6_tot = ze._to_float(b6.get('VES'), 0.0)
        ves_one = (ves_b6_tot / kolvo_b6) if (ves_b6_tot > 0.0) else 0.0

        rid6 = int(b6.get('RAMAID') or 0)
        targets = anchors_by_rama.get(rid6) or anchors
        if not targets:
            continue

        base_kind, _is_sf = ze._classify_base6_infill(spname)
        if base_kind == 'sandwich':
            perim_one_m = (2.0 * (l_mm + h_mm) / 1000.0) if (l_mm > 0 and h_mm > 0) else 0.0
            perim_total_m = perim_one_m * kolvo_b6
            per_anc = perim_total_m / len(targets)
            for a in targets:
                a['SENDVICH_PERIM_M'] = round(a['SENDVICH_PERIM_M'] + per_anc, 3)
                unit_glass_kg[id(a)] += (area_one * 4.5 * kolvo_b6) / len(targets)  # сэндвич ~4.5 кг/м²
        else:
            w_kg = estimate_sp_unit_weight_kg(spname, l_mm, h_mm, area_one, glass_formulas_map, base6_ves_per_unit=ves_one)
            is_heavy = (w_kg > SP_HEAVY_KG_THRESHOLD)
            for a, q in zip(targets, _distribute_int_qty(kolvo_b6, targets)):
                if is_heavy:
                    a['SP_GT25_CNT'] += q
                else:
                    a['SP_LE25_CNT'] += q
                unit_glass_kg[id(a)] += w_kg * q

    # 12. Погрузка: вес собранного изделия (≤100 кг / >100 кг) из BASE4.VES (с распределением по рамам)
    if anchors:
        b4_ves_total = ze._to_float(b4.get('VES'), 0.0)
        if b4_ves_total > 0.1:
            # Веса пропорциональны (площадь рамы + вес стекла) для точного деления составных конструкций
            weights_anc = [
                (a['_area_m2'] * 25.0 + unit_glass_kg.get(id(a), 0.0)) or (a['_prof_m'] * 3.5) or 1.0
                for a in anchors
            ]
            for a, v_kg in zip(anchors, _distribute_float_by_weights(b4_ves_total, weights_anc)):
                a['UNIT_VES_KG'] = round(v_kg, 2)
        else:
            # Резервный расчёт веса: стекло + (профили рамы и створок * 3.5 кг/м)
            unit_prof_m = {}
            for it in items_out:
                uk = (it['NUMIZDELIE'], it['RAMAID'])
                unit_prof_m[uk] = unit_prof_m.get(uk, 0.0) + it['_prof_m'] + it['_imp_m']
            for a in anchors:
                uk = (a['NUMIZDELIE'], a['RAMAID'])
                est_kg = unit_glass_kg.get(id(a), 0.0) + unit_prof_m.get(uk, 0.0) * 3.5
                a['UNIT_VES_KG'] = round(est_kg, 2)

        for a in anchors:
            if a['UNIT_VES_KG'] > LOAD_HEAVY_KG_THRESHOLD:
                a['LOAD_GT100_CNT'] = 1
                a['LOAD_LE100_CNT'] = 0
            else:
                a['LOAD_LE100_CNT'] = 1
                a['LOAD_GT100_CNT'] = 0

    # 13. Вычисляем суммы (₽) по всем 5 этапам и очищаем временные поля
    for it in items_out:
        for tmp_k in ('_prof_m', '_imp_m', '_bottom_m', '_has_porog', '_area_m2', '_has_ruchka', '_has_zamok', '_barcodes_set'):
            it.pop(tmp_k, None)
        it.update(compute_all_workshop_sums(it, rates_map))

    return items_out


def calculate_and_save_zp_izdel(zaknums, date_ship_map=None, date_zay_map=None, progress_cb=None):
    """Рассчитывает и сохраняет в CCALC.ZP_IZDEL все изделия и показатели Цехов 1..4 + Погрузка."""
    clean_zaks = sorted({clean_str(z) for z in (zaknums or []) if clean_str(z)})
    stats = {'orders': len(clean_zaks), 'items': 0, 'saved': 0}
    if not clean_zaks:
        return stats

    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        rules = ze.load_zp_rules(conn)
        rates_map = load_zp_rates(conn)
        glass_formulas_map = ze._load_glass_formulas_map(conn)

        ship_map = dict(date_ship_map or {})
        zay_map = dict(date_zay_map or {})
        if not ship_map or not zay_map or any(zk not in zay_map for zk in clean_zaks):
            try:
                all_dates = ze.fetch_orders_like_zakazy(min_ship_date=date(2000, 1, 1), include_empty_ship_date=True)
                for zk in clean_zaks:
                    d_info = all_dates.get(zk)
                    if d_info:
                        if zk not in ship_map and d_info.get('date_ship') is not None:
                            ship_map[zk] = d_info.get('date_ship')
                        if zk not in zay_map and d_info.get('date_zay') is not None:
                            zay_map[zk] = d_info.get('date_zay')
            except Exception:
                pass

        with conn.cursor(buffered=True) as cur_m:
            b7_cols = {c.upper() for c in ze._get_table_columns(cur_m, 'BASE7')}
            b4_cols = {c.upper() for c in ze._get_table_columns(cur_m, 'BASE4')}
            b6_cols = {c.upper() for c in ze._get_table_columns(cur_m, 'BASE6')}
            b3_cols = ze._get_table_columns(cur_m, 'BASE3')
            b3_color_col = ze._find_col(b3_cols, ['MATCOLOR', 'MATKOLOR', 'COLOR', 'COLORNAME'], ['color', 'kolor', 'цвет'])

        def _opt(cols_set, cname, fallback='NULL'):
            return f"`{cname}`" if cname.upper() in cols_set else f"{fallback} AS `{cname}`"

        b7_sel_sql = ", ".join([
            "ZAKNUM", "KONNUM", "KONID", "NUMIZDELIE", "RAMAID", "OBJID", "ELEMID",
            _opt(b7_cols, "ZAKID"), _opt(b7_cols, "KONNAME", "''"), _opt(b7_cols, "CODE_DETAL", "''"),
            _opt(b7_cols, "BARCODE", "''"), _opt(b7_cols, "STAR", "0"), _opt(b7_cols, "IMPOST", "0"),
            _opt(b7_cols, "RUCHKA", "0"), _opt(b7_cols, "RUCHKAPOS", "0"), _opt(b7_cols, "ZAMOK", "0"),
            _opt(b7_cols, "DUGA", "0"),
            "PROFILTYPE", "MATART", "MATNAME", "MATCOLOR", _opt(b7_cols, "RAZDEL", "''"),
            "LENGTH", "ANGLE_L", "ANGLE_R", "ORIENT", "ORIENT2",
            _opt(b7_cols, "GEOMETRYB", "''"), _opt(b7_cols, "GEOMETRY", "''"),
        ])
        b4_sel_sql = ", ".join(["ZAKNUM", "KONNUM", "KONID", "COLOR", "KOLVO", _opt(b4_cols, "VES", "0"), _opt(b4_cols, "PRIMPROIZV", "''")])
        b6_sel_sql = ", ".join([
            "ZAKNUM", "KONNUM", "KONID", _opt(b6_cols, "RAMAID", "0"),
            "SPNAME", "L", "H", "PLMKV", "KOLVO", _opt(b6_cols, "VES", "0"),
        ])
        sel_b3_col = f"`{b3_color_col}` AS MATCOLOR" if b3_color_col else "'' AS MATCOLOR"

        batch_size = 35
        all_items = []
        for b_start in range(0, len(clean_zaks), batch_size):
            batch = clean_zaks[b_start:b_start + batch_size]
            if progress_cb:
                progress_cb(f"Расчёт ЗП Изделия: заказы {b_start + 1}..{min(b_start + batch_size, len(clean_zaks))} из {len(clean_zaks)}...")

            ph = ", ".join(["%s"] * len(batch))
            t_batch = tuple(batch)

            with conn.cursor(dictionary=True, buffered=True) as cur:
                base4_map = {}
                try:
                    cur.execute(f"SELECT {b4_sel_sql} FROM `{SRC_DB}`.`BASE4` WHERE ZAKNUM IN ({ph})", t_batch)
                    for r in cur.fetchall():
                        zk = clean_str(r.get('ZAKNUM'))
                        knum = ze._extract_kon_num(r)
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

                cur.execute(
                    f"""
                    SELECT {b7_sel_sql}
                    FROM `{SRC_DB}`.`BASE7`
                    WHERE ZAKNUM IN ({ph})
                      AND (
                          (
                              PROFILTYPE IN (1, 2, 3)
                              AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%шпрос%'
                              AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%раскладк%'
                              AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%фальш%'
                              AND LOWER(COALESCE(MATART, '')) NOT LIKE '%шпр%'
                          )
                          OR (COALESCE(PROFILTYPE, 0) = 0 AND LOWER(COALESCE(MATNAME, '')) LIKE '%арм%')
                      )
                    ORDER BY ZAKNUM, KONNUM, NUMIZDELIE, RAMAID, OBJID, ELEMID
                    """,
                    t_batch,
                )
                base7_by_kon = {}
                for r in cur.fetchall():
                    zk = clean_str(r.get('ZAKNUM'))
                    knum = ze._extract_kon_num(r)
                    if zk and knum is not None:
                        base7_by_kon.setdefault((zk, knum), []).append(r)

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
                    knum = ze._extract_kon_num(r)
                    if zk and knum is not None:
                        base3_by_kon.setdefault((zk, knum), []).append(r)

                base6_by_kon = {}
                try:
                    cur.execute(f"SELECT {b6_sel_sql} FROM `{SRC_DB}`.`BASE6` WHERE ZAKNUM IN ({ph})", t_batch)
                    for r in cur.fetchall():
                        zk = clean_str(r.get('ZAKNUM'))
                        knum = ze._extract_kon_num(r)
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
                        knum = ze._extract_kon_num(r)
                        if zk and knum is not None:
                            base8_by_kon.setdefault((zk, knum), []).append(r)
                except Exception:
                    pass

                for key in sorted(base7_by_kon.keys()):
                    zk, knum = key
                    items = _compute_construction_izdels(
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
                        glass_formulas_map=glass_formulas_map,
                        rules=rules,
                        rates_map=rates_map,
                    )
                    all_items.extend(items)

        stats['items'] = len(all_items)
        if all_items:
            _upsert_zp_izdel_rows(conn, all_items)
            stats['saved'] = len(all_items)
            try:
                sync_all_stage_fixations_from_workshop(clean_zaks, conn_src=conn)
            except Exception:
                pass

        return stats
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def _upsert_zp_izdel_rows(conn, rows):
    if not rows:
        return
    cols = [
        'ZAKNUM', 'KONNUM', 'KONID', 'NUMIZDELIE', 'RAMAID', 'OBJID',
        'ITEM_TYPE', 'ITEM_LABEL', 'IS_UNIT_ANCHOR', 'UNIT_LABEL', 'UNIT_SASH_CNT', 'UNIT_VES_KG',
        'IS_DOOR', 'DATE_ZAY', 'DATE_SHIP', 'COLOR', 'IS_COLORED', 'LAM_SIDE',
        'DETALS_JSON', 'UNIT_DETALS_JSON',
        'SAW_RAMA_CNT', 'SAW_STV_CNT', 'SAW_IMP_CNT', 'SAW_TOTAL_CNT',
        'ARM_STD_M', 'ARM_DVER_M', 'KOPYTA_VAL', 'ZAMKI_CNT',
        'DRENAZH_CNT', 'RUCHKA_OKN_CNT', 'NAZHIM_CNT', 'OFIS_RUCHKA_CNT',
        'WELD_CORNERS_CNT', 'CLEAN_CORNERS_CNT',
        'SUM_SAW', 'SUM_ARM', 'SUM_DREN', 'SUM_WELD', 'SUM_CLEAN', 'SUM_PREP_TOTAL',
        'IMP_JOINTS_CNT', 'IMP_ARM_STD_M', 'IMP_ARM_OTHER_M', 'POROG_POINTS_CNT',
        'BRUS_M', 'REZINA_M', 'PAINT_CORNERS_1S_CNT', 'PAINT_CORNERS_2S_CNT',
        'SUM_IMPOST', 'SUM_BRUS', 'SUM_REZINA', 'SUM_PAINT', 'SUM_IMP_TOTAL',
        'FURN_KOMPL_CNT', 'PETLI_DVER_CNT', 'OTVETKA_ZAMOK_CNT', 'SHTULP_POINTS_CNT', 'SUM_FURN_TOTAL',
        'SP_LE25_CNT', 'SP_GT25_CNT', 'SENDVICH_PERIM_M', 'OTK_GLUHAR_CNT', 'OTK_STV_CNT',
        'SUM_SHTAP', 'SUM_OTK', 'SUM_GLAZE_TOTAL',
        'LOAD_LE100_CNT', 'LOAD_GT100_CNT', 'SUM_LOAD_TOTAL',
    ]
    key_cols = {'ZAKNUM', 'KONNUM', 'NUMIZDELIE', 'RAMAID', 'ITEM_TYPE', 'OBJID'}
    col_sql = ", ".join(f"`{c}`" for c in cols)
    ph_sql = ", ".join(["%s"] * len(cols))
    upd_sql = ", ".join(f"`{c}` = VALUES(`{c}`)" for c in cols if c not in key_cols)

    sql = f"INSERT INTO `{SRC_DB}`.`ZP_IZDEL` ({col_sql}) VALUES ({ph_sql}) ON DUPLICATE KEY UPDATE {upd_sql}"
    params = [tuple(r[c] for c in cols) for r in rows]
    with conn.cursor() as cur:
        for i in range(0, len(params), 300):
            cur.executemany(sql, params[i:i + 300])
    conn.commit()


# ================= ФИКСАЦИЯ ПРОХОЖДЕНИЯ ПО ВСЕМ ЦЕХАМ (WORKSHOP.DETAL_TIME) =================
def sync_all_stage_fixations_from_workshop(zaknums=None, conn_src=None):
    """
    Обновляет STAGE1..STAGE5 (DONE / DATE / IP) в CCALC.ZP_IZDEL из workshop.DETAL_TIME:
      • Цех 1 (Подготовка): раздельно ПК рам (`PREP_RAMA`) и ПК створок (`PREP_STVORKA`) по `DETALS_JSON`.
      • Цех 2 (Импост/Резина): раздельно ПК рам (`IMP_RAMA`) и ПК створок (`IMP_STVORKA`) по `DETALS_JSON`.
      • Цех 3 (Фурнитура): 1 ПК (`FURN_UNIT`) по собранному изделию (`UNIT_DETALS_JSON`).
      • Цех 4 (Штапиковка/ОТК): 1 ПК (`GLAZE_UNIT`) по изделию в сборе (`UNIT_DETALS_JSON`).
      • Погрузка: 1 ПК (`LOAD_UNIT`) по изделию в сборе (`UNIT_DETALS_JSON`).
    """
    own_src = conn_src is None
    if own_src:
        conn_src = connect_db(SRC_DB)
    conn_ws = None
    try:
        ensure_zp_izdel_tables(conn_src)
        stage_cfg = load_stage_cfg(conn_src)

        ip_map = {code: (stage_cfg.get(code) or {}).get('workplace_ip') for code in (
            'PREP_RAMA', 'PREP_STVORKA', 'IMP_RAMA', 'IMP_STVORKA', 'FURN_UNIT', 'GLAZE_UNIT', 'LOAD_UNIT'
        )}

        conn_ws = connect_db(DST_DB)
        # Мягкое автоопределение только для Цеха 1 если ещё не настроено
        if ip_map['PREP_RAMA'] is None or ip_map['PREP_STVORKA'] is None:
            with conn_ws.cursor(buffered=True) as cw:
                cw.execute(f"SELECT `IP`, `NAME` FROM `{DST_DB}`.`WORKPLACE` ORDER BY `IP` ASC")
                for wp_ip, wp_name in cw.fetchall():
                    nlow = clean_str(wp_name).lower()
                    if ip_map['PREP_RAMA'] is None and 'рам' in nlow and 'имп' not in nlow:
                        ip_map['PREP_RAMA'] = int(wp_ip)
                    elif ip_map['PREP_STVORKA'] is None and 'створ' in nlow and 'имп' not in nlow:
                        ip_map['PREP_STVORKA'] = int(wp_ip)

        target_ips = sorted({int(x) for x in ip_map.values() if x is not None})
        if not target_ips:
            return 0

        rows = []
        sel_cols = (
            "`id`, `ITEM_TYPE`, `IS_UNIT_ANCHOR`, `DETALS_JSON`, `UNIT_DETALS_JSON`, "
            "`STAGE1_DONE`, `STAGE1_DATE`, `STAGE1_IP`, "
            "`STAGE2_DONE`, `STAGE2_DATE`, `STAGE2_IP`, "
            "`STAGE3_DONE`, `STAGE3_DATE`, `STAGE3_IP`, "
            "`STAGE4_DONE`, `STAGE4_DATE`, `STAGE4_IP`, "
            "`STAGE5_DONE`, `STAGE5_DATE`, `STAGE5_IP`"
        )
        with conn_src.cursor(dictionary=True, buffered=True) as cs:
            if zaknums:
                clean_z = list(dict.fromkeys(clean_str(z) for z in zaknums if clean_str(z)))
                for i in range(0, len(clean_z), 250):
                    batch = clean_z[i:i + 250]
                    ph = ", ".join(["%s"] * len(batch))
                    cs.execute(f"SELECT {sel_cols} FROM `{SRC_DB}`.`ZP_IZDEL` WHERE `ZAKNUM` IN ({ph})", tuple(batch))
                    rows.extend(cs.fetchall())
            else:
                cs.execute(f"SELECT {sel_cols} FROM `{SRC_DB}`.`ZP_IZDEL`")
                rows = cs.fetchall()

        if not rows:
            return 0

        parsed_rows = []
        all_detals = set()
        for r in rows:
            try:
                d_item = [clean_str(x) for x in json.loads(r.get('DETALS_JSON') or '[]') if clean_str(x)]
            except Exception:
                d_item = []
            try:
                d_unit = [clean_str(x) for x in json.loads(r.get('UNIT_DETALS_JSON') or '[]') if clean_str(x)]
            except Exception:
                d_unit = []
            if not d_unit:
                d_unit = d_item
            if d_item or d_unit:
                parsed_rows.append((r, d_item, d_unit))
                all_detals.update(d_item)
                all_detals.update(d_unit)

        if not all_detals:
            return 0

        detal_times = {}
        detals_list = sorted(all_detals)
        ph_ips = ", ".join(["%s"] * len(target_ips))
        with conn_ws.cursor(buffered=True) as cw:
            for i in range(0, len(detals_list), 500):
                batch_d = detals_list[i:i + 500]
                ph_d = ", ".join(["%s"] * len(batch_d))
                cw.execute(
                    f"""
                    SELECT `DETAL`, `IP`, MAX(`TIME_START_D`)
                    FROM `{DST_DB}`.`DETAL_TIME`
                    WHERE `DETAL` IN ({ph_d}) AND `IP` IN ({ph_ips})
                    GROUP BY `DETAL`, `IP`
                    """,
                    tuple(batch_d) + tuple(target_ips),
                )
                for det, ip_v, max_t in cw.fetchall():
                    if det and ip_v is not None and max_t is not None:
                        detal_times[(clean_str(det), int(ip_v))] = max_t

        def _best_for(detals, req_ip):
            if req_ip is None or not detals:
                return None, None
            rip = int(req_ip)
            ts = [detal_times[(d, rip)] for d in detals if (d, rip) in detal_times]
            return (max(ts), rip) if ts else (None, None)

        updates = []
        for r, d_item, d_unit in parsed_rows:
            is_stv = (clean_str(r.get('ITEM_TYPE')).upper() == 'STVORKA')
            is_anc = bool(int(r.get('IS_UNIT_ANCHOR') or 0))

            s1_dt, s1_ip = _best_for(d_item, ip_map['PREP_STVORKA'] if is_stv else ip_map['PREP_RAMA'])
            s2_dt, s2_ip = _best_for(d_item, ip_map['IMP_STVORKA'] if is_stv else ip_map['IMP_RAMA'])
            s3_dt, s3_ip = _best_for(d_unit, ip_map['FURN_UNIT']) if is_anc else (None, None)
            s4_dt, s4_ip = _best_for(d_unit, ip_map['GLAZE_UNIT']) if is_anc else (None, None)
            s5_dt, s5_ip = _best_for(d_unit, ip_map['LOAD_UNIT']) if is_anc else (None, None)

            new_vals = [
                (1 if s1_dt else int(r.get('STAGE1_DONE') or 0)), s1_dt or r.get('STAGE1_DATE'), s1_ip or r.get('STAGE1_IP'),
                (1 if s2_dt else int(r.get('STAGE2_DONE') or 0)), s2_dt or r.get('STAGE2_DATE'), s2_ip or r.get('STAGE2_IP'),
                (1 if s3_dt else int(r.get('STAGE3_DONE') or 0)), s3_dt or r.get('STAGE3_DATE'), s3_ip or r.get('STAGE3_IP'),
                (1 if s4_dt else int(r.get('STAGE4_DONE') or 0)), s4_dt or r.get('STAGE4_DATE'), s4_ip or r.get('STAGE4_IP'),
                (1 if s5_dt else int(r.get('STAGE5_DONE') or 0)), s5_dt or r.get('STAGE5_DATE'), s5_ip or r.get('STAGE5_IP'),
            ]
            old_vals = [
                int(r.get('STAGE1_DONE') or 0), r.get('STAGE1_DATE'), r.get('STAGE1_IP'),
                int(r.get('STAGE2_DONE') or 0), r.get('STAGE2_DATE'), r.get('STAGE2_IP'),
                int(r.get('STAGE3_DONE') or 0), r.get('STAGE3_DATE'), r.get('STAGE3_IP'),
                int(r.get('STAGE4_DONE') or 0), r.get('STAGE4_DATE'), r.get('STAGE4_IP'),
                int(r.get('STAGE5_DONE') or 0), r.get('STAGE5_DATE'), r.get('STAGE5_IP'),
            ]
            if new_vals != old_vals:
                updates.append(tuple(new_vals + [int(r['id'])]))

        if updates:
            sql_u = f"""
                UPDATE `{SRC_DB}`.`ZP_IZDEL`
                SET `STAGE1_DONE` = %s, `STAGE1_DATE` = %s, `STAGE1_IP` = %s,
                    `STAGE2_DONE` = %s, `STAGE2_DATE` = %s, `STAGE2_IP` = %s,
                    `STAGE3_DONE` = %s, `STAGE3_DATE` = %s, `STAGE3_IP` = %s,
                    `STAGE4_DONE` = %s, `STAGE4_DATE` = %s, `STAGE4_IP` = %s,
                    `STAGE5_DONE` = %s, `STAGE5_DATE` = %s, `STAGE5_IP` = %s
                WHERE `id` = %s
            """
            with conn_src.cursor() as cs:
                for i in range(0, len(updates), 300):
                    cs.executemany(sql_u, updates[i:i + 300])
            conn_src.commit()
        return len(updates)
    finally:
        if conn_ws:
            try:
                conn_ws.close()
            except Exception:
                pass
        if own_src and conn_src:
            try:
                conn_src.close()
            except Exception:
                pass


sync_stage1_fixations_from_workshop = sync_all_stage_fixations_from_workshop


# ================= ВЫБОРКА, ДАТЫ И НУМЕРАЦИЯ «ЗП №» ПО КАЖДОМУ ЦЕХУ =================
def fetch_zp_izdel_rows_for_zaknums(zaknums):
    clean_zaks = list(dict.fromkeys(clean_str(z) for z in (zaknums or []) if clean_str(z)))
    if not clean_zaks:
        return []
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        rows = []
        with conn.cursor(dictionary=True, buffered=True) as cur:
            for i in range(0, len(clean_zaks), 250):
                batch = clean_zaks[i:i + 250]
                ph = ", ".join(["%s"] * len(batch))
                cur.execute(
                    f"""
                    SELECT * FROM `{SRC_DB}`.`ZP_IZDEL`
                    WHERE `ZAKNUM` IN ({ph})
                    ORDER BY `DATE_SHIP` DESC, `ZAKNUM` DESC, `KONNUM` ASC,
                             `NUMIZDELIE` ASC, `RAMAID` ASC, `ITEM_TYPE` ASC, `OBJID` ASC
                    """,
                    tuple(batch),
                )
                rows.extend(cur.fetchall())

        # Подтягиваем «ЗП №» из «ЗП сейчас» / «ЗП Конструкции» (таблица CCALC.ZP) для вкладки «Все цеха»
        zp_now_by_knum = {}
        zp_now_by_kid = {}
        zp_now_by_zak = {}
        try:
            with conn.cursor(dictionary=True, buffered=True) as cur_z:
                cur_z.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'ZP'")
                if cur_z.fetchone():
                    for i in range(0, len(clean_zaks), 250):
                        batch = clean_zaks[i:i + 250]
                        ph = ", ".join(["%s"] * len(batch))
                        cur_z.execute(
                            f"SELECT `ZAKNUM`, `KONNUM`, `KONID`, `ZP_NUM` "
                            f"FROM `{SRC_DB}`.`ZP` "
                            f"WHERE `ZAKNUM` IN ({ph}) AND TRIM(COALESCE(`ZP_NUM`, '')) != ''",
                            tuple(batch),
                        )
                        for zr in cur_z.fetchall():
                            zk_z = clean_str(zr.get('ZAKNUM'))
                            zn_z = clean_str(zr.get('ZP_NUM'))
                            if not zk_z or not zn_z:
                                continue
                            kn_z = int(zr.get('KONNUM') or 0)
                            ki_z = int(zr.get('KONID') or 0)
                            if kn_z > 0:
                                zp_now_by_knum[(zk_z, kn_z)] = zn_z
                            if ki_z > 0:
                                zp_now_by_kid[(zk_z, ki_z)] = zn_z
                            zp_now_by_zak.setdefault(zk_z, set()).add(zn_z)
        except Exception:
            pass

        # Агрегируем суммы Цеха 1 и Цеха 2 по собранному изделию (рама + все её створки) для вкладки «Сводка»
        unit_prep_sum = {}
        unit_imp_sum = {}
        for r in rows:
            uk = (clean_str(r.get('ZAKNUM')), int(r.get('KONNUM') or 0), int(r.get('NUMIZDELIE') or 1), int(r.get('RAMAID') or 0))
            unit_prep_sum[uk] = unit_prep_sum.get(uk, 0.0) + ze._to_float(r.get('SUM_PREP_TOTAL'), 0.0)
            unit_imp_sum[uk] = unit_imp_sum.get(uk, 0.0) + ze._to_float(r.get('SUM_IMP_TOTAL'), 0.0)

        for r in rows:
            zk_r = clean_str(r.get('ZAKNUM'))
            kn_r = int(r.get('KONNUM') or 0)
            ki_r = int(r.get('KONID') or 0)
            zp_now_val = zp_now_by_knum.get((zk_r, kn_r)) or zp_now_by_kid.get((zk_r, ki_r)) or ''
            if not zp_now_val:
                z_set = zp_now_by_zak.get(zk_r)
                if z_set and len(z_set) == 1:
                    zp_now_val = next(iter(z_set))
            r['ZP_NOW_NUM'] = zp_now_val

            r['COLOR_GROUP'] = ze.COLORED_LABEL if int(r.get('IS_COLORED') or 0) else ze.WHITE_LABEL
            r['LAM_LABEL'] = lamination_label(r.get('LAM_SIDE'))
            uk = (zk_r, kn_r, int(r.get('NUMIZDELIE') or 1), int(r.get('RAMAID') or 0))
            u_prep = round(unit_prep_sum.get(uk, 0.0), 2)
            u_imp = round(unit_imp_sum.get(uk, 0.0), 2)
            r['UNIT_SUM_PREP'] = u_prep
            r['UNIT_SUM_IMP'] = u_imp
            r['SUM_ALL_NO_LOAD'] = round(
                ze._to_float(r.get('SUM_PREP_TOTAL'), 0.0)
                + ze._to_float(r.get('SUM_IMP_TOTAL'), 0.0)
                + ze._to_float(r.get('SUM_FURN_TOTAL'), 0.0)
                + ze._to_float(r.get('SUM_GLAZE_TOTAL'), 0.0),
                2,
            )
            r['SUM_ALL_TOTAL'] = round(
                u_prep + u_imp
                + ze._to_float(r.get('SUM_FURN_TOTAL'), 0.0)
                + ze._to_float(r.get('SUM_GLAZE_TOTAL'), 0.0)
                + ze._to_float(r.get('SUM_LOAD_TOTAL'), 0.0),
                2,
            )
            if not clean_str(r.get('UNIT_LABEL')) and int(r.get('IS_UNIT_ANCHOR') or 0):
                r['UNIT_LABEL'] = clean_str(r.get('ITEM_LABEL'))
        return rows
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def sync_izdel_order_dates(orders_dates_map):
    if not orders_dates_map:
        return 0
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        zaks = list(orders_dates_map.keys())
        upd_unnumbered = []
        backfill_zay = []
        with conn.cursor(buffered=True) as cur:
            for i in range(0, len(zaks), 250):
                batch = zaks[i:i + 250]
                ph = ", ".join(["%s"] * len(batch))
                cur.execute(
                    f"""
                    SELECT DISTINCT
                        `ZAKNUM`,
                        CASE WHEN TRIM(COALESCE(`ZP_NUM`, '')) = ''
                              AND TRIM(COALESCE(`ZP_NUM_2`, '')) = ''
                              AND TRIM(COALESCE(`ZP_NUM_3`, '')) = ''
                              AND TRIM(COALESCE(`ZP_NUM_4`, '')) = ''
                              AND TRIM(COALESCE(`ZP_NUM_5`, '')) = ''
                             THEN 0 ELSE 1 END AS has_any_zp,
                        `DATE_SHIP`, `DATE_ZAY`
                    FROM `{SRC_DB}`.`ZP_IZDEL`
                    WHERE `ZAKNUM` IN ({ph})
                    """,
                    tuple(batch),
                )
                for zk_raw, has_zp, c_ship, c_zay in cur.fetchall():
                    zk = clean_str(zk_raw)
                    info = orders_dates_map.get(zk)
                    if not info:
                        continue
                    n_ship = parse_db_date(info.get('date_ship'))
                    n_zay = parse_db_date(info.get('date_zay'))
                    if not has_zp:
                        if parse_db_date(c_ship) != n_ship or parse_db_date(c_zay) != n_zay:
                            upd_unnumbered.append((n_ship, n_zay, zk))
                    elif parse_db_date(c_zay) is None and n_zay is not None:
                        backfill_zay.append((n_zay, zk))
            if upd_unnumbered:
                cur.executemany(
                    f"UPDATE `{SRC_DB}`.`ZP_IZDEL` SET `DATE_SHIP` = %s, `DATE_ZAY` = %s "
                    f"WHERE `ZAKNUM` = %s AND TRIM(COALESCE(`ZP_NUM`, '')) = ''",
                    upd_unnumbered,
                )
            if backfill_zay:
                cur.executemany(
                    f"UPDATE `{SRC_DB}`.`ZP_IZDEL` SET `DATE_ZAY` = %s WHERE `ZAKNUM` = %s AND `DATE_ZAY` IS NULL",
                    backfill_zay,
                )
            if upd_unnumbered or backfill_zay:
                conn.commit()
        return len(upd_unnumbered) + len(backfill_zay)
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


ALLOWED_ZP_NUM_COLS = {'ZP_NUM', 'ZP_NUM_2', 'ZP_NUM_3', 'ZP_NUM_4', 'ZP_NUM_5'}


def get_next_izdel_zp_num(zp_col='ZP_NUM'):
    col = zp_col if zp_col in ALLOWED_ZP_NUM_COLS else 'ZP_NUM'
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        with conn.cursor(buffered=True) as cur:
            cur.execute(
                f"SELECT DISTINCT `{col}` FROM `{SRC_DB}`.`ZP_IZDEL` "
                f"WHERE `{col}` IS NOT NULL AND TRIM(`{col}`) != ''"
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


def assign_zp_num_to_izdel_rows(row_ids, zp_num, zp_col='ZP_NUM'):
    col = zp_col if zp_col in ALLOWED_ZP_NUM_COLS else 'ZP_NUM'
    clean_ids = sorted({int(rid) for rid in (row_ids or []) if rid is not None})
    if not clean_ids:
        return 0
    val = clean_str(zp_num)[:32]
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        ph = ", ".join(["%s"] * len(clean_ids))
        with conn.cursor() as cur:
            cur.execute(
                f"UPDATE `{SRC_DB}`.`ZP_IZDEL` SET `{col}` = %s WHERE `id` IN ({ph})",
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


def check_orders_in_zp_izdel_db(zaknums):
    clean_zaks = sorted({clean_str(z) for z in (zaknums or []) if clean_str(z)})
    if not clean_zaks:
        return {}
    conn = None
    try:
        conn = connect_db(SRC_DB)
        ensure_zp_izdel_tables(conn)
        res = {}
        with conn.cursor(dictionary=True, buffered=True) as cur:
            for i in range(0, len(clean_zaks), 150):
                batch = [z.lower() for z in clean_zaks[i:i + 150]]
                ph = ", ".join(["%s"] * len(batch))
                cur.execute(
                    f"""
                    SELECT `ZAKNUM`, COUNT(*) AS cnt,
                           GROUP_CONCAT(DISTINCT NULLIF(TRIM(`ZP_NUM`), '') SEPARATOR ',') AS z1,
                           GROUP_CONCAT(DISTINCT NULLIF(TRIM(`ZP_NUM_2`), '') SEPARATOR ',') AS z2,
                           GROUP_CONCAT(DISTINCT NULLIF(TRIM(`ZP_NUM_3`), '') SEPARATOR ',') AS z3,
                           GROUP_CONCAT(DISTINCT NULLIF(TRIM(`ZP_NUM_4`), '') SEPARATOR ',') AS z4,
                           GROUP_CONCAT(DISTINCT NULLIF(TRIM(`ZP_NUM_5`), '') SEPARATOR ',') AS z5
                    FROM `{SRC_DB}`.`ZP_IZDEL`
                    WHERE LOWER(TRIM(`ZAKNUM`)) IN ({ph})
                    GROUP BY `ZAKNUM`
                    """,
                    tuple(batch),
                )
                for r in cur.fetchall():
                    zk = clean_str(r.get('ZAKNUM'))
                    tags = []
                    for lbl, k in (('Ц1:', 'z1'), ('Ц2:', 'z2'), ('Ц3:', 'z3'), ('Ц4:', 'z4'), ('Погр:', 'z5')):
                        raw = clean_str(r.get(k))
                        if raw:
                            tags.append(f"{lbl}{raw}")
                    res[zk.lower()] = {
                        'zaknum': zk,
                        'rows_cnt': int(r.get('cnt') or 0),
                        'zp_nums': tags,
                    }
        return res
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================= ЭКСПОРТ В EXCEL (.XLSX) ДЛЯ ТЕКУЩЕГО ЦЕХА / СВОДКИ =================
def export_zp_izdel_to_excel(rows, filepath, view_code='PREP', rates_map=None):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    v_meta = WORKSHOP_VIEW_MAP.get(view_code, WORKSHOP_VIEWS[0])
    view_title = v_meta[1]
    cols_def = ZP_IZDEL_COLUMNS_BY_VIEW.get(view_code, ZP_IZDEL_COLUMNS_BY_VIEW['PREP'])
    first_sum_col = FIRST_SUM_COL_BY_VIEW.get(view_code, cols_def[0][0])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = re.sub(r'[\[\]:*?/\\]', '_', view_title)[:31]

    title_fill = PatternFill("solid", fgColor="0F172A")
    title_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_sum_fill = PatternFill("solid", fgColor="1E3A8A")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    tot_fill = PatternFill("solid", fgColor="CBD5E1")
    tot_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    uniq_orders = len({clean_str(r.get("ZAKNUM")) for r in rows if clean_str(r.get("ZAKNUM"))})
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(12, len(cols_def)))
    tc = ws.cell(
        row=1, column=1,
        value=f"ЗП Изделия — {view_title} | Заказов: {uniq_orders} | Строк: {len(rows)} | Дата: {date.today().strftime('%d.%m.%Y')}",
    )
    tc.fill, tc.font = title_fill, title_font
    tc.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    first_sum_idx = next((idx for idx, c in enumerate(cols_def, start=1) if c[0] == first_sum_col), len(cols_def))

    for c_idx, (ckey, title, w_px, _fmt) in enumerate(cols_def, start=1):
        cell = ws.cell(row=2, column=c_idx, value=title)
        cell.fill = hdr_sum_fill if ('SUM_' in ckey) else hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(c_idx)].width = max(10, round(w_px / 7.2, 1))
    ws.row_dimensions[2].height = 28

    data_start = 3
    for off, r in enumerate(rows):
        rn = data_start + off
        for c_idx, (ckey, _t, _w, fmt) in enumerate(cols_def, start=1):
            raw = r.get(ckey)
            if fmt == "date":
                val = format_date_obj(parse_db_date(raw)) if raw else ""
            elif fmt == "dt":
                if isinstance(raw, datetime):
                    val = raw.strftime("%d.%m.%Y %H:%M")
                elif isinstance(raw, date):
                    val = raw.strftime("%d.%m.%Y")
                else:
                    val = clean_str(raw)
            elif fmt == "int":
                val = int(round(ze._to_float(raw, 0.0)))
            elif fmt == "f3":
                val = round(ze._to_float(raw, 0.0), 3)
            elif fmt == "f2":
                val = round(ze._to_float(raw, 0.0), 2)
            else:
                val = clean_str(raw)

            cell = ws.cell(row=rn, column=c_idx, value=val)
            cell.font = body_font
            cell.border = border
            if off % 2 == 1:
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
            elif fmt in ("date", "dt", "zpnum"):
                cell.alignment = Alignment(horizontal="center")

    data_end = data_start + len(rows) - 1
    row_tot = data_end + 1 if rows else data_start
    ws.cell(row=row_tot, column=2, value=f"ИТОГО ({len(rows)} стр.)")
    for c_idx, (ckey, _t, _w, fmt) in enumerate(cols_def, start=1):
        cell = ws.cell(row=row_tot, column=c_idx)
        cell.fill, cell.font, cell.border = tot_fill, tot_font, border
        if c_idx >= first_sum_idx and fmt in ("int", "f2", "f3"):
            col_let = get_column_letter(c_idx)
            cell.value = f"=SUM({col_let}{data_start}:{col_let}{data_end})" if rows else 0
            cell.number_format = "#,##0" if fmt == "int" else ("#,##0.00" if fmt == "f2" else "#,##0.000")
            cell.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "F3"
    if rows:
        ws.auto_filter.ref = f"A2:{get_column_letter(len(cols_def))}{data_end}"

    # Лист 2: Действующие расценки
    if rates_map:
        ws2 = wb.create_sheet(title="Расценки")
        ws2.merge_cells("A1:F1")
        rc = ws2.cell(row=1, column=1, value="Справочник расценок (CCALC.ZP_RATES)")
        rc.fill, rc.font = title_fill, title_font
        ws2.row_dimensions[1].height = 24
        for ci, h in enumerate(("Цех", "Операция", "Код", "Наименование работы", "Ед.", "Расценка ₽"), start=1):
            c = ws2.cell(row=3, column=ci, value=h)
            c.fill, c.font, c.border = hdr_fill, hdr_font, border
            c.alignment = Alignment(horizontal="center")
        rp = 4
        for rcode, rinfo in rates_map.items():
            w_code = clean_str(rinfo.get('workshop_code'))
            if view_code == 'ALL_WORK':
                if w_code not in ('PREP', 'IMP', 'FURN', 'GLAZE'):
                    continue
            elif view_code != 'SUMMARY' and w_code != view_code:
                continue
            for ci, v in enumerate((
                rinfo.get('workshop_name', ''),
                rinfo.get('op_group_name', ''),
                rcode,
                rinfo.get('title', ''),
                rinfo.get('unit', ''),
                round(ze._to_float(rinfo.get('rate_rub'), 0.0), 2),
            ), start=1):
                c = ws2.cell(row=rp, column=ci, value=v)
                c.font, c.border = body_font, border
                if ci == 6:
                    c.number_format = "#,##0.00"
                    c.alignment = Alignment(horizontal="right")
            rp += 1
        for col_l, w in (("A", 24), ("B", 16), ("C", 18), ("D", 44), ("E", 10), ("F", 14)):
            ws2.column_dimensions[col_l].width = w

    wb.save(filepath)
