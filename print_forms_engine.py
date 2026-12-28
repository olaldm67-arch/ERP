# -*- coding: utf-8 -*-
"""
Временный модуль тестирования (Ядро): print_forms_engine.py (v1.0)
Движок конструктора печатных форм для раздела «Печать» (бывш. «Задания в цех»):
  - Каталог переменных из BASE1, BASE3, BASE4, BASE6, BASE7, BASE8, BASE10, BASE14,
    LIST1, LIST11, RASKROI и GLASS_RASKROI + системные счётчики;
  - 5 циклов:
      1) CONSTRUCTIONS  — По конструкциям (BASE4 / BASE7 / BASE8 / BASE6 / BASE3)
      2) SP             — По стеклопакетам (BASE6 + арфа GLASS_RASKROI)
      3) MOSKIT         — По москитным сеткам (BASE10)
      4) GLASS_SHEETS   — По листам раскроя стекла (GLASS_RASKROI)
      5) PROFILE_PARTS  — По деталям раскроя профиля (RASKROI / BASE7)
  - 13 типов элементов (Надпись, Отступ, Подчеркивание, Установить шрифт, Рисунок,
    Рисуемый объект, Таблица, Блок начало/следующий/конец, Цикл начало/конец, Следующая страница);
  - Хранение форм и прав видимости по пользователям в MySQL (CCALC.PRINT_FORMS)
    с автоматическим локальным JSON-резервом (print_forms_store.json);
  - Векторный PDF-рендерер на ReportLab (текст, таблицы, многоколоночные блоки,
    векторные чертежи конструкций, карты раскроя стекла, штрих-коды, нумерация страниц).
"""

import copy
import json
import math
import os
import re
import uuid
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

# Опциональные импорты из ERP (модуль работает и внутри папки ERP, и полностью автономно)
try:
    from config_db import SRC_DB, connect_db, clean_str, parse_db_date, format_date_obj
except Exception:
    SRC_DB = "CCALC"
    connect_db = None

    def clean_str(v):
        if v is None:
            return ""
        s = str(v).strip()
        return "" if s in ("None", "\\N", "nan", "NaT") else s

    def parse_db_date(v):
        if isinstance(v, datetime):
            return v.date()
        if isinstance(v, date):
            return v
        s = clean_str(v)
        for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(s[:19], fmt).date()
            except Exception:
                pass
        return None

    def format_date_obj(d):
        if isinstance(d, (date, datetime)):
            return d.strftime("%d.%m.%Y")
        return clean_str(d)

try:
    from auth_users import load_users as _erp_load_users, DEFAULT_USERS as _ERP_DEFAULT_USERS
except Exception:
    _erp_load_users = None
    _ERP_DEFAULT_USERS = [
        ("Админ", True, False, {}),
        ("Подготовка производства", False, False, {}),
        ("Учет", False, False, {}),
        ("Логистика", False, False, {}),
        ("Отгрузка", False, True, {}),
        ("Начальник Производства", False, False, {}),
        ("Руководство", False, True, {}),
    ]

try:
    import construction_preview as _cp_mod
except Exception:
    _cp_mod = None

try:
    import glass_print_forms as _gpf_mod
except Exception:
    _gpf_mod = None

# ReportLab PDF engine
try:
    from reportlab.lib.units import mm as RL_MM
    from reportlab.lib import colors as rl_colors
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.graphics.barcode import code128 as rl_code128
    HAS_REPORTLAB = True
except Exception:
    HAS_REPORTLAB = False
    RL_MM = 72.0 / 25.4


LOCAL_STORE_PATH = Path(__file__).resolve().parent / "print_forms_store.json"

# ================== СПРАВОЧНИКИ ЭЛЕМЕНТОВ, ЦИКЛОВ, ТАБЛИЦ И ПЕРЕМЕННЫХ ==================

ELEMENT_TYPES = [
    ("label",        "Надпись"),
    ("spacer",       "Отступ"),
    ("line",         "Подчеркивание"),
    ("set_font",     "Установить шрифт"),
    ("image",        "Рисунок"),
    ("drawable",     "Рисуемый объект"),
    ("table",        "Таблица"),
    ("block_start",  "Блок (начало)"),
    ("block_next",   "Блок (следующий)"),
    ("block_end",    "Блок (конец)"),
    ("cycle_start",  "Цикл (начало)"),
    ("cycle_end",    "Цикл (конец)"),
    ("page_break",   "Следующая страница"),
]
ELEMENT_TYPE_LABELS = dict(ELEMENT_TYPES)

CYCLE_TYPES = [
    ("CONSTRUCTIONS", "По конструкциям (BASE4 / BASE7)"),
    ("SP",            "По стеклопакетам — СП (BASE6)"),
    ("MOSKIT",        "По москитным сеткам (BASE10)"),
    ("GLASS_SHEETS",  "По листам раскроя стекла (GLASS_RASKROI)"),
    ("PROFILE_PARTS", "По деталям раскроя профиля (RASKROI / BASE7)"),
]
CYCLE_TYPE_LABELS = dict(CYCLE_TYPES)

DRAWABLE_VARS = [
    ("IZDCUR",      "Чертёж текущей конструкции (BASE7/8/6)"),
    ("GLASS_SHEET", "Карта раскроя текущего листа стекла"),
    ("BARCODE",     "Штрих-код детали / заказа"),
]
DRAWABLE_VAR_LABELS = dict(DRAWABLE_VARS)

TABLE_SOURCES = [
    ("KON_FURN_INFILL",   "Фурнитура и заполнение конструкции (BASE8 + BASE6)"),
    ("KON_DOP_BASE3",     "Доп. материалы конструкции (BASE3)"),
    ("ALL_CONSTRUCTIONS", "Таблица конструкций заказа (BASE4)"),
    ("ALL_SP",            "Ведомость стеклопакетов СП (BASE6)"),
    ("ALL_MOSKIT",        "Ведомость москитных сеток (BASE10)"),
    ("SHEET_PIECES",      "Заготовки текущего листа стекла (GLASS_RASKROI)"),
    ("ALL_PROFILE_PARTS", "Детали раскроя профиля (RASKROI / BASE7)"),
]
TABLE_SOURCE_LABELS = dict(TABLE_SOURCES)

# (num, var_name, group, description)
VARIABLE_CATALOG = [
    # --- Системные ---
    (1,  "PrintDate",          "Системные", "Текущая дата печати (дд.мм.гггг)"),
    (2,  "PrintDateTime",      "Системные", "Текущая дата и время печати"),
    (3,  "PageNum",            "Системные", "Номер текущей страницы"),
    (4,  "PageCount",          "Системные", "Общее количество страниц документа"),
    (5,  "Counter",            "Системные", "Сквозной счётчик позиций"),
    (6,  "CycleCounter",       "Системные", "Номер итерации текущего цикла (1, 2, 3...)"),
    (7,  "CurrentUser",        "Системные", "Имя текущего пользователя ERP"),
    (8,  "RaskroiNum",         "Системные", "Номер выбранной заявки / раскроя"),
    # --- BASE1 (Заказ) ---
    (10, "ZakazNum",           "BASE1", "Номер заказа (BASE1.ZAKNUM)"),
    (11, "ZakazId",            "BASE1", "Внутренний ID заказа (BASE1.ZAKID)"),
    (12, "ZakazAdress",        "BASE1", "Адрес объекта / клиент (BASE1.ADRESS)"),
    (13, "ZakazProizvod",      "BASE1", "Производитель профиля (BASE1 / LIST1)"),
    (14, "ZakazSeries",        "BASE1", "Серия профиля (BASE1.SERIES)"),
    (15, "ZakazColor",         "BASE1", "Основной цвет профиля (BASE1.COLORNAME)"),
    (16, "ZakazIsArka",        "BASE1", "Признак арки в заказе (Да/Нет)"),
    (17, "ZakazIsDoor",        "BASE1", "Признак двери в заказе (Да/Нет)"),
    (18, "ZakazHasStulp",      "BASE1", "Признак штульпа в заказе (Да/Нет)"),
    (19, "ZakazSealColor",     "BASE1", "Цвет уплотнителя по заказу"),
    (20, "ZakazFurName",       "BASE1", "Основная фурнитура заказа (BASE8)"),
    # --- BASE4 (Сводные по заказу) ---
    (25, "ZakazKonCount",      "BASE4", "Количество конструкций в заказе (SUM BASE4.KOLVO)"),
    (26, "ZakazTotalArea",     "BASE4", "Суммарная площадь конструкций, м² (SUM BASE4.PLMKV)"),
    (27, "ZakazTotalGlassArea","BASE4", "Суммарная площадь остекления, м² (SUM BASE4.PLMKVSTEKL)"),
    (28, "ZakazTotalWeight",   "BASE4", "Суммарный вес конструкций, кг (SUM BASE4.VES)"),
    (29, "ZakazPrimAll",       "BASE4", "Сводное примечание производства (BASE4.PRIMPROIZV)"),
    # --- LIST1 и LIST11 ---
    (30, "List1Zayavka",       "LIST1 / LIST11", "Номер заявки / сводной (LIST1.заявка)"),
    (31, "List1DateZay",       "LIST1 / LIST11", "Дата заявки (LIST1 / LIST11)"),
    (32, "List1DateShip",      "LIST1 / LIST11", "Дата отгрузки (LIST11 / LIST1)"),
    (33, "List1CarNum",        "LIST1 / LIST11", "Номер машины / рейса (LIST11.Отливы)"),
    (34, "List1Prof",          "LIST1 / LIST11", "Профиль из LIST1 / LIST11"),
    (35, "List1Series",        "LIST1 / LIST11", "Серия из LIST1 / LIST11"),
    (36, "List1Color",         "LIST1 / LIST11", "Цвет из LIST1 / LIST11"),
    (37, "List1Plosh",         "LIST1 / LIST11", "Площадь по LIST1 / LIST11, м²"),
    (38, "List1Comment",       "LIST1 / LIST11", "Комментарий / примечание (LIST1.комент)"),
    (39, "List11DateShip",     "LIST1 / LIST11", "Дата отгрузки строго из LIST11"),
    (40, "List11CarNum",       "LIST1 / LIST11", "Номер машины строго из LIST11"),
    # --- Цикл: По конструкциям (CONSTRUCTIONS) ---
    (50, "KonZakNum",          "Цикл: Конструкции", "Номер заказа текущей конструкции"),
    (51, "KonNum",             "Цикл: Конструкции", "Номер конструкции (BASE4.KONNUM)"),
    (52, "KonId",              "Цикл: Конструкции", "ID конструкции (BASE4.KONID)"),
    (53, "KonName",            "Цикл: Конструкции", "Наименование конструкции (Конструкция N)"),
    (54, "KonKolvo",           "Цикл: Конструкции", "Количество экземпляров конструкции, шт."),
    (55, "KonWidth",           "Цикл: Конструкции", "Габаритная ширина конструкции, мм"),
    (56, "KonHeight",          "Цикл: Конструкции", "Габаритная высота конструкции, мм"),
    (57, "KonArea",            "Цикл: Конструкции", "Площадь 1 шт. конструкции, м²"),
    (58, "KonAreaTotal",       "Цикл: Конструкции", "Площадь всех шт. конструкции, м²"),
    (59, "KonWeight",          "Цикл: Конструкции", "Вес конструкции, кг (BASE4.VES)"),
    (60, "KonColor",           "Цикл: Конструкции", "Цвет профиля конструкции (BASE4.COLOR)"),
    (61, "KonSeries",          "Цикл: Конструкции", "Серия профиля конструкции"),
    (62, "KonProizvod",        "Цикл: Конструкции", "Производитель профиля конструкции"),
    (63, "KonPrim",            "Цикл: Конструкции", "Примечание производства (BASE4.PRIMPROIZV)"),
    (64, "KonFurName",         "Цикл: Конструкции", "Фурнитура конструкции (BASE8)"),
    (65, "KonSealColor",       "Цикл: Конструкции", "Цвет уплотнителя конструкции (BASE14/BASE7)"),
    (66, "KonStapName",        "Цикл: Конструкции", "Штапик конструкции (BASE7)"),
    (67, "KonLockInfo",        "Цикл: Конструкции", "Замок двери (артикул и наименование, BASE14)"),
    (68, "KonHingeInfo",       "Цикл: Конструкции", "Петли двери (артикул, наименование, цвет, BASE14)"),
    # --- Цикл: По СП (SP) ---
    (80, "SpZakNum",           "Цикл: СП", "Номер заказа СП (BASE6.ZAKNUM)"),
    (81, "SpKonNum",           "Цикл: СП", "Номер конструкции / рамы СП"),
    (82, "SpFormula",          "Цикл: СП", "Полная формула СП (BASE6.SPNAME)"),
    (83, "SpFormulaShort",     "Цикл: СП", "Сокращённая формула СП"),
    (84, "SpColor",            "Цикл: СП", "Цвет стекла / напыления (BASE6.COLORNAME)"),
    (85, "SpWidth",            "Цикл: СП", "Ширина СП, мм (BASE6.L)"),
    (86, "SpHeight",           "Цикл: СП", "Высота СП, мм (BASE6.H)"),
    (87, "SpArea",             "Цикл: СП", "Площадь СП, м² (BASE6.PLMKV)"),
    (88, "SpWeight",           "Цикл: СП", "Вес СП, кг (BASE6.VES)"),
    (89, "SpKolvo",            "Цикл: СП", "Количество СП, шт. (BASE6.KOLVO)"),
    (90, "SpShpros",           "Цикл: СП", "Признак шпросов (Ш / пусто)"),
    (91, "SpHarp",             "Цикл: СП", "Ячейка арфы раскроя стекла"),
    (92, "SpShipDate",         "Цикл: СП", "Дата отгрузки заказа СП (LIST11)"),
    (93, "SpCarNum",           "Цикл: СП", "Номер машины заказа СП (LIST11)"),
    # --- Цикл: По москитам (MOSKIT) ---
    (100, "MsZakNum",          "Цикл: Москиты", "Номер заказа М/С (BASE10.ZAKNUM)"),
    (101, "MsKonNum",          "Цикл: Москиты", "Номер конструкции М/С (BASE10.KONNUM)"),
    (102, "MsName",            "Цикл: Москиты", "Наименование М/С (BASE10.NAME)"),
    (103, "MsColor",           "Цикл: Москиты", "Цвет М/С (BASE10.COLORNAME)"),
    (104, "MsWidth",           "Цикл: Москиты", "Габаритная ширина М/С, мм (BASE10.L)"),
    (105, "MsHeight",          "Цикл: Москиты", "Габаритная высота М/С, мм (BASE10.H)"),
    (106, "MsCutWidth",        "Цикл: Москиты", "Размер распила ширины (L - 64 / L - 50), мм"),
    (107, "MsCutHeight",       "Цикл: Москиты", "Размер распила высоты (H - 64 / H - 50), мм"),
    (108, "MsKolvo",           "Цикл: Москиты", "Количество М/С, шт. (BASE10.KOLVO)"),
    (109, "MsType",            "Цикл: Москиты", "Тип М/С (Оконная / Дверная)"),
    (110, "MsAdress",          "Цикл: Москиты", "Адрес объекта (BASE1.ADRESS)"),
    (111, "MsShipDate",        "Цикл: Москиты", "Дата отгрузки (LIST11)"),
    # --- Цикл: По листам раскроя стекла (GLASS_SHEETS) ---
    (120, "SheetNum",          "Цикл: Листы стекла", "Номер листа раскроя стекла"),
    (121, "SheetTotal",        "Цикл: Листы стекла", "Всего листов в раскрое стекла"),
    (122, "SheetMaterial",     "Цикл: Листы стекла", "Марка / толщина стекла листа"),
    (123, "SheetWidth",        "Цикл: Листы стекла", "Ширина листа стекла, мм"),
    (124, "SheetHeight",       "Цикл: Листы стекла", "Высота листа стекла, мм"),
    (125, "SheetPiecesCount",  "Цикл: Листы стекла", "Количество заготовок на листе, шт."),
    (126, "SheetUsedArea",     "Цикл: Листы стекла", "Полезная площадь заготовок, м²"),
    (127, "SheetWastePct",     "Цикл: Листы стекла", "Процент отхода на листе, %"),
    (128, "SheetRaskroiNum",   "Цикл: Листы стекла", "Номер раскроя стекла"),
    # --- Цикл: По деталям раскроя профиля (PROFILE_PARTS) ---
    (140, "PartZakNum",        "Цикл: Детали профиля", "Номер заказа детали"),
    (141, "PartKonNum",        "Цикл: Детали профиля", "Номер конструкции детали"),
    (142, "PartBarIdx",        "Цикл: Детали профиля", "Номер хлыста в раскрое"),
    (143, "PartBarLen",        "Цикл: Детали профиля", "Длина хлыста, мм"),
    (144, "PartRemMm",         "Цикл: Детали профиля", "Остаток хлыста, мм"),
    (145, "PartMatArt",        "Цикл: Детали профиля", "Артикул профиля (MATART)"),
    (146, "PartMatName",       "Цикл: Детали профиля", "Наименование профиля (MATNAME)"),
    (147, "PartColor",         "Цикл: Детали профиля", "Цвет профиля (MATCOLOR)"),
    (148, "PartType",          "Цикл: Детали профиля", "Тип профиля (Рама / Створка / Импост)"),
    (149, "PartCode",          "Цикл: Детали профиля", "Код детали (CODE_DETAL, напр. K1.1 Л)"),
    (150, "PartLength",        "Цикл: Детали профиля", "Длина заготовки, мм"),
    (151, "PartAngleL",        "Цикл: Детали профиля", "Левый угол реза, °"),
    (152, "PartAngleR",        "Цикл: Детали профиля", "Правый угол реза, °"),
    (153, "PartBarcode",       "Цикл: Детали профиля", "Штрих-код детали (BARCODE)"),
    (154, "PartOrient",        "Цикл: Детали профиля", "Ориентация детали (Л/П/В/Н)"),
    (155, "PartWorks",         "Цикл: Детали профиля", "Технологические операции (W0301 / 1901)"),
    # --- Поля строк таблиц ---
    (170, "ColName",           "Строки таблиц", "Наименование позиции в таблице"),
    (171, "ColArt",            "Строки таблиц", "Артикул позиции в таблице"),
    (172, "ColColor",          "Строки таблиц", "Цвет позиции в таблице"),
    (173, "ColWidth",          "Строки таблиц", "Ширина позиции, мм"),
    (174, "ColHeight",         "Строки таблиц", "Высота позиции, мм"),
    (175, "ColQty",            "Строки таблиц", "Количество / метраж позиции"),
    (176, "ColUnit",           "Строки таблиц", "Единица измерения (шт., м/п.)"),
    (177, "ColExtra",          "Строки таблиц", "Доп. информация (Арфа / Хлыст / Шпрос)"),
]

DEFAULT_TABLE_COLUMNS = {
    "KON_FURN_INFILL": [
        {"title": "Фурнитура и заполнение", "width_mm": 64.0, "align": "L", "template": "$ColName"},
        {"title": "Шир.",  "width_mm": 14.0, "align": "R", "template": "$ColWidth"},
        {"title": "Выс.",  "width_mm": 14.0, "align": "R", "template": "$ColHeight"},
        {"title": "Кол",   "width_mm": 10.0, "align": "C", "template": "$ColQty"},
    ],
    "KON_DOP_BASE3": [
        {"title": "Наименование", "width_mm": 82.0, "align": "L", "template": "$ColName"},
        {"title": "Кол-во",       "width_mm": 20.0, "align": "R", "template": "$ColQty $ColUnit"},
    ],
    "ALL_CONSTRUCTIONS": [
        {"title": "№",          "width_mm": 10.0, "align": "C", "template": "$CycleCounter"},
        {"title": "Констр.",    "width_mm": 28.0, "align": "L", "template": "$KonName"},
        {"title": "Размер мм",  "width_mm": 28.0, "align": "C", "template": "$KonWidth × $KonHeight"},
        {"title": "Цвет",       "width_mm": 44.0, "align": "L", "template": "$KonColor"},
        {"title": "Кол",        "width_mm": 12.0, "align": "C", "template": "$KonKolvo"},
        {"title": "Площ. м²",   "width_mm": 18.0, "align": "R", "template": "$KonAreaTotal"},
        {"title": "Вес кг",     "width_mm": 16.0, "align": "R", "template": "$KonWeight"},
        {"title": "Примечание", "width_mm": 38.0, "align": "L", "template": "$KonPrim"},
    ],
    "ALL_SP": [
        {"title": "№",       "width_mm": 9.0,  "align": "C", "template": "$CycleCounter"},
        {"title": "Заказ",   "width_mm": 28.0, "align": "L", "template": "$SpZakNum"},
        {"title": "Констр.", "width_mm": 16.0, "align": "C", "template": "$SpKonNum"},
        {"title": "Формула СП", "width_mm": 54.0, "align": "L", "template": "$SpFormula"},
        {"title": "L мм",    "width_mm": 16.0, "align": "R", "template": "$SpWidth"},
        {"title": "H мм",    "width_mm": 16.0, "align": "R", "template": "$SpHeight"},
        {"title": "Кол",     "width_mm": 11.0, "align": "C", "template": "$SpKolvo"},
        {"title": "Шп",      "width_mm": 10.0, "align": "C", "template": "$SpShpros"},
        {"title": "Арфа",    "width_mm": 18.0, "align": "C", "template": "$SpHarp"},
        {"title": "Отгр.",   "width_mm": 16.0, "align": "C", "template": "$SpShipDate"},
    ],
    "ALL_MOSKIT": [
        {"title": "№",           "width_mm": 9.0,  "align": "C", "template": "$CycleCounter"},
        {"title": "Заказ",       "width_mm": 28.0, "align": "L", "template": "$MsZakNum"},
        {"title": "К.",          "width_mm": 10.0, "align": "C", "template": "$MsKonNum"},
        {"title": "Наименование","width_mm": 52.0, "align": "L", "template": "$MsName"},
        {"title": "Цвет",        "width_mm": 24.0, "align": "L", "template": "$MsColor"},
        {"title": "Габ. L×H",    "width_mm": 24.0, "align": "C", "template": "$MsWidth×$MsHeight"},
        {"title": "Распил L×H",  "width_mm": 26.0, "align": "C", "template": "$MsCutWidth×$MsCutHeight"},
        {"title": "Кол",         "width_mm": 11.0, "align": "C", "template": "$MsKolvo"},
    ],
    "SHEET_PIECES": [
        {"title": "№",       "width_mm": 9.0,  "align": "C", "template": "$CycleCounter"},
        {"title": "Заказ",   "width_mm": 30.0, "align": "L", "template": "$ColArt"},
        {"title": "Констр.", "width_mm": 16.0, "align": "C", "template": "$ColColor"},
        {"title": "Формула", "width_mm": 56.0, "align": "L", "template": "$ColName"},
        {"title": "L мм",    "width_mm": 18.0, "align": "R", "template": "$ColWidth"},
        {"title": "H мм",    "width_mm": 18.0, "align": "R", "template": "$ColHeight"},
        {"title": "Арфа",    "width_mm": 22.0, "align": "C", "template": "$ColExtra"},
    ],
    "ALL_PROFILE_PARTS": [
        {"title": "Хл.",     "width_mm": 10.0, "align": "C", "template": "$PartBarIdx"},
        {"title": "Заказ",   "width_mm": 28.0, "align": "L", "template": "$PartZakNum"},
        {"title": "Код",     "width_mm": 18.0, "align": "C", "template": "$PartCode"},
        {"title": "Артикул", "width_mm": 26.0, "align": "L", "template": "$PartMatArt"},
        {"title": "Профиль", "width_mm": 44.0, "align": "L", "template": "$PartMatName"},
        {"title": "Цвет",    "width_mm": 24.0, "align": "L", "template": "$PartColor"},
        {"title": "L мм",    "width_mm": 16.0, "align": "R", "template": "$PartLength"},
        {"title": "Углы",    "width_mm": 16.0, "align": "C", "template": "$PartAngleL/$PartAngleR"},
    ],
}


def make_default_element(elem_type: str) -> dict[str, Any]:
    """Создаёт словарь нового элемента с параметрами по умолчанию (как в RasKon form2..form6)."""
    base: dict[str, Any] = {
        "type": elem_type,
        "x": 0.0,
        "y": 0.0,
        "width": 190.0,
        "height": 4.5,
        "x_mode": "abs",
        "y_mode": "cur",
        "advance_x": False,
        "advance_y": True,
        "condition": "",
        "inc_counter": False,
    }
    if elem_type == "label":
        base.update({
            "text": "Новая надпись",
            "align": "L",
            "use_current_font": True,
            "font_name": "Arial",
            "font_size": 9.0,
            "bold": False,
            "italic": False,
            "color": "#000000",
        })
    elif elem_type == "spacer":
        base.update({"height": 3.0, "width": 0.0})
    elif elem_type == "line":
        base.update({"x": 0.0, "width": 196.0, "height": 1.0, "line_width": 0.7, "dashed": False, "color": "#000000"})
    elif elem_type == "set_font":
        base.update({
            "font_name": "Arial",
            "font_size": 9.0,
            "bold": False,
            "italic": False,
            "advance_y": False,
            "height": 0.0,
        })
    elif elem_type == "image":
        base.update({"path": "", "x": 0.0, "width": 40.0, "height": 15.0})
    elif elem_type == "drawable":
        base.update({
            "var_name": "IZDCUR",
            "x": 5.0,
            "y": 0.0,
            "width": 75.0,
            "height": 58.0,
            "show_part_codes": False,
            "show_dims": True,
            "show_impost_dims": True,
            "show_names": True,
            "show_sp_dims": True,
            "scale": 0.90,
            "barcode_template": "$PartBarcode",
        })
    elif elem_type == "table":
        base.update({
            "source": "KON_FURN_INFILL",
            "x": 0.0,
            "y": 0.0,
            "row_height": 4.8,
            "header_rows": 1,
            "show_header": True,
            "font_size": 8.0,
            "columns": copy.deepcopy(DEFAULT_TABLE_COLUMNS["KON_FURN_INFILL"]),
        })
    elif elem_type in ("block_start", "block_next", "block_end"):
        base.update({"advance_y": False, "height": 0.0})
    elif elem_type == "cycle_start":
        base.update({
            "cycle": "CONSTRUCTIONS",
            "grid_h": False,
            "grid_h_count": 1,
            "grid_h_width": 95.0,
            "grid_v": False,
            "grid_v_count": 1,
            "grid_v_height": 60.0,
            "advance_y": False,
            "height": 0.0,
        })
    elif elem_type == "cycle_end":
        base.update({
            "cycle": "CONSTRUCTIONS",
            "new_page_each": False,
            "advance_y": False,
            "height": 0.0,
        })
    elif elem_type == "page_break":
        base.update({"advance_y": False, "height": 0.0})
    return base


def make_blank_form(name: str = "Новая печатная форма", category: str = "Пользовательские") -> dict[str, Any]:
    """Создаёт пустую форму с нуля (параметры страницы по умолчанию как на form1.JPG)."""
    return {
        "id": f"custom_{uuid.uuid4().hex[:10]}",
        "name": name,
        "code": "00000001",
        "category": category,
        "description": "",
        "is_builtin": False,
        "allowed_users": ["*"],
        "page": {
            "width_mm": 210.0,
            "height_mm": 297.0,
            "margin_left": 7.0,
            "margin_right": 7.0,
            "margin_top": 10.0,
            "margin_bottom": 10.0,
            "rows": 65,
            "cols": 100,
            "landscape": False,
            "use_printer_orient": False,
            "left_to_right": False,
            "show_page_numbers": True,
            "set_printer_paper": True,
            "reverse_order": False,
            "tray": 0,
            "duplex": "Нет",
            "quality": "Нет",
        },
        "elements": [
            {**make_default_element("set_font"), "font_size": 14.0, "bold": True},
            {**make_default_element("label"), "text": "Заказ № $ZakazNum от $List1DateZay", "x": 0.0, "width": 196.0, "height": 7.0, "align": "C"},
            {**make_default_element("line"), "width": 196.0},
            {**make_default_element("spacer"), "height": 3.0},
            {**make_default_element("set_font"), "font_size": 9.0, "bold": False},
            {**make_default_element("label"), "text": "Адрес: $ZakazAdress   |   Отгрузка: $List1DateShip (М:$List1CarNum)", "width": 196.0, "height": 5.0},
        ],
    }


def _build_default_sample_forms() -> list[dict[str, Any]]:
    """5 готовых образцов форм, покрывающих все 5 циклов и существующие печатные задачи."""
    kp = make_blank_form("Коммерческое предложение (компактное)", category="Заказы и КП")
    kp["id"] = "tpl_kp_compact"
    kp["code"] = "00000001"
    kp["is_builtin"] = True
    kp["description"] = "Образец по мотивам RasKon: шапка заказа из BASE1/LIST11 и цикл по конструкциям с векторным чертежом слева и таблицами справа."
    kp["allowed_users"] = ["Админ", "Руководство", "Начальник Производства", "Подготовка производства"]
    kp["elements"] = [
        {**make_default_element("set_font"), "font_size": 14.0, "bold": True},
        {**make_default_element("label"), "text": "Коммерческое предложение № $ZakazNum", "x": 0.0, "width": 196.0, "height": 7.0, "align": "C"},
        {**make_default_element("set_font"), "font_size": 9.5, "bold": True},
        {**make_default_element("label"), "text": "от $List1DateZay   (Заявка № $List1Zayavka   |   Отгрузка: $List1DateShip М:$List1CarNum)", "x": 0.0, "width": 196.0, "height": 5.0, "align": "C"},
        {**make_default_element("spacer"), "height": 2.0},
        {**make_default_element("set_font"), "font_size": 9.0, "bold": False},
        {**make_default_element("label"), "text": "Адрес / объект: $ZakazAdress", "x": 0.0, "width": 196.0, "height": 4.8},
        {**make_default_element("line"), "width": 196.0, "line_width": 0.8},
        {**make_default_element("spacer"), "height": 1.5},
        make_default_element("block_start"),
        {**make_default_element("label"), "text": "Профиль: $ZakazProizvod $ZakazSeries", "x": 0.0, "width": 92.0, "height": 4.5, "use_current_font": False, "font_size": 9.0, "bold": True},
        {**make_default_element("label"), "text": "Цвет: $ZakazColor", "x": 0.0, "width": 92.0, "height": 4.5},
        {**make_default_element("label"), "text": "Фурнитура: $ZakazFurName", "x": 0.0, "width": 92.0, "height": 4.5},
        {**make_default_element("label"), "text": "Цвет уплотнителя: $ZakazSealColor", "x": 0.0, "width": 92.0, "height": 4.5},
        make_default_element("block_next"),
        {**make_default_element("label"), "text": "Конструкций: $ZakazKonCount шт.", "x": 98.0, "width": 98.0, "height": 4.5, "use_current_font": False, "font_size": 9.0, "bold": True},
        {**make_default_element("label"), "text": "Общая площадь: $ZakazTotalArea м² (СП: $ZakazTotalGlassArea м²)", "x": 98.0, "width": 98.0, "height": 4.5},
        {**make_default_element("label"), "text": "Суммарный вес: $ZakazTotalWeight кг", "x": 98.0, "width": 98.0, "height": 4.5},
        {**make_default_element("label"), "text": "Примечание: $List1Comment", "x": 98.0, "width": 98.0, "height": 4.5},
        make_default_element("block_end"),
        {**make_default_element("spacer"), "height": 2.0},
        {**make_default_element("cycle_start"), "cycle": "CONSTRUCTIONS"},
        {**make_default_element("line"), "width": 196.0, "line_width": 0.5, "color": "#64748b"},
        {**make_default_element("spacer"), "height": 2.0},
        make_default_element("block_start"),
        {**make_default_element("drawable"), "var_name": "IZDCUR", "x": 2.0, "width": 84.0, "height": 62.0, "show_dims": True, "show_impost_dims": True, "show_sp_dims": True, "show_names": True},
        make_default_element("block_next"),
        {**make_default_element("label"), "text": "Наименование: $KonName   $KonWidth × $KonHeight мм — $KonKolvo шт.", "x": 90.0, "width": 106.0, "height": 5.0, "use_current_font": False, "font_size": 9.5, "bold": True},
        {**make_default_element("label"), "text": "Серия: $KonProizvod $KonSeries   |   Цвет: $KonColor", "x": 90.0, "width": 106.0, "height": 4.4},
        {**make_default_element("label"), "text": "Площадь: $KonArea м² (всего $KonAreaTotal м²)   |   Вес: $KonWeight кг", "x": 90.0, "width": 106.0, "height": 4.4},
        {**make_default_element("label"), "text": "Замок: $KonLockInfo", "x": 90.0, "width": 106.0, "height": 4.4, "condition": "$KonLockInfo"},
        {**make_default_element("label"), "text": "Петли: $KonHingeInfo", "x": 90.0, "width": 106.0, "height": 4.4, "condition": "$KonHingeInfo"},
        {**make_default_element("spacer"), "height": 1.5},
        {**make_default_element("table"), "source": "KON_FURN_INFILL", "x": 90.0, "row_height": 4.6, "font_size": 7.8, "columns": copy.deepcopy(DEFAULT_TABLE_COLUMNS["KON_FURN_INFILL"])},
        {**make_default_element("spacer"), "height": 1.5},
        {**make_default_element("label"), "text": "Примечание: $KonPrim", "x": 90.0, "width": 106.0, "height": 4.4, "condition": "$KonPrim"},
        {**make_default_element("table"), "source": "KON_DOP_BASE3", "x": 90.0, "row_height": 4.4, "font_size": 7.6, "columns": copy.deepcopy(DEFAULT_TABLE_COLUMNS["KON_DOP_BASE3"])},
        make_default_element("block_end"),
        {**make_default_element("spacer"), "height": 3.0},
        {**make_default_element("cycle_end"), "cycle": "CONSTRUCTIONS", "new_page_each": False},
    ]

    sp_form = make_blank_form("Ведомость стеклопакетов (СП)", category="Стеклопакеты")
    sp_form["id"] = "tpl_sp_list"
    sp_form["code"] = "00000002"
    sp_form["is_builtin"] = True
    sp_form["description"] = "Список всех стеклопакетов из BASE6 с арфой, шпросами и датой отгрузки из LIST11."
    sp_form["allowed_users"] = ["Админ", "Подготовка производства", "Начальник Производства", "Логистика", "Руководство"]
    sp_form["elements"] = [
        {**make_default_element("set_font"), "font_size": 13.0, "bold": True},
        {**make_default_element("label"), "text": "Ведомость стеклопакетов — Заявка № $RaskroiNum (Заказ $ZakazNum)", "width": 196.0, "height": 6.5, "align": "C"},
        {**make_default_element("set_font"), "font_size": 8.5, "bold": False},
        {**make_default_element("label"), "text": "Дата печати: $PrintDateTime   |   Отгрузка: $List1DateShip (Машина: $List1CarNum)", "width": 196.0, "height": 4.8, "align": "C"},
        {**make_default_element("spacer"), "height": 2.0},
        {**make_default_element("table"), "source": "ALL_SP", "x": 0.0, "row_height": 5.0, "font_size": 8.0, "columns": copy.deepcopy(DEFAULT_TABLE_COLUMNS["ALL_SP"])},
        {**make_default_element("spacer"), "height": 4.0},
        {**make_default_element("set_font"), "font_size": 9.0, "bold": True},
        {**make_default_element("label"), "text": "Построчный вывод в цикле «По СП» (пример сетки 2 столбца):", "width": 196.0, "height": 5.0},
        {**make_default_element("set_font"), "font_size": 8.0, "bold": False},
        {**make_default_element("cycle_start"), "cycle": "SP", "grid_h": True, "grid_h_count": 2, "grid_h_width": 96.0},
        {**make_default_element("label"), "text": "#$CycleCounter  $SpZakNum ($SpKonNum) — $SpFormula", "x": 0.0, "x_mode": "cur", "width": 94.0, "height": 4.2, "use_current_font": False, "font_size": 8.0, "bold": True},
        {**make_default_element("label"), "text": "L×H: $SpWidth × $SpHeight мм | $SpKolvo шт. | Арфа: $SpHarp $SpShpros", "x": 0.0, "x_mode": "cur", "width": 94.0, "height": 4.0},
        {**make_default_element("line"), "x": 0.0, "x_mode": "cur", "width": 92.0, "line_width": 0.3, "color": "#94a3b8"},
        {**make_default_element("spacer"), "height": 1.5},
        {**make_default_element("cycle_end"), "cycle": "SP", "new_page_each": False},
    ]

    ms_form = make_blank_form("Задание на москитные сетки (BASE10)", category="Комплектующие")
    ms_form["id"] = "tpl_moskit_task"
    ms_form["code"] = "00000003"
    ms_form["is_builtin"] = True
    ms_form["description"] = "Ведомость москитных сеток с габаритами и расчётными размерами распила (-64/-50 мм)."
    ms_form["allowed_users"] = ["Админ", "Подготовка производства", "Начальник Производства", "Логистика"]
    ms_form["elements"] = [
        {**make_default_element("set_font"), "font_size": 13.0, "bold": True},
        {**make_default_element("label"), "text": "Задание в цех: Москитные сетки — $ZakazNum", "width": 196.0, "height": 6.5, "align": "C"},
        {**make_default_element("set_font"), "font_size": 9.0, "bold": False},
        {**make_default_element("label"), "text": "Заявка № $List1Zayavka   |   Отгрузка: $List1DateShip (М:$List1CarNum)   |   Адрес: $ZakazAdress", "width": 196.0, "height": 5.0},
        {**make_default_element("spacer"), "height": 2.0},
        {**make_default_element("table"), "source": "ALL_MOSKIT", "x": 0.0, "row_height": 5.4, "font_size": 8.5, "columns": copy.deepcopy(DEFAULT_TABLE_COLUMNS["ALL_MOSKIT"])},
        {**make_default_element("spacer"), "height": 4.0},
        {**make_default_element("set_font"), "font_size": 9.0, "bold": True},
        {**make_default_element("label"), "text": "Карточки москитных сеток (цикл «По москитам»):", "width": 196.0, "height": 5.0},
        {**make_default_element("cycle_start"), "cycle": "MOSKIT", "grid_h": True, "grid_h_count": 2, "grid_h_width": 96.0},
        {**make_default_element("label"), "text": "$CycleCounter. $MsZakNum К$MsKonNum — $MsType ($MsColor)", "x": 0.0, "x_mode": "cur", "width": 94.0, "height": 4.5, "use_current_font": False, "font_size": 8.5, "bold": True},
        {**make_default_element("label"), "text": "Габ.: $MsWidth×$MsHeight | Распил: $MsCutWidth×$MsCutHeight | $MsKolvo шт.", "x": 0.0, "x_mode": "cur", "width": 94.0, "height": 4.2, "use_current_font": False, "font_size": 8.0},
        {**make_default_element("line"), "x": 0.0, "x_mode": "cur", "width": 92.0, "line_width": 0.3, "color": "#94a3b8"},
        {**make_default_element("spacer"), "height": 1.5},
        {**make_default_element("cycle_end"), "cycle": "MOSKIT", "new_page_each": False},
    ]

    gs_form = make_blank_form("Карты раскроя стекла (по листам)", category="Стеклопакеты")
    gs_form["id"] = "tpl_glass_sheets"
    gs_form["code"] = "00000004"
    gs_form["is_builtin"] = True
    gs_form["description"] = "Цикл по листам раскроя стекла с векторной картой раскроя и перечнем заготовок (1 лист = 1 страница)."
    gs_form["allowed_users"] = ["Админ", "Подготовка производства", "Начальник Производства"]
    gs_form["elements"] = [
        {**make_default_element("cycle_start"), "cycle": "GLASS_SHEETS"},
        {**make_default_element("set_font"), "font_size": 12.0, "bold": True},
        {**make_default_element("label"), "text": "Карта раскроя стекла № $SheetRaskroiNum — Лист $SheetNum из $SheetTotal ($SheetMaterial)", "width": 196.0, "height": 6.5, "align": "C"},
        {**make_default_element("set_font"), "font_size": 9.0, "bold": False},
        {**make_default_element("label"), "text": "Размер листа: $SheetWidth × $SheetHeight мм   |   Заготовок: $SheetPiecesCount шт.   |   Площадь: $SheetUsedArea м²   |   Отход: $SheetWastePct%", "width": 196.0, "height": 5.0, "align": "C"},
        {**make_default_element("spacer"), "height": 2.0},
        {**make_default_element("drawable"), "var_name": "GLASS_SHEET", "x": 4.0, "width": 188.0, "height": 120.0, "show_dims": True, "show_names": True},
        {**make_default_element("spacer"), "height": 4.0},
        {**make_default_element("table"), "source": "SHEET_PIECES", "x": 0.0, "row_height": 5.0, "font_size": 8.0, "columns": copy.deepcopy(DEFAULT_TABLE_COLUMNS["SHEET_PIECES"])},
        {**make_default_element("cycle_end"), "cycle": "GLASS_SHEETS", "new_page_each": True},
    ]

    prof_form = make_blank_form("Задание на распил профиля ПВХ (по деталям)", category="Профиль ПВХ")
    prof_form["id"] = "tpl_profile_parts"
    prof_form["code"] = "00000005"
    prof_form["is_builtin"] = True
    prof_form["description"] = "Спецификация деталей раскроя профиля из RASKROI / BASE7 (цикл по деталям раскроя профиля)."
    prof_form["allowed_users"] = ["Админ", "Подготовка производства", "Начальник Производства", "Учет"]
    prof_form["elements"] = [
        {**make_default_element("set_font"), "font_size": 13.0, "bold": True},
        {**make_default_element("label"), "text": "Спецификация раскроя профиля — Заявка № $RaskroiNum ($ZakazNum)", "width": 196.0, "height": 6.5, "align": "C"},
        {**make_default_element("set_font"), "font_size": 8.5, "bold": False},
        {**make_default_element("label"), "text": "Профиль: $ZakazProizvod $ZakazSeries   |   Цвет: $ZakazColor   |   Отгрузка: $List1DateShip", "width": 196.0, "height": 4.8, "align": "C"},
        {**make_default_element("spacer"), "height": 2.0},
        {**make_default_element("table"), "source": "ALL_PROFILE_PARTS", "x": 0.0, "row_height": 4.8, "font_size": 8.0, "columns": copy.deepcopy(DEFAULT_TABLE_COLUMNS["ALL_PROFILE_PARTS"])},
        {**make_default_element("spacer"), "height": 4.0},
        {**make_default_element("set_font"), "font_size": 9.0, "bold": True},
        {**make_default_element("label"), "text": "Мини-этикетки деталей (цикл «По деталям профиля», сетка 2×):", "width": 196.0, "height": 5.0},
        {**make_default_element("cycle_start"), "cycle": "PROFILE_PARTS", "grid_h": True, "grid_h_count": 2, "grid_h_width": 96.0},
        {**make_default_element("label"), "text": "Хл.$PartBarIdx | $PartZakNum $PartCode — L:$PartLength ($PartAngleL°/$PartAngleR°)", "x": 0.0, "x_mode": "cur", "width": 94.0, "height": 4.2, "use_current_font": False, "font_size": 7.8, "bold": True},
        {**make_default_element("label"), "text": "$PartMatArt $PartMatName ($PartColor) $PartWorks", "x": 0.0, "x_mode": "cur", "width": 94.0, "height": 3.8, "use_current_font": False, "font_size": 7.2},
        {**make_default_element("drawable"), "var_name": "BARCODE", "x": 0.0, "x_mode": "cur", "width": 56.0, "height": 8.0, "barcode_template": "$PartBarcode"},
        {**make_default_element("spacer"), "height": 2.0},
        {**make_default_element("cycle_end"), "cycle": "PROFILE_PARTS", "new_page_each": False},
    ]

    return [kp, sp_form, ms_form, gs_form, prof_form]


DEFAULT_SAMPLE_FORMS = _build_default_sample_forms()


# ================== ХРАНИЛИЩЕ ФОРМ И ПРАВА ДОСТУПА ПО ПОЛЬЗОВАТЕЛЮ ==================

def list_erp_usernames() -> list[str]:
    """Возвращает список имён пользователей из CCALC.ERP_USERS (или 7 базовых ролей)."""
    if _erp_load_users is not None:
        try:
            users = _erp_load_users(only_active=True)
            names = [clean_str(u.username) for u in users if clean_str(u.username)]
            if names:
                return names
        except Exception:
            pass
    return [row[0] for row in _ERP_DEFAULT_USERS]


def is_form_visible_for_user(form_def: dict[str, Any], username: str, is_admin: bool = False) -> bool:
    """Проверяет доступность (видимость) печатной формы для указанного пользователя."""
    if is_admin:
        return True
    allowed = form_def.get("allowed_users")
    if not allowed or "*" in allowed:
        return True
    u_low = clean_str(username).lower()
    if not u_low:
        return False
    return any(clean_str(x).lower() == u_low for x in allowed)


def ensure_print_forms_table(conn=None) -> bool:
    """Создаёт таблицу CCALC.PRINT_FORMS для хранения пользовательских печатных форм и прав."""
    if connect_db is None:
        return False
    own = conn is None
    try:
        if own:
            conn = connect_db(SRC_DB)
        with conn.cursor() as cur:
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`PRINT_FORMS` (
                    `form_id` VARCHAR(64) NOT NULL PRIMARY KEY,
                    `name` VARCHAR(160) NOT NULL,
                    `code` VARCHAR(32) NOT NULL DEFAULT '',
                    `category` VARCHAR(80) NOT NULL DEFAULT 'Пользовательские',
                    `description` VARCHAR(500) NOT NULL DEFAULT '',
                    `is_builtin` TINYINT(1) NOT NULL DEFAULT 0,
                    `allowed_users_json` TEXT NOT NULL,
                    `definition_json` MEDIUMTEXT NOT NULL,
                    `sort_order` INT NOT NULL DEFAULT 100,
                    `updated_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)
            conn.commit()
        return True
    except Exception:
        return False
    finally:
        if own and conn:
            try:
                conn.close()
            except Exception:
                pass


def _load_local_store(path: Path = LOCAL_STORE_PATH) -> list[dict[str, Any]]:
    if not path.is_file():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict) and x.get("id")]
    except Exception:
        pass
    return []


def _save_local_store(forms: list[dict[str, Any]], path: Path = LOCAL_STORE_PATH) -> None:
    try:
        path.write_text(json.dumps(forms, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def load_all_print_forms(local_path: Path = LOCAL_STORE_PATH, use_db: bool = True) -> list[dict[str, Any]]:
    """
    Загружает список печатных форм из CCALC.PRINT_FORMS (при наличии связи)
    или из локального JSON-хранилища; при первом запуске наполняет 5 образцами.
    """
    forms_by_id: dict[str, dict[str, Any]] = {}
    loaded_from_db = False

    if use_db and connect_db is not None:
        conn = None
        try:
            conn = connect_db(SRC_DB)
            if ensure_print_forms_table(conn):
                with conn.cursor(dictionary=True, buffered=True) as cur:
                    cur.execute(
                        f"SELECT form_id, allowed_users_json, definition_json "
                        f"FROM `{SRC_DB}`.`PRINT_FORMS` ORDER BY sort_order ASC, name ASC"
                    )
                    for row in cur.fetchall():
                        try:
                            fdef = json.loads(row["definition_json"])
                            fdef["id"] = clean_str(row["form_id"]) or fdef.get("id")
                            try:
                                fdef["allowed_users"] = json.loads(row["allowed_users_json"])
                            except Exception:
                                pass
                            forms_by_id[fdef["id"]] = fdef
                        except Exception:
                            continue
                loaded_from_db = True
        except Exception:
            loaded_from_db = False
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

    if not loaded_from_db:
        for fdef in _load_local_store(local_path):
            forms_by_id[fdef["id"]] = fdef

    added_defaults = False
    if not forms_by_id:
        for idx, sample in enumerate(DEFAULT_SAMPLE_FORMS):
            f_copy = copy.deepcopy(sample)
            f_copy["sort_order"] = (idx + 1) * 10
            forms_by_id[f_copy["id"]] = f_copy
            added_defaults = True

    forms = sorted(
        forms_by_id.values(),
        key=lambda f: (int(f.get("sort_order", 100)), clean_str(f.get("category")), clean_str(f.get("name"))),
    )
    if added_defaults:
        _save_local_store(forms, local_path)
        if loaded_from_db:
            for f in forms:
                save_print_form(f, local_path=local_path, use_db=True)
    return forms


def save_print_form(form_def: dict[str, Any], local_path: Path = LOCAL_STORE_PATH, use_db: bool = True) -> dict[str, Any]:
    """Сохраняет печатную форму и её права видимости в MySQL и в локальный JSON."""
    f = copy.deepcopy(form_def)
    if not clean_str(f.get("id")):
        f["id"] = f"custom_{uuid.uuid4().hex[:10]}"
    if "allowed_users" not in f or not isinstance(f["allowed_users"], list):
        f["allowed_users"] = ["*"]

    cur_local = _load_local_store(local_path)
    by_id = {x["id"]: x for x in cur_local}
    by_id[f["id"]] = f
    _save_local_store(list(by_id.values()), local_path)

    if use_db and connect_db is not None:
        conn = None
        try:
            conn = connect_db(SRC_DB)
            if ensure_print_forms_table(conn):
                with conn.cursor() as cur:
                    cur.execute(
                        f"""
                        INSERT INTO `{SRC_DB}`.`PRINT_FORMS`
                            (form_id, name, code, category, description, is_builtin,
                             allowed_users_json, definition_json, sort_order)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                        ON DUPLICATE KEY UPDATE
                            name = VALUES(name),
                            code = VALUES(code),
                            category = VALUES(category),
                            description = VALUES(description),
                            is_builtin = VALUES(is_builtin),
                            allowed_users_json = VALUES(allowed_users_json),
                            definition_json = VALUES(definition_json),
                            sort_order = VALUES(sort_order)
                        """,
                        (
                            f["id"],
                            clean_str(f.get("name"))[:160],
                            clean_str(f.get("code"))[:32],
                            clean_str(f.get("category") or "Пользовательские")[:80],
                            clean_str(f.get("description"))[:500],
                            1 if f.get("is_builtin") else 0,
                            json.dumps(f.get("allowed_users", ["*"]), ensure_ascii=False),
                            json.dumps(f, ensure_ascii=False),
                            int(f.get("sort_order", 100)),
                        ),
                    )
                    conn.commit()
        except Exception:
            pass
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass
    return f


def delete_print_form(form_id: str, local_path: Path = LOCAL_STORE_PATH, use_db: bool = True) -> None:
    """Удаляет печатную форму из MySQL и локального JSON."""
    cur_local = [x for x in _load_local_store(local_path) if x.get("id") != form_id]
    _save_local_store(cur_local, local_path)

    if use_db and connect_db is not None:
        conn = None
        try:
            conn = connect_db(SRC_DB)
            if ensure_print_forms_table(conn):
                with conn.cursor() as cur:
                    cur.execute(f"DELETE FROM `{SRC_DB}`.`PRINT_FORMS` WHERE form_id = %s", (form_id,))
                    conn.commit()
        except Exception:
            pass
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass


def clone_form_as_new(src_form: dict[str, Any], new_name: Optional[str] = None) -> dict[str, Any]:
    """Создаёт новую редактируемую форму по образцу существующей."""
    f = copy.deepcopy(src_form)
    f["id"] = f"custom_{uuid.uuid4().hex[:10]}"
    f["is_builtin"] = False
    f["name"] = new_name or f"{clean_str(src_form.get('name'))} (копия)"
    f["sort_order"] = 200
    return f


# ================== ЗАГРУЗКА ДАННЫХ (MYSQL + ДЕМО-РЕЖИМ) ==================

def _to_float(val, default=0.0) -> float:
    if val is None:
        return default
    try:
        return float(str(val).replace(",", ".").strip())
    except Exception:
        return default


def _to_int(val, default=0) -> int:
    try:
        return int(round(_to_float(val, float(default))))
    except Exception:
        return default


def _fmt_num(val, decimals=2) -> str:
    f = _to_float(val, 0.0)
    if decimals == 0:
        return str(int(round(f)))
    return f"{f:.{decimals}f}".replace(".", ",")


def _find_col(cols: list[str], exact: list[str], substr: list[str] = ()) -> Optional[str]:
    cmap = {c.strip().lower(): c for c in cols}
    for e in exact:
        if e.lower() in cmap:
            return cmap[e.lower()]
    for c in cols:
        cl = c.strip().lower()
        if any(s.lower() in cl for s in substr):
            return c
    return None


def build_demo_context(current_user: str = "Админ") -> dict[str, Any]:
    """Генерирует полный демонстрационный набор данных для тестирования всех 5 циклов и графики без БД."""
    def _rect(x0, y0, x1, y1):
        return f"{x0};{y0}|{x1};{y0}|{x1};{y1}|{x0};{y1}|"

    geom_k1 = {
        "konnum": 1, "konid": 1, "kolvo": 1, "color": "Антрац-сер.нар; # белый",
        "width_mm": 960, "height_mm": 1520,
        "parts": [
            {"RAMAID": 1, "OBJID": 1, "PROFILTYPE": 1, "MATNAME": "* Рама 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K1.1 Н", "ORIENT": "Н", "GEOMETRY": _rect(0, 0, 960, 60), "GEOMETRYB": "0;0|960;0|"},
            {"RAMAID": 1, "OBJID": 1, "PROFILTYPE": 1, "MATNAME": "* Рама 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K1.2 Л", "ORIENT": "Л", "GEOMETRY": _rect(0, 0, 60, 1520), "GEOMETRYB": "0;0|0;1520|"},
            {"RAMAID": 1, "OBJID": 1, "PROFILTYPE": 1, "MATNAME": "* Рама 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K1.3 В", "ORIENT": "В", "GEOMETRY": _rect(0, 1460, 960, 1520), "GEOMETRYB": "0;1520|960;1520|"},
            {"RAMAID": 1, "OBJID": 1, "PROFILTYPE": 1, "MATNAME": "* Рама 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K1.4 П", "ORIENT": "П", "GEOMETRY": _rect(900, 0, 960, 1520), "GEOMETRYB": "960;0|960;1520|"},
            {"RAMAID": 1, "OBJID": 2, "PROFILTYPE": 2, "MATNAME": "* Створка Z 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K1.5 Н", "ORIENT": "Н", "RUCHKA": 0, "GEOMETRY": _rect(52, 52, 908, 128), "GEOMETRYB": "52;52|908;52|"},
            {"RAMAID": 1, "OBJID": 2, "PROFILTYPE": 2, "MATNAME": "* Створка Z 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K1.6 Л", "ORIENT": "Л", "RUCHKA": 1, "GEOMETRY": _rect(52, 52, 128, 1468), "GEOMETRYB": "52;52|52;1468|"},
            {"RAMAID": 1, "OBJID": 2, "PROFILTYPE": 2, "MATNAME": "* Створка Z 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K1.7 В", "ORIENT": "В", "RUCHKA": 0, "GEOMETRY": _rect(52, 1392, 908, 1468), "GEOMETRYB": "52;1468|908;1468|"},
            {"RAMAID": 1, "OBJID": 2, "PROFILTYPE": 2, "MATNAME": "* Створка Z 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K1.8 П", "ORIENT": "П", "RUCHKA": 0, "GEOMETRY": _rect(832, 52, 908, 1468), "GEOMETRYB": "908;52|908;1468|"},
        ],
        "openings": [{"NAME": "VORNE", "TYPENAME": "П/О", "NAPRNAME": "Пр", "L": 848, "H": 1408, "CODE_DETAL": "K1.6"}],
        "infills": [{"RAMAID": 1, "SPNAME": "24 (4M1-16-4i)", "COLORNAME": "", "L": 758, "H": 1318, "KOLVO": 1}],
    }
    geom_k2 = {
        "konnum": 2, "konid": 2, "kolvo": 2, "color": "Антрац-сер.нар; # белый",
        "width_mm": 1560, "height_mm": 1520,
        "parts": [
            {"RAMAID": 1, "OBJID": 1, "PROFILTYPE": 1, "MATNAME": "* Рама 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.1 Н", "ORIENT": "Н", "GEOMETRY": _rect(0, 0, 1560, 60), "GEOMETRYB": "0;0|1560;0|"},
            {"RAMAID": 1, "OBJID": 1, "PROFILTYPE": 1, "MATNAME": "* Рама 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.2 Л", "ORIENT": "Л", "GEOMETRY": _rect(0, 0, 60, 1520), "GEOMETRYB": "0;0|0;1520|"},
            {"RAMAID": 1, "OBJID": 1, "PROFILTYPE": 1, "MATNAME": "* Рама 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.3 В", "ORIENT": "В", "GEOMETRY": _rect(0, 1460, 1560, 1520), "GEOMETRYB": "0;1520|1560;1520|"},
            {"RAMAID": 1, "OBJID": 1, "PROFILTYPE": 1, "MATNAME": "* Рама 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.4 П", "ORIENT": "П", "GEOMETRY": _rect(1500, 0, 1560, 1520), "GEOMETRYB": "1560;0|1560;1520|"},
            {"RAMAID": 1, "OBJID": 2, "PROFILTYPE": 3, "MATNAME": "* Импост 78", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.5", "ORIENT": "", "GEOMETRY": _rect(750, 60, 810, 1460), "GEOMETRYB": "780;60|780;1460|"},
            {"RAMAID": 1, "OBJID": 3, "PROFILTYPE": 2, "MATNAME": "* Створка Z 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.6 Н", "ORIENT": "Н", "RUCHKA": 0, "GEOMETRY": _rect(802, 52, 1508, 128), "GEOMETRYB": "802;52|1508;52|"},
            {"RAMAID": 1, "OBJID": 3, "PROFILTYPE": 2, "MATNAME": "* Створка Z 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.7 Л", "ORIENT": "Л", "RUCHKA": 1, "GEOMETRY": _rect(802, 52, 878, 1468), "GEOMETRYB": "802;52|802;1468|"},
            {"RAMAID": 1, "OBJID": 3, "PROFILTYPE": 2, "MATNAME": "* Створка Z 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.8 В", "ORIENT": "В", "RUCHKA": 0, "GEOMETRY": _rect(802, 1392, 1508, 1468), "GEOMETRYB": "802;1468|1508;1468|"},
            {"RAMAID": 1, "OBJID": 3, "PROFILTYPE": 2, "MATNAME": "* Створка Z 60", "MATCOLOR": "Антрацит", "CODE_DETAL": "K2.9 П", "ORIENT": "П", "RUCHKA": 0, "GEOMETRY": _rect(1432, 52, 1508, 1468), "GEOMETRYB": "1508;52|1508;1468|"},
        ],
        "openings": [{"NAME": "VORNE", "TYPENAME": "П/О", "NAPRNAME": "Пр", "L": 693, "H": 1408, "CODE_DETAL": "K2.7"}],
        "infills": [
            {"RAMAID": 1, "SPNAME": "24 (4M1-16-4i)", "COLORNAME": "", "L": 707, "H": 1422, "KOLVO": 1},
            {"RAMAID": 1, "SPNAME": "24 (4M1-16-4i)", "COLORNAME": "", "L": 603, "H": 1318, "KOLVO": 1},
        ],
    }

    constructions = [
        {
            "KonZakNum": "6-ГВ-С1-21", "KonNum": "1", "KonId": "1", "KonName": "Конструкция 1",
            "KonKolvo": "1", "KonWidth": "960", "KonHeight": "1520",
            "KonArea": "1,459", "KonAreaTotal": "1,459", "KonWeight": "42,5",
            "KonColor": "Антрац-сер.нар; # белый", "KonSeries": "ROSHAN 60", "KonProizvod": "ROSHAN",
            "KonPrim": "С-1, О-1 ГОСТ 30674-2023", "KonFurName": "VORNE Поворотно-откидная",
            "KonSealColor": "черный", "KonStapName": "Штапик 14,5 мм",
            "KonLockInfo": "", "KonHingeInfo": "",
            "_geom": geom_k1,
            "_furn_infill_rows": [
                {"ColName": "VORNE Поворотно-откидная (Пр)", "ColWidth": "848", "ColHeight": "1408", "ColQty": "1"},
                {"ColName": "24 (4M1-16-4i)", "ColWidth": "758", "ColHeight": "1318", "ColQty": "1"},
            ],
            "_dop_base3_rows": [
                {"ColName": "Подоконник 250 мм, # белый", "ColQty": "1,06", "ColUnit": "м/п."},
                {"ColName": "Профиль подставочный 30 мм", "ColQty": "0,96", "ColUnit": "м/п."},
            ],
        },
        {
            "KonZakNum": "6-ГВ-С1-21", "KonNum": "2", "KonId": "2", "KonName": "Конструкция 2",
            "KonKolvo": "2", "KonWidth": "1560", "KonHeight": "1520",
            "KonArea": "2,371", "KonAreaTotal": "4,742", "KonWeight": "68,4",
            "KonColor": "Антрац-сер.нар; # белый", "KonSeries": "ROSHAN 60", "KonProizvod": "ROSHAN",
            "KonPrim": "С-1, О-3 ГОСТ 30674-2023", "KonFurName": "VORNE Поворотно-откидная",
            "KonSealColor": "черный", "KonStapName": "Штапик 14,5 мм",
            "KonLockInfo": "", "KonHingeInfo": "",
            "_geom": geom_k2,
            "_furn_infill_rows": [
                {"ColName": "VORNE Поворотно-откидная (Пр)", "ColWidth": "693", "ColHeight": "1408", "ColQty": "2"},
                {"ColName": "24 (4M1-16-4i)", "ColWidth": "707", "ColHeight": "1422", "ColQty": "2"},
                {"ColName": "24 (4M1-16-4i)", "ColWidth": "603", "ColHeight": "1318", "ColQty": "2"},
            ],
            "_dop_base3_rows": [
                {"ColName": "Подоконник 250 мм, # белый", "ColQty": "3,32", "ColUnit": "м/п."},
                {"ColName": "Профиль подставочный 30 мм", "ColQty": "3,12", "ColUnit": "м/п."},
            ],
        },
    ]

    sp_list = [
        {"SpZakNum": "6-ГВ-С1-21", "SpKonNum": "К1", "SpFormula": "24 (4M1-16-4i)", "SpFormulaShort": "24-1К-i", "SpColor": "", "SpWidth": "758", "SpHeight": "1318", "SpArea": "1,00", "SpWeight": "20,0", "SpKolvo": "1", "SpShpros": "", "SpHarp": "1-01", "SpShipDate": "30.12", "SpCarNum": "3"},
        {"SpZakNum": "6-ГВ-С1-21", "SpKonNum": "К2", "SpFormula": "24 (4M1-16-4i)", "SpFormulaShort": "24-1К-i", "SpColor": "", "SpWidth": "707", "SpHeight": "1422", "SpArea": "2,01", "SpWeight": "40,2", "SpKolvo": "2", "SpShpros": "Ш", "SpHarp": "1-02..03", "SpShipDate": "30.12", "SpCarNum": "3"},
        {"SpZakNum": "6-ГВ-С1-21", "SpKonNum": "К2", "SpFormula": "24 (4M1-16-4i)", "SpFormulaShort": "24-1К-i", "SpColor": "", "SpWidth": "603", "SpHeight": "1318", "SpArea": "1,59", "SpWeight": "31,8", "SpKolvo": "2", "SpShpros": "", "SpHarp": "1-04..05", "SpShipDate": "30.12", "SpCarNum": "3"},
    ]

    moskit_list = [
        {"MsZakNum": "6-ГВ-С1-21", "MsKonNum": "1", "MsName": "Москитная сетка оконная (внутр.)", "MsColor": "Антрацит", "MsWidth": "820", "MsHeight": "1380", "MsCutWidth": "756", "MsCutHeight": "1316", "MsKolvo": "1", "MsType": "Оконная", "MsAdress": "пгт. Гвардейское, С-1", "MsShipDate": "30.12.2026"},
        {"MsZakNum": "6-ГВ-С1-21", "MsKonNum": "2", "MsName": "Москитная сетка оконная (внутр.)", "MsColor": "Антрацит", "MsWidth": "665", "MsHeight": "1380", "MsCutWidth": "601", "MsCutHeight": "1316", "MsKolvo": "2", "MsType": "Оконная", "MsAdress": "пгт. Гвардейское, С-1", "MsShipDate": "30.12.2026"},
    ]

    glass_sheets = [
        {
            "SheetNum": "1", "SheetTotal": "2", "SheetMaterial": "4M1 (прозрачное)",
            "SheetWidth": "3210", "SheetHeight": "2250", "SheetPiecesCount": "5",
            "SheetUsedArea": "4,60", "SheetWastePct": "36,3", "SheetRaskroiNum": "DEMO-1",
            "_sheet_w": 3210.0, "_sheet_h": 2250.0,
            "_pieces": [
                {"x": 20,   "y": 20,   "w": 758, "h": 1318, "label": "6-ГВ-С1-21 К1", "harp": "1-01", "zak": "6-ГВ-С1-21", "kon": "К1", "formula": "24 (4M1-16-4i)"},
                {"x": 784,  "y": 20,   "w": 707, "h": 1422, "label": "6-ГВ-С1-21 К2", "harp": "1-02", "zak": "6-ГВ-С1-21", "kon": "К2", "formula": "24 (4M1-16-4i)"},
                {"x": 1497, "y": 20,   "w": 707, "h": 1422, "label": "6-ГВ-С1-21 К2", "harp": "1-03", "zak": "6-ГВ-С1-21", "kon": "К2", "formula": "24 (4M1-16-4i)"},
                {"x": 2210, "y": 20,   "w": 603, "h": 1318, "label": "6-ГВ-С1-21 К2", "harp": "1-04", "zak": "6-ГВ-С1-21", "kon": "К2", "formula": "24 (4M1-16-4i)"},
                {"x": 20,   "y": 1450, "w": 1318,"h": 603,  "label": "6-ГВ-С1-21 К2", "harp": "1-05", "zak": "6-ГВ-С1-21", "kon": "К2", "formula": "24 (4M1-16-4i)"},
            ],
        },
        {
            "SheetNum": "2", "SheetTotal": "2", "SheetMaterial": "4i (энергосберегающее)",
            "SheetWidth": "3210", "SheetHeight": "2250", "SheetPiecesCount": "3",
            "SheetUsedArea": "2,76", "SheetWastePct": "61,8", "SheetRaskroiNum": "DEMO-1",
            "_sheet_w": 3210.0, "_sheet_h": 2250.0,
            "_pieces": [
                {"x": 20,   "y": 20, "w": 758, "h": 1318, "label": "6-ГВ-С1-21 К1", "harp": "1-01", "zak": "6-ГВ-С1-21", "kon": "К1", "formula": "24 (4M1-16-4i)"},
                {"x": 784,  "y": 20, "w": 707, "h": 1422, "label": "6-ГВ-С1-21 К2", "harp": "1-02", "zak": "6-ГВ-С1-21", "kon": "К2", "formula": "24 (4M1-16-4i)"},
                {"x": 1497, "y": 20, "w": 603, "h": 1318, "label": "6-ГВ-С1-21 К2", "harp": "1-04", "zak": "6-ГВ-С1-21", "kon": "К2", "formula": "24 (4M1-16-4i)"},
            ],
        },
    ]

    profile_parts = [
        {"PartZakNum": "6-ГВ-С1-21", "PartKonNum": "1", "PartBarIdx": "1", "PartBarLen": "6000", "PartRemMm": "1020", "PartMatArt": "554049/801", "PartMatName": "Рама 60 ROSHAN", "PartColor": "Антрацит", "PartType": "Рама", "PartCode": "K1.1 Н", "PartLength": "966", "PartAngleL": "45", "PartAngleR": "45", "PartBarcode": "162054981111110", "PartOrient": "Н", "PartWorks": ""},
        {"PartZakNum": "6-ГВ-С1-21", "PartKonNum": "1", "PartBarIdx": "1", "PartBarLen": "6000", "PartRemMm": "1020", "PartMatArt": "554049/801", "PartMatName": "Рама 60 ROSHAN", "PartColor": "Антрацит", "PartType": "Рама", "PartCode": "K1.2 Л", "PartLength": "1526", "PartAngleL": "45", "PartAngleR": "45", "PartBarcode": "162054981112110", "PartOrient": "Л", "PartWorks": ""},
        {"PartZakNum": "6-ГВ-С1-21", "PartKonNum": "2", "PartBarIdx": "1", "PartBarLen": "6000", "PartRemMm": "1020", "PartMatArt": "554049/801", "PartMatName": "Рама 60 ROSHAN", "PartColor": "Антрацит", "PartType": "Рама", "PartCode": "K2.1 Н", "PartLength": "1566", "PartAngleL": "45", "PartAngleR": "45", "PartBarcode": "162054981211110", "PartOrient": "Н", "PartWorks": "W0301:783"},
        {"PartZakNum": "6-ГВ-С1-21", "PartKonNum": "2", "PartBarIdx": "2", "PartBarLen": "6000", "PartRemMm": "1480", "PartMatArt": "554022/801", "PartMatName": "Импост 78 ROSHAN", "PartColor": "Антрацит", "PartType": "Импост", "PartCode": "K2.5", "PartLength": "1400", "PartAngleL": "90", "PartAngleR": "90", "PartBarcode": "162054981215110", "PartOrient": "V", "PartWorks": ""},
    ]

    now = datetime.now()
    globals_vars = {
        "PrintDate": now.strftime("%d.%m.%Y"),
        "PrintDateTime": now.strftime("%d.%m.%Y %H:%M"),
        "CurrentUser": current_user,
        "RaskroiNum": "DEMO-1",
        "ZakazNum": "6-ГВ-С1-21",
        "ZakazId": "205498",
        "ZakazAdress": "ООО «Норд-Сервис-Шипинг», пгт. Гвардейское 2 очередь, С-1, 2 этаж",
        "ZakazProizvod": "ROSHAN",
        "ZakazSeries": "ROSHAN 60",
        "ZakazColor": "Антрац-сер.нар(цв.ADO ST508); # белый",
        "ZakazIsArka": "Нет",
        "ZakazIsDoor": "Нет",
        "ZakazHasStulp": "Нет",
        "ZakazSealColor": "черный",
        "ZakazFurName": "VORNE",
        "ZakazKonCount": "3",
        "ZakazTotalArea": "6,201",
        "ZakazTotalGlassArea": "4,600",
        "ZakazTotalWeight": "179,3",
        "ZakazPrimAll": "С-1, О-1, О-3 ГОСТ 30674-2023",
        "List1Zayavka": "142",
        "List1DateZay": "09.12.2026",
        "List1DateShip": "30.12.2026",
        "List1CarNum": "3",
        "List1Prof": "ROSHAN",
        "List1Series": "ROSHAN 60",
        "List1Color": "Антрац-сер.нар; # белый",
        "List1Plosh": "6,20",
        "List1Comment": "2 очередь, С-1, 2 этаж (демо-данные)",
        "List11DateShip": "30.12.2026",
        "List11CarNum": "3",
    }

    return {
        "is_demo": True,
        "globals": globals_vars,
        "cycles": {
            "CONSTRUCTIONS": constructions,
            "SP": sp_list,
            "MOSKIT": moskit_list,
            "GLASS_SHEETS": glass_sheets,
            "PROFILE_PARTS": profile_parts,
        },
    }


def fetch_available_orders_and_raskrois(limit: int = 80) -> tuple[list[str], list[str]]:
    """Загружает последние заказы (из BASE1/LIST11) и номера раскроев (из RASKROI) для тестового UI."""
    if connect_db is None:
        return [], []
    zaks: list[str] = []
    raskrois: list[str] = []
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(buffered=True) as cur:
            try:
                cur.execute(f"SELECT DISTINCT ZAKNUM FROM `{SRC_DB}`.`BASE1` WHERE ZAKNUM IS NOT NULL ORDER BY id DESC LIMIT %s", (limit,))
                zaks = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]
            except Exception:
                try:
                    cur.execute(f"SELECT DISTINCT ZAKNUM FROM `{SRC_DB}`.`BASE4` WHERE ZAKNUM IS NOT NULL ORDER BY ZAKNUM DESC LIMIT %s", (limit,))
                    zaks = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]
                except Exception:
                    pass
            try:
                cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'RASKROI'")
                if cur.fetchone():
                    cur.execute(
                        f"SELECT DISTINCT RASKROI_NUM FROM `{SRC_DB}`.`RASKROI` "
                        f"WHERE RASKROI_NUM IS NOT NULL ORDER BY RASKROI_NUM DESC LIMIT %s",
                        (limit,),
                    )
                    raskrois = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]
            except Exception:
                pass
    except Exception:
        pass
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass
    return zaks, raskrois


def load_print_context_from_db(
    zaknums: Optional[list[str]] = None,
    raskroi_num: Optional[str] = None,
    current_user: str = "Админ",
) -> dict[str, Any]:
    """
    Собирает полный контекст переменных и всех 5 циклов из реальной БД MySQL
    (BASE1, BASE3, BASE4, BASE6, BASE7, BASE8, BASE10, BASE14, LIST1, LIST11, RASKROI, GLASS_RASKROI).
    """
    if connect_db is None:
        return build_demo_context(current_user=current_user)

    clean_zaks = [clean_str(z) for z in (zaknums or []) if clean_str(z)]
    rnum_str = clean_str(raskroi_num)
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            rask_rows = []
            if rnum_str:
                try:
                    cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'RASKROI'")
                    if cur.fetchone():
                        cur.execute(
                            f"SELECT * FROM `{SRC_DB}`.`RASKROI` WHERE RASKROI_NUM = %s ORDER BY BAR_INDEX ASC, id ASC",
                            (rnum_str,),
                        )
                        rask_rows = cur.fetchall() or []
                        if not clean_zaks:
                            clean_zaks = list(dict.fromkeys(clean_str(r.get("ZAKNUM")) for r in rask_rows if clean_str(r.get("ZAKNUM"))))
                except Exception:
                    rask_rows = []

            if not clean_zaks:
                return build_demo_context(current_user=current_user)

            ph = ", ".join(["%s"] * len(clean_zaks))
            t_zaks = tuple(clean_zaks)
            primary_zak = clean_zaks[0]

            b1_by_zak: dict[str, dict] = {}
            try:
                cur.execute(f"SELECT * FROM `{SRC_DB}`.`BASE1` WHERE ZAKNUM IN ({ph})", t_zaks)
                for r in cur.fetchall():
                    zk = clean_str(r.get("ZAKNUM"))
                    if zk:
                        b1_by_zak[zk] = r
            except Exception:
                pass
            b1 = b1_by_zak.get(primary_zak, {})

            l1_by_zak: dict[str, dict] = {}
            l11_by_zak: dict[str, dict] = {}
            for tbl, target_map in (("LIST1", l1_by_zak), ("LIST11", l11_by_zak)):
                try:
                    cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE %s", (tbl,))
                    if not cur.fetchone():
                        continue
                    cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`{tbl}`")
                    cols = [r["Field"] for r in cur.fetchall()]
                    c_zak = _find_col(cols, ["Заказчи", "Заказчик", "ZAKNUM"], ["заказч", "zak"])
                    if not c_zak:
                        continue
                    cur.execute(f"SELECT * FROM `{SRC_DB}`.`{tbl}` WHERE `{c_zak}` IN ({ph})", t_zaks)
                    for r in cur.fetchall():
                        zk = clean_str(r.get(c_zak))
                        if zk:
                            target_map[zk] = r
                except Exception:
                    pass

            def _pick_list_val(row_dict: dict, exact: list[str], substr: list[str] = ()) -> Any:
                if not row_dict:
                    return None
                c = _find_col(list(row_dict.keys()), exact, substr)
                return row_dict.get(c) if c else None

            l1 = l1_by_zak.get(primary_zak, {})
            l11 = l11_by_zak.get(primary_zak, {})

            l11_ship = format_date_obj(parse_db_date(_pick_list_val(l11, ["Дата отгрузки"], ["отгруз"])))
            l1_ship = format_date_obj(parse_db_date(_pick_list_val(l1, ["Дата отгрузки"], ["отгруз"])))
            l11_car = clean_str(_pick_list_val(l11, ["Отливы", "Машина"], ["машин"]))
            l1_car = clean_str(_pick_list_val(l1, ["Отливы", "Машина"], ["машин"]))
            l1_zay = clean_str(_pick_list_val(l1, ["заявка", "Заявка"], ["заявк"]))
            l1_dzay = format_date_obj(parse_db_date(_pick_list_val(l11, ["дата заявки", "Дата заявки"], ["дата заяв"]) or _pick_list_val(l1, ["дата заявки", "Дата заявки"], ["дата заяв"])))

            b4_rows = []
            try:
                cur.execute(f"SELECT * FROM `{SRC_DB}`.`BASE4` WHERE ZAKNUM IN ({ph}) ORDER BY ZAKNUM, KONNUM, KONID", t_zaks)
                b4_rows = cur.fetchall() or []
            except Exception:
                pass

            b8_by_kon: dict[tuple[str, int], list[dict]] = {}
            try:
                cur.execute(f"SELECT * FROM `{SRC_DB}`.`BASE8` WHERE ZAKNUM IN ({ph})", t_zaks)
                for r in cur.fetchall():
                    zk = clean_str(r.get("ZAKNUM"))
                    kn = _to_int(r.get("KONNUM") or r.get("KONID"))
                    b8_by_kon.setdefault((zk, kn), []).append(r)
            except Exception:
                pass

            b6_rows = []
            b6_by_kon: dict[tuple[str, int], list[dict]] = {}
            try:
                cur.execute(f"SELECT * FROM `{SRC_DB}`.`BASE6` WHERE ZAKNUM IN ({ph}) ORDER BY ZAKNUM, KONNUM, KONID", t_zaks)
                b6_rows = cur.fetchall() or []
                for r in b6_rows:
                    zk = clean_str(r.get("ZAKNUM"))
                    kn = _to_int(r.get("KONNUM") or r.get("KONID"))
                    b6_by_kon.setdefault((zk, kn), []).append(r)
            except Exception:
                pass

            b3_by_kon: dict[tuple[str, int], list[dict]] = {}
            try:
                cur.execute(f"SELECT * FROM `{SRC_DB}`.`BASE3` WHERE ZAKNUM IN ({ph})", t_zaks)
                for r in cur.fetchall():
                    zk = clean_str(r.get("ZAKNUM"))
                    kn = _to_int(r.get("KONNUM") or r.get("KONID"))
                    b3_by_kon.setdefault((zk, kn), []).append(r)
            except Exception:
                pass

            b14_by_kon: dict[tuple[str, int], list[dict]] = {}
            try:
                cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'BASE14'")
                if cur.fetchone():
                    cur.execute(f"SELECT * FROM `{SRC_DB}`.`BASE14` WHERE ZAKNUM IN ({ph})", t_zaks)
                    for r in cur.fetchall():
                        zk = clean_str(r.get("ZAKNUM"))
                        kn = _to_int(r.get("KONNUM") or r.get("KONID"))
                        b14_by_kon.setdefault((zk, kn), []).append(r)
            except Exception:
                pass

            geom_by_kon: dict[tuple[str, int], dict] = {}
            if _cp_mod is not None:
                for zk in clean_zaks[:15]:
                    try:
                        for item in _cp_mod.fetch_order_constructions_geometry(zk):
                            kn = _to_int(item.get("konnum") or item.get("konid"))
                            geom_by_kon[(zk, kn)] = item
                    except Exception:
                        pass

            constructions = []
            tot_kon_cnt = 0
            tot_area = 0.0
            tot_glass_area = 0.0
            tot_weight = 0.0
            all_prims = []

            for r4 in b4_rows:
                zk = clean_str(r4.get("ZAKNUM"))
                kn = _to_int(r4.get("KONNUM") or r4.get("KONID"))
                kid = _to_int(r4.get("KONID") or kn)
                kolvo = max(1, _to_int(r4.get("KOLVO"), 1))
                pl_tot = _to_float(r4.get("PLMKV"), 0.0)
                pl_one = pl_tot / kolvo if kolvo > 0 else pl_tot
                ves = _to_float(r4.get("VES"), 0.0)
                pl_sp = _to_float(r4.get("PLMKVSTEKL"), 0.0)
                prim = clean_str(r4.get("PRIMPROIZV"))

                tot_kon_cnt += kolvo
                tot_area += pl_tot
                tot_glass_area += pl_sp
                tot_weight += ves
                if prim and prim not in all_prims:
                    all_prims.append(prim)

                geom = geom_by_kon.get((zk, kn)) or geom_by_kon.get((zk, kid))
                w_mm = _to_float((geom or {}).get("width_mm") or r4.get("L"), 0.0)
                h_mm = _to_float((geom or {}).get("height_mm") or r4.get("H"), 0.0)
                if (w_mm <= 0 or h_mm <= 0) and geom and geom.get("parts"):
                    xs, ys = [], []
                    for pt_row in geom["parts"]:
                        for tok in clean_str(pt_row.get("GEOMETRY")).split("|"):
                            if ";" in tok:
                                a, b = tok.split(";", 1)
                                xs.append(_to_float(a)); ys.append(_to_float(b))
                    if xs and ys:
                        w_mm, h_mm = max(xs) - min(xs), max(ys) - min(ys)

                furn_rows = b8_by_kon.get((zk, kn)) or b8_by_kon.get((zk, kid)) or []
                inf_rows = b6_by_kon.get((zk, kn)) or b6_by_kon.get((zk, kid)) or []
                dop_rows = b3_by_kon.get((zk, kn)) or b3_by_kon.get((zk, kid)) or []
                b14_rows = b14_by_kon.get((zk, kn)) or b14_by_kon.get((zk, kid)) or []

                furn_infill_tbl = []
                fur_names = []
                for f8 in furn_rows:
                    fn = clean_str(f8.get("NAME")).lstrip("*").strip()
                    ft = clean_str(f8.get("TYPENAME") or f8.get("TypeName"))
                    fnp = clean_str(f8.get("NAPRNAME"))
                    lbl = " ".join(x for x in (fn, ft, fnp) if x)
                    if fn and fn not in fur_names:
                        fur_names.append(fn)
                    furn_infill_tbl.append({
                        "ColName": lbl,
                        "ColWidth": _fmt_num(f8.get("L"), 0) if _to_float(f8.get("L")) > 0 else "",
                        "ColHeight": _fmt_num(f8.get("H"), 0) if _to_float(f8.get("H")) > 0 else "",
                        "ColQty": str(kolvo),
                    })
                for sp6 in inf_rows:
                    spn = clean_str(sp6.get("SPNAME")).lstrip("*").strip()
                    furn_infill_tbl.append({
                        "ColName": spn,
                        "ColWidth": _fmt_num(sp6.get("L"), 0),
                        "ColHeight": _fmt_num(sp6.get("H"), 0),
                        "ColQty": _fmt_num(sp6.get("KOLVO"), 0),
                    })

                dop_tbl = []
                for d3 in dop_rows:
                    mn = clean_str(d3.get("MATNAME")).lstrip("*").strip()
                    ml = mn.lower()
                    if any(k in ml for k in ("подокон", "подставоч", "отлив", "козыр", "добор", "соединит", "моск", "нащельн")):
                        q3 = _to_float(d3.get("KOLVOCLEAR") if d3.get("KOLVOCLEAR") is not None else d3.get("KOLVO"), 0.0)
                        if q3 > 0:
                            dop_tbl.append({
                                "ColName": mn,
                                "ColQty": _fmt_num(q3, 2),
                                "ColUnit": clean_str(d3.get("EDIZM")),
                            })

                seal_col = ""
                lock_list, hinge_list = [], []
                for r14 in b14_rows:
                    mn14 = clean_str(r14.get("MATNAME")).lstrip("*").strip()
                    ml14 = mn14.lower()
                    art14 = clean_str(r14.get("MATART") or r14.get("ART"))
                    col14 = clean_str(r14.get("MATCOLOR"))
                    if not seal_col and "уплотн" in ml14 and col14:
                        seal_col = col14
                    if "замок" in ml14 and not any(ex in ml14 for ex in ("планк", "ответн", "цилиндр", "ключ", "винт", "саморез")):
                        s_l = f"{art14} {mn14}".strip()
                        if s_l not in lock_list:
                            lock_list.append(s_l)
                    if "петл" in ml14 and "двер" in ml14 and not any(ex in ml14 for ex in ("накладк", "м/с", "моск", "винт")):
                        s_h = " ".join(x for x in (art14, mn14, col14) if x)
                        if s_h not in hinge_list:
                            hinge_list.append(s_h)

                b1_k = b1_by_zak.get(zk, {})
                constructions.append({
                    "KonZakNum": zk,
                    "KonNum": str(kn),
                    "KonId": str(kid),
                    "KonName": clean_str(r4.get("KONNAME")) or f"Конструкция {kn}",
                    "KonKolvo": str(kolvo),
                    "KonWidth": _fmt_num(w_mm, 0),
                    "KonHeight": _fmt_num(h_mm, 0),
                    "KonArea": _fmt_num(pl_one, 3),
                    "KonAreaTotal": _fmt_num(pl_tot, 3),
                    "KonWeight": _fmt_num(ves, 1),
                    "KonColor": clean_str(r4.get("COLOR")) or clean_str(b1_k.get("COLORNAME")),
                    "KonSeries": clean_str(b1_k.get("SERIES")),
                    "KonProizvod": clean_str(_pick_list_val(l1_by_zak.get(zk, {}), ["Проф"], ["проф"]) or b1_k.get("PROIZVOD")),
                    "KonPrim": prim,
                    "KonFurName": ", ".join(fur_names),
                    "KonSealColor": seal_col or "черный",
                    "KonStapName": "",
                    "KonLockInfo": "; ".join(lock_list),
                    "KonHingeInfo": "; ".join(hinge_list),
                    "_geom": geom,
                    "_furn_infill_rows": furn_infill_tbl,
                    "_dop_base3_rows": dop_tbl,
                })

            sp_list = []
            for r6 in b6_rows:
                zk = clean_str(r6.get("ZAKNUM"))
                kn = _to_int(r6.get("KONNUM") or r6.get("KONID"))
                spn = clean_str(r6.get("SPNAME")).lstrip("*").strip()
                sh_flag = "Ш" if clean_str(r6.get("SHPROSS") or r6.get("SHPROS")) not in ("", "0", "0.0") else ""
                l11_z = l11_by_zak.get(zk, {})
                sp_list.append({
                    "SpZakNum": zk,
                    "SpKonNum": f"К{kn}",
                    "SpFormula": spn,
                    "SpFormulaShort": spn[:24],
                    "SpColor": clean_str(r6.get("COLORNAME")),
                    "SpWidth": _fmt_num(r6.get("L"), 0),
                    "SpHeight": _fmt_num(r6.get("H"), 0),
                    "SpArea": _fmt_num(r6.get("PLMKV"), 2),
                    "SpWeight": _fmt_num(r6.get("VES"), 1),
                    "SpKolvo": _fmt_num(r6.get("KOLVO"), 0),
                    "SpShpros": sh_flag,
                    "SpHarp": "",
                    "SpShipDate": format_date_obj(parse_db_date(_pick_list_val(l11_z, ["Дата отгрузки"], ["отгруз"]))),
                    "SpCarNum": clean_str(_pick_list_val(l11_z, ["Отливы", "Машина"], ["машин"])),
                })

            moskit_list = []
            try:
                cur.execute(f"SELECT * FROM `{SRC_DB}`.`BASE10` WHERE ZAKNUM IN ({ph}) ORDER BY ZAKNUM, KONNUM, KONID", t_zaks)
                for r10 in cur.fetchall():
                    zk = clean_str(r10.get("ZAKNUM"))
                    kn = _to_int(r10.get("KONNUM") or r10.get("KONID"))
                    nm = clean_str(r10.get("NAME")).lstrip("*").strip()
                    is_door_ms = "двер" in nm.lower()
                    deduct = 50.0 if is_door_ms else 64.0
                    lv = _to_float(r10.get("L"), 0.0)
                    hv = _to_float(r10.get("H"), 0.0)
                    l11_z = l11_by_zak.get(zk, {})
                    moskit_list.append({
                        "MsZakNum": zk,
                        "MsKonNum": str(kn),
                        "MsName": nm,
                        "MsColor": clean_str(r10.get("COLORNAME")),
                        "MsWidth": _fmt_num(lv, 0),
                        "MsHeight": _fmt_num(hv, 0),
                        "MsCutWidth": _fmt_num(max(0.0, lv - deduct), 0),
                        "MsCutHeight": _fmt_num(max(0.0, hv - deduct), 0),
                        "MsKolvo": _fmt_num(r10.get("KOLVO"), 0),
                        "MsType": "Дверная" if is_door_ms else "Оконная",
                        "MsAdress": clean_str(b1_by_zak.get(zk, {}).get("ADRESS")),
                        "MsShipDate": format_date_obj(parse_db_date(_pick_list_val(l11_z, ["Дата отгрузки"], ["отгруз"]))),
                    })
            except Exception:
                pass

            glass_sheets = []
            if rnum_str and _gpf_mod is not None:
                try:
                    _hdr_g, raw_sheets = _gpf_mod.fetch_saved_glass_sheets(rnum_str)
                    tot_sh = len(raw_sheets or [])
                    for idx_s, sh in enumerate(raw_sheets or [], start=1):
                        sw = _to_float(sh.get("sheet_w") or sh.get("SHEET_W"), 3210.0)
                        sh_h = _to_float(sh.get("sheet_h") or sh.get("SHEET_H"), 2250.0)
                        pcs = sh.get("pieces") or []
                        used_m2 = sum(_to_float(p.get("w")) * _to_float(p.get("h")) / 1_000_000.0 for p in pcs)
                        sheet_m2 = max(0.01, sw * sh_h / 1_000_000.0)
                        waste_pct = max(0.0, (1.0 - used_m2 / sheet_m2) * 100.0)
                        glass_sheets.append({
                            "SheetNum": str(sh.get("sheet_idx") or idx_s),
                            "SheetTotal": str(tot_sh),
                            "SheetMaterial": clean_str(sh.get("material") or sh.get("glass_code")),
                            "SheetWidth": _fmt_num(sw, 0),
                            "SheetHeight": _fmt_num(sh_h, 0),
                            "SheetPiecesCount": str(len(pcs)),
                            "SheetUsedArea": _fmt_num(used_m2, 2),
                            "SheetWastePct": _fmt_num(waste_pct, 1),
                            "SheetRaskroiNum": rnum_str,
                            "_sheet_w": sw,
                            "_sheet_h": sh_h,
                            "_pieces": [
                                {
                                    "x": _to_float(p.get("x")), "y": _to_float(p.get("y")),
                                    "w": _to_float(p.get("w")), "h": _to_float(p.get("h")),
                                    "label": f"{clean_str(p.get('zaknum'))} {clean_str(p.get('konnum'))}".strip(),
                                    "harp": clean_str(p.get("harp") or p.get("harp_label")),
                                    "zak": clean_str(p.get("zaknum")),
                                    "kon": clean_str(p.get("konnum")),
                                    "formula": clean_str(p.get("spname")),
                                }
                                for p in pcs
                            ],
                        })
                except Exception:
                    pass

            profile_parts = []
            ptype_names = {1: "Рама", 2: "Створка", 3: "Импост"}
            if rask_rows:
                for rr in rask_rows:
                    pt = _to_int(rr.get("PROFILTYPE"))
                    profile_parts.append({
                        "PartZakNum": clean_str(rr.get("ZAKNUM")),
                        "PartKonNum": str(_to_int(rr.get("KONNUM") or rr.get("KONID"))),
                        "PartBarIdx": str(_to_int(rr.get("BAR_INDEX"), 1)),
                        "PartBarLen": _fmt_num(rr.get("BAR_LENGTH"), 0),
                        "PartRemMm": _fmt_num(rr.get("REM_MM"), 0),
                        "PartMatArt": clean_str(rr.get("MATART")),
                        "PartMatName": clean_str(rr.get("MATNAME")).lstrip("*").strip(),
                        "PartColor": clean_str(rr.get("MATCOLOR")),
                        "PartType": ptype_names.get(pt, str(pt)),
                        "PartCode": clean_str(rr.get("CODE_DETAL")),
                        "PartLength": _fmt_num(rr.get("PART_LENGTH"), 0),
                        "PartAngleL": str(_to_int(rr.get("ANGLE_L"), 45)),
                        "PartAngleR": str(_to_int(rr.get("ANGLE_R"), 45)),
                        "PartBarcode": clean_str(rr.get("BARCODE")),
                        "PartOrient": "",
                        "PartWorks": clean_str(rr.get("WORKS_JSON"))[:40],
                    })
            else:
                try:
                    cur.execute(
                        f"SELECT ZAKNUM, KONNUM, KONID, PROFILTYPE, MATART, MATNAME, MATCOLOR, "
                        f"       CODE_DETAL, LENGTH, ANGLE_L, ANGLE_R, BARCODE, ORIENT "
                        f"FROM `{SRC_DB}`.`BASE7` "
                        f"WHERE ZAKNUM IN ({ph}) AND PROFILTYPE IN (1, 2, 3) "
                        f"  AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%%уплотн%%' "
                        f"  AND LOWER(COALESCE(RAZDEL, '')) != 'остекление' "
                        f"  AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%%шпрос%%' "
                        f"ORDER BY ZAKNUM, KONNUM, ELEMID LIMIT 300",
                        t_zaks,
                    )
                    for rr in cur.fetchall():
                        pt = _to_int(rr.get("PROFILTYPE"))
                        profile_parts.append({
                            "PartZakNum": clean_str(rr.get("ZAKNUM")),
                            "PartKonNum": str(_to_int(rr.get("KONNUM") or rr.get("KONID"))),
                            "PartBarIdx": "—",
                            "PartBarLen": "6000",
                            "PartRemMm": "—",
                            "PartMatArt": clean_str(rr.get("MATART")),
                            "PartMatName": clean_str(rr.get("MATNAME")).lstrip("*").strip(),
                            "PartColor": clean_str(rr.get("MATCOLOR")),
                            "PartType": ptype_names.get(pt, str(pt)),
                            "PartCode": clean_str(rr.get("CODE_DETAL")),
                            "PartLength": _fmt_num(rr.get("LENGTH"), 0),
                            "PartAngleL": str(_to_int(rr.get("ANGLE_L"), 45)),
                            "PartAngleR": str(_to_int(rr.get("ANGLE_R"), 45)),
                            "PartBarcode": clean_str(rr.get("BARCODE")),
                            "PartOrient": clean_str(rr.get("ORIENT")),
                            "PartWorks": "",
                        })
                except Exception:
                    pass

            now = datetime.now()
            globals_vars = {
                "PrintDate": now.strftime("%d.%m.%Y"),
                "PrintDateTime": now.strftime("%d.%m.%Y %H:%M"),
                "CurrentUser": current_user,
                "RaskroiNum": rnum_str or l1_zay or primary_zak,
                "ZakazNum": ", ".join(clean_zaks[:5]) + ("..." if len(clean_zaks) > 5 else ""),
                "ZakazId": clean_str(b1.get("ZAKID")),
                "ZakazAdress": clean_str(b1.get("ADRESS")),
                "ZakazProizvod": clean_str(_pick_list_val(l1, ["Проф"], ["проф"]) or b1.get("PROIZVOD")),
                "ZakazSeries": clean_str(b1.get("SERIES")),
                "ZakazColor": clean_str(b1.get("COLORNAME")),
                "ZakazIsArka": "Да" if _to_int(b1.get("KONISARKA")) else "Нет",
                "ZakazIsDoor": "Да" if _to_int(b1.get("KONISDOOR")) else "Нет",
                "ZakazHasStulp": "Да" if _to_int(b1.get("KONHASSTLP")) else "Нет",
                "ZakazSealColor": constructions[0]["KonSealColor"] if constructions else "",
                "ZakazFurName": constructions[0]["KonFurName"] if constructions else "",
                "ZakazKonCount": str(tot_kon_cnt),
                "ZakazTotalArea": _fmt_num(tot_area, 3),
                "ZakazTotalGlassArea": _fmt_num(tot_glass_area, 3),
                "ZakazTotalWeight": _fmt_num(tot_weight, 1),
                "ZakazPrimAll": "; ".join(all_prims[:4]),
                "List1Zayavka": l1_zay,
                "List1DateZay": l1_dzay,
                "List1DateShip": l11_ship or l1_ship,
                "List1CarNum": l11_car or l1_car,
                "List1Prof": clean_str(_pick_list_val(l1, ["Проф"], ["проф"])),
                "List1Series": clean_str(_pick_list_val(l1, ["Серия"], ["сери"]) or b1.get("SERIES")),
                "List1Color": clean_str(_pick_list_val(l1, ["Цвет"], ["цвет"]) or b1.get("COLORNAME")),
                "List1Plosh": _fmt_num(_pick_list_val(l1, ["мкв", "Площадь"], ["мкв", "площ"]), 2),
                "List1Comment": clean_str(_pick_list_val(l1, ["комент", "Примечание"], ["комент", "прим"])),
                "List11DateShip": l11_ship,
                "List11CarNum": l11_car,
            }

            return {
                "is_demo": False,
                "globals": globals_vars,
                "cycles": {
                    "CONSTRUCTIONS": constructions,
                    "SP": sp_list,
                    "MOSKIT": moskit_list,
                    "GLASS_SHEETS": glass_sheets,
                    "PROFILE_PARTS": profile_parts,
                },
            }
    except Exception:
        return build_demo_context(current_user=current_user)
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================== ВЕКТОРНЫЙ PDF-РЕНДЕРЕР ПЕЧАТНОЙ ФОРМЫ (REPORTLAB) ==================

_FONTS_REGISTERED = False
_FONT_FAMILY = ("Helvetica", "Helvetica-Bold", "Helvetica-Oblique", "Helvetica-BoldOblique")


def ensure_pdf_fonts() -> tuple[str, str, str, str]:
    """Регистрирует кириллические TTF-шрифты (Arial / LiberationSans / DejaVuSans)."""
    global _FONTS_REGISTERED, _FONT_FAMILY
    if _FONTS_REGISTERED or not HAS_REPORTLAB:
        return _FONT_FAMILY

    candidates = [
        (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf",
         r"C:\Windows\Fonts\ariali.ttf", r"C:\Windows\Fonts\arialbi.ttf"),
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-BoldItalic.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-BoldOblique.ttf"),
    ]
    for reg_p, bold_p, ital_p, bi_p in candidates:
        if os.path.isfile(reg_p):
            try:
                pdfmetrics.registerFont(TTFont("PF_Reg", reg_p))
                b_name = "PF_Bold" if os.path.isfile(bold_p) else "PF_Reg"
                if os.path.isfile(bold_p):
                    pdfmetrics.registerFont(TTFont("PF_Bold", bold_p))
                i_name = "PF_Ital" if os.path.isfile(ital_p) else "PF_Reg"
                if os.path.isfile(ital_p):
                    pdfmetrics.registerFont(TTFont("PF_Ital", ital_p))
                bi_name = "PF_BI" if os.path.isfile(bi_p) else b_name
                if os.path.isfile(bi_p):
                    pdfmetrics.registerFont(TTFont("PF_BI", bi_p))
                _FONT_FAMILY = ("PF_Reg", b_name, i_name, bi_name)
                _FONTS_REGISTERED = True
                return _FONT_FAMILY
            except Exception:
                continue

    _FONTS_REGISTERED = True
    return _FONT_FAMILY


def _pick_rl_font(bold: bool = False, italic: bool = False) -> str:
    reg, bld, itl, bi = ensure_pdf_fonts()
    if bold and italic:
        return bi
    if bold:
        return bld
    if italic:
        return itl
    return reg


_VAR_RE = re.compile(r"\$([A-Za-z0-9_]+)")


def substitute_vars(template: str, scope_vars: dict[str, Any]) -> str:
    """Подставляет $ИмяПеременной из текущего словаря переменных (регистронезависимо)."""
    if not template:
        return ""
    lower_map = {k.lower(): v for k, v in scope_vars.items()}

    def _repl(m):
        key = m.group(1)
        if key in scope_vars:
            val = scope_vars[key]
        elif key.lower() in lower_map:
            val = lower_map[key.lower()]
        else:
            return ""
        return "" if val is None else str(val)

    return _VAR_RE.sub(_repl, str(template))


def eval_condition(cond_str: str, scope_vars: dict[str, Any]) -> bool:
    """
    Проверяет условие видимости элемента:
      - пусто -> True
      - '$KonLockInfo' -> True, если значение непустое и не '0'/'Нет'
      - '$KonKolvo > 1' / '$Var == текст' / '$Var != текст'
    """
    c = clean_str(cond_str)
    if not c:
        return True
    for op in ("!=", "==", ">=", "<=", ">", "<"):
        if op in c:
            left_s, right_s = c.split(op, 1)
            lv = substitute_vars(left_s.strip(), scope_vars).strip().strip("\"'")
            rv = substitute_vars(right_s.strip(), scope_vars).strip().strip("\"'")
            if op in (">=", "<=", ">", "<"):
                lf, rf = _to_float(lv, 0.0), _to_float(rv, 0.0)
                return {">=": lf >= rf, "<=": lf <= rf, ">": lf > rf, "<": lf < rf}[op]
            return (lv.lower() == rv.lower()) if op == "==" else (lv.lower() != rv.lower())
    val = substitute_vars(c, scope_vars).strip()
    return bool(val) and val.lower() not in ("0", "0,0", "0.0", "нет", "false", "none")


def _parse_hex_color(hex_str: str, default=None):
    if not HAS_REPORTLAB:
        return None
    if default is None:
        default = rl_colors.black
    s = clean_str(hex_str)
    if s.startswith("#") and len(s) == 7:
        try:
            return rl_colors.HexColor(s)
        except Exception:
            pass
    return default


def _fit_text_rl(text: str, font_name: str, font_size: float, max_w_pt: float) -> str:
    if not text or max_w_pt <= 4.0:
        return ""
    if pdfmetrics.stringWidth(text, font_name, font_size) <= max_w_pt:
        return text
    ell = "…"
    lo, hi = 0, len(text)
    while lo < hi:
        mid = (lo + hi + 1) // 2
        if pdfmetrics.stringWidth(text[:mid] + ell, font_name, font_size) <= max_w_pt:
            lo = mid
        else:
            hi = mid - 1
    return (text[:lo] + ell) if lo > 0 else ""


def _draw_construction_vector_pdf(c, geom: Optional[dict], x_pt: float, y_bot_pt: float, w_pt: float, h_pt: float, elem: dict):
    """Рисует векторный чертёж конструкции (BASE7/8/6) прямо на ReportLab Canvas."""
    c.saveState()
    c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
    c.setLineWidth(0.4)
    if not geom or not geom.get("parts"):
        c.rect(x_pt, y_bot_pt, w_pt, h_pt, stroke=1, fill=0)
        c.setFont(_pick_rl_font(), 7.5)
        c.setFillColor(rl_colors.HexColor("#64748b"))
        c.drawCentredString(x_pt + w_pt / 2.0, y_bot_pt + h_pt / 2.0, "Нет геометрии")
        c.restoreState()
        return

    parsed = []
    all_x, all_y = [], []
    for p in geom.get("parts", []):
        pt_type = _to_int(p.get("PROFILTYPE"))
        if pt_type not in (1, 2, 3):
            continue
        pts = []
        for tok in clean_str(p.get("GEOMETRY")).split("|"):
            if ";" in tok:
                a, b = tok.split(";", 1)
                x_v, y_v = _to_float(a), _to_float(b)
                pts.append((x_v, y_v))
                all_x.append(x_v); all_y.append(y_v)
        if len(pts) >= 3:
            parsed.append((p, pts))

    if not all_x or not all_y:
        c.restoreState()
        return

    min_x, max_x = min(all_x), max(all_x)
    min_y, max_y = min(all_y), max(all_y)
    span_x = max(1.0, max_x - min_x)
    span_y = max(1.0, max_y - min_y)

    show_dims = bool(elem.get("show_dims", True))
    pad_l = 16.0 if show_dims else 4.0
    pad_b = 14.0 if show_dims else 4.0
    pad_r = 4.0
    pad_t = 4.0

    draw_w = max(10.0, w_pt - pad_l - pad_r)
    draw_h = max(10.0, h_pt - pad_b - pad_t)
    scale_user = max(0.3, min(1.0, _to_float(elem.get("scale"), 0.92)))
    sc = min(draw_w / span_x, draw_h / span_y) * scale_user

    ox = x_pt + pad_l + (draw_w - span_x * sc) / 2.0
    oy = y_bot_pt + pad_b + (draw_h - span_y * sc) / 2.0

    def to_pt(xm, ym):
        return ox + (xm - min_x) * sc, oy + (ym - min_y) * sc

    c.setFillColor(rl_colors.HexColor("#eff6ff"))
    c.setStrokeColor(rl_colors.HexColor("#cbd5e1"))
    c.rect(ox, oy, span_x * sc, span_y * sc, stroke=0, fill=1)

    sashes = {}
    imposts_x, imposts_y = [], []
    for target_pt in (1, 3, 2):
        for p, pts in parsed:
            pt_t = _to_int(p.get("PROFILTYPE"))
            if pt_t != target_pt:
                continue
            mlow = clean_str(p.get("MATNAME")).lower()
            is_shpr = any(t in mlow for t in ("шпрос", "shpros", "раскладк", "фальш"))
            fill_c = rl_colors.HexColor("#e2e8f0") if pt_t == 1 else (
                rl_colors.HexColor("#ffffff") if pt_t == 2 else rl_colors.HexColor("#cbd5e1")
            )
            c.setFillColor(fill_c)
            c.setStrokeColor(rl_colors.black)
            c.setLineWidth(0.45 if is_shpr else 0.7)
            path = c.beginPath()
            p0 = to_pt(*pts[0])
            path.moveTo(p0[0], p0[1])
            for vx, vy in pts[1:]:
                px, py = to_pt(vx, vy)
                path.lineTo(px, py)
            path.close()
            c.drawPath(path, stroke=1, fill=1)

            if pt_t == 2:
                sashes.setdefault((p.get("RAMAID"), p.get("OBJID")), []).append((p, pts))
            elif pt_t == 3 and not is_shpr and "порог" not in mlow and "штульп" not in mlow:
                xs_i = [v[0] for v in pts]; ys_i = [v[1] for v in pts]
                if (max(xs_i) - min(xs_i)) >= (max(ys_i) - min(ys_i)):
                    imposts_y.append((min(ys_i) + max(ys_i)) / 2.0)
                else:
                    imposts_x.append((min(xs_i) + max(xs_i)) / 2.0)

    for _sk, sbars in sashes.items():
        sxs = [v[0] for _, pts in sbars for v in pts]
        sys_ = [v[1] for _, pts in sbars for v in pts]
        sx0, sx1 = min(sxs) + 55.0, max(sxs) - 55.0
        sy0, sy1 = min(sys_) + 55.0, max(sys_) - 55.0
        if sx1 <= sx0 or sy1 <= sy0:
            continue
        handle_side = "Л"
        for p, _ in sbars:
            if _to_int(p.get("RUCHKA")) != 0:
                handle_side = clean_str(p.get("ORIENT")).upper() or "Л"
                break
        c.setStrokeColor(rl_colors.HexColor("#334155"))
        c.setLineWidth(0.55)
        c.setDash(3, 2)
        p_bl = to_pt(sx0, sy0); p_br = to_pt(sx1, sy0)
        p_tl = to_pt(sx0, sy1); p_tr = to_pt(sx1, sy1)
        p_tm = to_pt((sx0 + sx1) / 2.0, sy1)
        c.line(p_bl[0], p_bl[1], p_tm[0], p_tm[1])
        c.line(p_br[0], p_br[1], p_tm[0], p_tm[1])
        if handle_side == "П":
            p_hm = to_pt(sx1, (sy0 + sy1) / 2.0)
            c.line(p_tl[0], p_tl[1], p_hm[0], p_hm[1])
            c.line(p_bl[0], p_bl[1], p_hm[0], p_hm[1])
            hx, hy = to_pt(max(sxs) - 25.0, (sy0 + sy1) / 2.0)
        else:
            p_hm = to_pt(sx0, (sy0 + sy1) / 2.0)
            c.line(p_tr[0], p_tr[1], p_hm[0], p_hm[1])
            c.line(p_br[0], p_br[1], p_hm[0], p_hm[1])
            hx, hy = to_pt(min(sxs) + 25.0, (sy0 + sy1) / 2.0)
        c.setDash()
        c.setFillColor(rl_colors.black)
        c.rect(hx - 1.5, hy - 4.0, 3.0, 8.0, stroke=1, fill=1)

    if elem.get("show_names", True) or elem.get("show_sp_dims", True):
        infills = geom.get("infills") or []
        if infills:
            c.setFont(_pick_rl_font(bold=True), 6.2)
            c.setFillColor(rl_colors.HexColor("#0f172a"))
            n_inf = len(infills)
            for i_inf, inf in enumerate(infills):
                cx = ox + span_x * sc * ((i_inf + 0.5) / n_inf)
                cy = oy + span_y * sc * 0.55
                sp_txt = clean_str(inf.get("SPNAME")).lstrip("*").strip()
                dim_txt = f"{_fmt_num(inf.get('L'), 0)}×{_fmt_num(inf.get('H'), 0)}"
                if elem.get("show_names", True) and sp_txt:
                    c.drawCentredString(cx, cy + 3.5, sp_txt[:18])
                if elem.get("show_sp_dims", True) and _to_float(inf.get("L")) > 0:
                    c.drawCentredString(cx, cy - 4.0, dim_txt)

    if show_dims:
        c.setStrokeColor(rl_colors.HexColor("#334155"))
        c.setFillColor(rl_colors.HexColor("#0f172a"))
        c.setLineWidth(0.5)
        c.setFont(_pick_rl_font(bold=True), 6.8)
        dy = oy - 9.0
        c.line(ox, dy, ox + span_x * sc, dy)
        c.line(ox, oy - 1.5, ox, dy - 2.0)
        c.line(ox + span_x * sc, oy - 1.5, ox + span_x * sc, dy - 2.0)
        c.drawCentredString(ox + span_x * sc / 2.0, dy - 6.5, f"{round(span_x):.0f}")
        dx = ox - 9.0
        c.line(dx, oy, dx, oy + span_y * sc)
        c.line(ox - 1.5, oy, dx - 2.0, oy)
        c.line(ox - 1.5, oy + span_y * sc, dx - 2.0, oy + span_y * sc)
        c.saveState()
        c.translate(dx - 2.5, oy + span_y * sc / 2.0)
        c.rotate(90)
        c.drawCentredString(0, 0, f"{round(span_y):.0f}")
        c.restoreState()

        if elem.get("show_impost_dims", True):
            c.setFont(_pick_rl_font(), 6.0)
            c.setFillColor(rl_colors.HexColor("#0f766e"))
            for ix in sorted(set(round(v) for v in imposts_x))[:3]:
                ix_pt = ox + (ix - min_x) * sc
                c.line(ix_pt, oy - 1.0, ix_pt, dy + 2.0)
                c.drawCentredString((ox + ix_pt) / 2.0, oy - 5.5, f"{round(ix - min_x):.0f}")

    c.restoreState()


def _draw_glass_sheet_vector_pdf(c, sheet: Optional[dict], x_pt: float, y_bot_pt: float, w_pt: float, h_pt: float):
    """Рисует векторную карту раскроя листа стекла с заготовками и арфой."""
    c.saveState()
    if not sheet:
        c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
        c.rect(x_pt, y_bot_pt, w_pt, h_pt, stroke=1, fill=0)
        c.restoreState()
        return

    sw = max(100.0, _to_float(sheet.get("_sheet_w"), 3210.0))
    sh = max(100.0, _to_float(sheet.get("_sheet_h"), 2250.0))
    sc = min((w_pt - 16.0) / sw, (h_pt - 16.0) / sh)
    ox = x_pt + (w_pt - sw * sc) / 2.0
    oy = y_bot_pt + (h_pt - sh * sc) / 2.0

    c.setFillColor(rl_colors.HexColor("#f1f5f9"))
    c.setStrokeColor(rl_colors.black)
    c.setLineWidth(1.0)
    c.rect(ox, oy, sw * sc, sh * sc, stroke=1, fill=1)

    for pc in (sheet.get("_pieces") or []):
        px = ox + _to_float(pc.get("x")) * sc
        py = oy + _to_float(pc.get("y")) * sc
        pw = _to_float(pc.get("w")) * sc
        ph_ = _to_float(pc.get("h")) * sc
        c.setFillColor(rl_colors.white)
        c.setStrokeColor(rl_colors.black)
        c.setLineWidth(0.75)
        c.rect(px, py, pw, ph_, stroke=1, fill=1)

        if pw > 24 and ph_ > 14:
            c.setFillColor(rl_colors.black)
            c.setFont(_pick_rl_font(bold=True), 6.5)
            c.drawCentredString(px + pw / 2.0, py + ph_ / 2.0 + 3.0, _fit_text_rl(clean_str(pc.get("label")), _pick_rl_font(bold=True), 6.5, pw - 4))
            c.setFont(_pick_rl_font(), 6.0)
            dim_s = f"{_fmt_num(pc.get('w'), 0)}×{_fmt_num(pc.get('h'), 0)}"
            if pc.get("harp"):
                dim_s += f" [{pc['harp']}]"
            c.drawCentredString(px + pw / 2.0, py + ph_ / 2.0 - 4.5, _fit_text_rl(dim_s, _pick_rl_font(), 6.0, pw - 4))

    c.restoreState()


def render_form_to_pdf(form_def: dict[str, Any], context: dict[str, Any], out_pdf_path: str) -> int:
    """
    Рендерит печатную форму (form_def) в векторный PDF по данным context.
    Возвращает количество сгенерированных страниц.
    """
    if not HAS_REPORTLAB:
        raise RuntimeError("Для генерации PDF требуется библиотека reportlab.")

    ensure_pdf_fonts()
    page_cfg = form_def.get("page") or {}
    w_mm = max(30.0, _to_float(page_cfg.get("width_mm"), 210.0))
    h_mm = max(20.0, _to_float(page_cfg.get("height_mm"), 297.0))
    if page_cfg.get("landscape") and w_mm < h_mm:
        w_mm, h_mm = h_mm, w_mm

    ml = max(0.0, _to_float(page_cfg.get("margin_left"), 7.0))
    mr = max(0.0, _to_float(page_cfg.get("margin_right"), 7.0))
    mt = max(0.0, _to_float(page_cfg.get("margin_top"), 10.0))
    mb = max(0.0, _to_float(page_cfg.get("margin_bottom"), 10.0))
    show_page_nums = bool(page_cfg.get("show_page_numbers", True))

    page_w_pt = w_mm * RL_MM
    page_h_pt = h_mm * RL_MM
    usable_h_mm = max(10.0, h_mm - mt - mb)
    usable_w_mm = max(10.0, w_mm - ml - mr)

    c = rl_canvas.Canvas(str(out_pdf_path), pagesize=(page_w_pt, page_h_pt))
    c.setTitle(clean_str(form_def.get("name")) or "Печатная форма")

    state = {
        "page_num": 1,
        "cur_x": 0.0,
        "cur_y": 0.0,
        "origin_x": 0.0,
        "origin_y": 0.0,
        "font_size": 9.0,
        "font_bold": False,
        "font_italic": False,
        "counter": 0,
        "block_stack": [],
    }

    def _draw_page_header():
        if show_page_nums and mt >= 6.0:
            c.saveState()
            c.setFont(_pick_rl_font(), 7.0)
            c.setFillColor(rl_colors.HexColor("#475569"))
            dt_s = context.get("globals", {}).get("PrintDateTime") or datetime.now().strftime("%d.%m.%Y %H:%M")
            c.drawString(ml * RL_MM, (h_mm - mt + 2.5) * RL_MM, f"Страница {state['page_num']} — {dt_s}")
            c.restoreState()

    def _new_page():
        c.showPage()
        state["page_num"] += 1
        state["cur_y"] = 0.0
        state["cur_x"] = 0.0
        state["origin_x"] = 0.0
        state["origin_y"] = 0.0
        _draw_page_header()

    def _ensure_space(need_h_mm: float):
        if state["cur_y"] + need_h_mm > usable_h_mm and state["cur_y"] > 5.0 and not state["block_stack"]:
            _new_page()

    def _top_mm_to_pdf_y(y_top_mm: float, height_mm: float = 0.0) -> float:
        return (h_mm - mt - y_top_mm - height_mm) * RL_MM

    def _resolve_xy(elem: dict) -> tuple[float, float]:
        xm = elem.get("x_mode", "abs")
        ym = elem.get("y_mode", "cur")
        ex = _to_float(elem.get("x"), 0.0)
        ey = _to_float(elem.get("y"), 0.0)
        x_mm = (state["origin_x"] + state["cur_x"] + ex) if xm == "cur" else (state["origin_x"] + ex)
        y_mm = (state["cur_y"] + ey) if ym == "cur" else (state["origin_y"] + ey)
        return x_mm, y_mm

    def _get_table_rows(source: str, scope_vars: dict[str, Any], cur_item: Optional[dict]) -> list[dict]:
        cycles = context.get("cycles") or {}
        if source == "KON_FURN_INFILL":
            if cur_item and "_furn_infill_rows" in cur_item:
                return cur_item["_furn_infill_rows"]
            k_list = cycles.get("CONSTRUCTIONS") or []
            return k_list[0].get("_furn_infill_rows", []) if k_list else []
        if source == "KON_DOP_BASE3":
            if cur_item and "_dop_base3_rows" in cur_item:
                return cur_item["_dop_base3_rows"]
            k_list = cycles.get("CONSTRUCTIONS") or []
            return k_list[0].get("_dop_base3_rows", []) if k_list else []
        if source == "ALL_CONSTRUCTIONS":
            return cycles.get("CONSTRUCTIONS") or []
        if source == "ALL_SP":
            return cycles.get("SP") or []
        if source == "ALL_MOSKIT":
            return cycles.get("MOSKIT") or []
        if source == "ALL_PROFILE_PARTS":
            return cycles.get("PROFILE_PARTS") or []
        if source == "SHEET_PIECES":
            pcs = (cur_item or {}).get("_pieces")
            if pcs is None:
                shs = cycles.get("GLASS_SHEETS") or []
                pcs = shs[0].get("_pieces", []) if shs else []
            return [
                {
                    "ColArt": clean_str(p.get("zak")),
                    "ColColor": clean_str(p.get("kon")),
                    "ColName": clean_str(p.get("formula") or p.get("label")),
                    "ColWidth": _fmt_num(p.get("w"), 0),
                    "ColHeight": _fmt_num(p.get("h"), 0),
                    "ColExtra": clean_str(p.get("harp")),
                }
                for p in (pcs or [])
            ]
        return []

    def _render_sequence(elems: list[dict], scope_vars: dict[str, Any], cur_item: Optional[dict] = None):
        i = 0
        n = len(elems)
        while i < n:
            elem = elems[i]
            etype = elem.get("type", "")

            if etype == "cycle_start":
                cycle_code = elem.get("cycle", "CONSTRUCTIONS")
                depth = 1
                j = i + 1
                end_elem = {}
                while j < n:
                    t_j = elems[j].get("type")
                    if t_j == "cycle_start":
                        depth += 1
                    elif t_j == "cycle_end":
                        depth -= 1
                        if depth == 0:
                            end_elem = elems[j]
                            break
                    j += 1
                body = elems[i + 1:j]
                items = list((context.get("cycles") or {}).get(cycle_code) or [])

                grid_h = bool(elem.get("grid_h"))
                cols_n = max(1, _to_int(elem.get("grid_h_count"), 1)) if grid_h else 1
                col_w = max(20.0, _to_float(elem.get("grid_h_width"), usable_w_mm / cols_n)) if grid_h else usable_w_mm
                new_page_each = bool(end_elem.get("new_page_each"))

                row_start_y = state["cur_y"]
                row_max_y = row_start_y

                for idx_it, item in enumerate(items, start=1):
                    if new_page_each and idx_it > 1:
                        _new_page()
                        row_start_y = state["cur_y"]
                        row_max_y = row_start_y

                    col_idx = (idx_it - 1) % cols_n
                    if grid_h:
                        if col_idx == 0 and idx_it > 1:
                            state["cur_y"] = row_max_y
                            _ensure_space(18.0)
                            row_start_y = state["cur_y"]
                            row_max_y = row_start_y
                        state["origin_x"] = col_idx * col_w
                        state["cur_y"] = row_start_y
                    else:
                        state["origin_x"] = 0.0
                        if idx_it > 1 and state["cur_y"] > usable_h_mm - 28.0:
                            _new_page()

                    sub_vars = dict(scope_vars)
                    for k, v in item.items():
                        if not str(k).startswith("_"):
                            sub_vars[k] = v
                    sub_vars["CycleCounter"] = str(idx_it)
                    sub_vars["PageNum"] = str(state["page_num"])

                    _render_sequence(body, sub_vars, cur_item=item)
                    if state["cur_y"] > row_max_y:
                        row_max_y = state["cur_y"]

                if grid_h and items:
                    state["origin_x"] = 0.0
                    state["cur_y"] = row_max_y

                i = j + 1
                continue

            if etype == "cycle_end":
                i += 1
                continue

            if not eval_condition(elem.get("condition", ""), scope_vars):
                i += 1
                continue

            if elem.get("inc_counter"):
                state["counter"] += 1
                scope_vars["Counter"] = str(state["counter"])

            if etype == "set_font":
                state["font_size"] = max(5.0, _to_float(elem.get("font_size"), 9.0))
                state["font_bold"] = bool(elem.get("bold", False))
                state["font_italic"] = bool(elem.get("italic", False))

            elif etype == "spacer":
                state["cur_y"] += max(0.0, _to_float(elem.get("height"), 3.0))

            elif etype == "page_break":
                _new_page()

            elif etype == "block_start":
                _ensure_space(32.0)
                state["block_stack"].append({"start_y": state["cur_y"], "max_y": state["cur_y"]})

            elif etype == "block_next":
                if state["block_stack"]:
                    top_b = state["block_stack"][-1]
                    top_b["max_y"] = max(top_b["max_y"], state["cur_y"])
                    state["cur_y"] = top_b["start_y"]

            elif etype == "block_end":
                if state["block_stack"]:
                    top_b = state["block_stack"].pop()
                    state["cur_y"] = max(top_b["max_y"], state["cur_y"])

            elif etype == "line":
                lw = max(0.2, _to_float(elem.get("line_width"), 0.7))
                w_line = _to_float(elem.get("width"), usable_w_mm)
                h_line = max(0.5, _to_float(elem.get("height"), 1.0))
                _ensure_space(h_line)
                x_mm, y_mm = _resolve_xy(elem)
                c.saveState()
                c.setStrokeColor(_parse_hex_color(elem.get("color", "#000000")))
                c.setLineWidth(lw)
                if elem.get("dashed"):
                    c.setDash(3, 2)
                py = _top_mm_to_pdf_y(y_mm + h_line / 2.0)
                c.line((ml + x_mm) * RL_MM, py, (ml + x_mm + w_line) * RL_MM, py)
                c.restoreState()
                if elem.get("advance_y", True):
                    state["cur_y"] = max(state["cur_y"], y_mm + h_line)

            elif etype == "label":
                use_cur = bool(elem.get("use_current_font", True))
                fs = state["font_size"] if use_cur else max(5.0, _to_float(elem.get("font_size"), 9.0))
                bld = state["font_bold"] if use_cur else bool(elem.get("bold", False))
                itl = state["font_italic"] if use_cur else bool(elem.get("italic", False))
                fn = _pick_rl_font(bold=bld, italic=itl)

                h_box = max(fs * 0.42, _to_float(elem.get("height"), 4.5))
                _ensure_space(h_box)
                x_mm, y_mm = _resolve_xy(elem)
                w_box = max(5.0, _to_float(elem.get("width"), usable_w_mm - x_mm))

                scope_vars["PageNum"] = str(state["page_num"])
                txt = substitute_vars(elem.get("text", ""), scope_vars)
                txt_fit = _fit_text_rl(txt, fn, fs, w_box * RL_MM)

                c.saveState()
                c.setFont(fn, fs)
                c.setFillColor(_parse_hex_color(elem.get("color", "#000000")))
                y_base = _top_mm_to_pdf_y(y_mm, h_box) + max(1.0, (h_box * RL_MM - fs) / 2.0)
                align = clean_str(elem.get("align", "L")).upper()
                x_left_pt = (ml + x_mm) * RL_MM
                if align == "C":
                    c.drawCentredString(x_left_pt + w_box * RL_MM / 2.0, y_base, txt_fit)
                elif align == "R":
                    c.drawRightString(x_left_pt + w_box * RL_MM, y_base, txt_fit)
                else:
                    c.drawString(x_left_pt, y_base, txt_fit)
                c.restoreState()

                if elem.get("advance_y", True):
                    state["cur_y"] = max(state["cur_y"], y_mm + h_box)
                if elem.get("advance_x", False):
                    state["cur_x"] += w_box

            elif etype == "image":
                img_path = clean_str(elem.get("path"))
                w_box = max(5.0, _to_float(elem.get("width"), 35.0))
                h_box = max(5.0, _to_float(elem.get("height"), 15.0))
                _ensure_space(h_box)
                x_mm, y_mm = _resolve_xy(elem)
                x_pt = (ml + x_mm) * RL_MM
                y_bot = _top_mm_to_pdf_y(y_mm, h_box)
                if img_path and os.path.isfile(img_path):
                    try:
                        c.drawImage(img_path, x_pt, y_bot, width=w_box * RL_MM, height=h_box * RL_MM, preserveAspectRatio=True, mask="auto")
                    except Exception:
                        c.rect(x_pt, y_bot, w_box * RL_MM, h_box * RL_MM, stroke=1, fill=0)
                else:
                    c.saveState()
                    c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
                    c.setDash(2, 2)
                    c.rect(x_pt, y_bot, w_box * RL_MM, h_box * RL_MM, stroke=1, fill=0)
                    c.setFont(_pick_rl_font(), 7.0)
                    c.drawCentredString(x_pt + w_box * RL_MM / 2.0, y_bot + h_box * RL_MM / 2.0, "Рисунок")
                    c.restoreState()
                if elem.get("advance_y", True):
                    state["cur_y"] = max(state["cur_y"], y_mm + h_box)

            elif etype == "drawable":
                dvar = clean_str(elem.get("var_name", "IZDCUR")).upper()
                w_box = max(12.0, _to_float(elem.get("width"), 75.0))
                h_box = max(8.0, _to_float(elem.get("height"), 55.0))
                _ensure_space(h_box)
                x_mm, y_mm = _resolve_xy(elem)
                x_pt = (ml + x_mm) * RL_MM
                y_bot = _top_mm_to_pdf_y(y_mm, h_box)

                if dvar == "IZDCUR":
                    geom = (cur_item or {}).get("_geom")
                    if geom is None:
                        k_list = (context.get("cycles") or {}).get("CONSTRUCTIONS") or []
                        geom = k_list[0].get("_geom") if k_list else None
                    _draw_construction_vector_pdf(c, geom, x_pt, y_bot, w_box * RL_MM, h_box * RL_MM, elem)
                elif dvar == "GLASS_SHEET":
                    sh_obj = cur_item if (cur_item and "_pieces" in cur_item) else None
                    if sh_obj is None:
                        shs = (context.get("cycles") or {}).get("GLASS_SHEETS") or []
                        sh_obj = shs[0] if shs else None
                    _draw_glass_sheet_vector_pdf(c, sh_obj, x_pt, y_bot, w_box * RL_MM, h_box * RL_MM)
                elif dvar == "BARCODE":
                    bc_val = substitute_vars(elem.get("barcode_template", "$PartBarcode"), scope_vars).strip() or "000000"
                    try:
                        bc_obj = rl_code128.Code128(bc_val, barHeight=max(8.0, h_box * RL_MM - 2.0), barWidth=0.65)
                        bc_obj.drawOn(c, x_pt, y_bot + 1.0)
                    except Exception:
                        c.setFont(_pick_rl_font(), 7.5)
                        c.drawString(x_pt, y_bot + 2.0, f"||{bc_val}||")

                if elem.get("advance_y", True):
                    state["cur_y"] = max(state["cur_y"], y_mm + h_box)

            elif etype == "table":
                src_code = elem.get("source", "KON_FURN_INFILL")
                cols = elem.get("columns") or DEFAULT_TABLE_COLUMNS.get(src_code) or []
                t_rows = _get_table_rows(src_code, scope_vars, cur_item)
                if cols and t_rows:
                    row_h = max(3.6, _to_float(elem.get("row_height"), 4.8))
                    fs = max(6.0, _to_float(elem.get("font_size"), 8.0))
                    show_hdr = bool(elem.get("show_header", True))
                    x_mm, y_mm = _resolve_xy(elem)

                    def _draw_tbl_header(y_cur_mm: float) -> float:
                        if not show_hdr:
                            return y_cur_mm
                        cx = ml + x_mm
                        y_bot = _top_mm_to_pdf_y(y_cur_mm, row_h)
                        fn_b = _pick_rl_font(bold=True)
                        for col in cols:
                            cw = max(6.0, _to_float(col.get("width_mm"), 20.0))
                            c.saveState()
                            c.setFillColor(rl_colors.HexColor("#e2e8f0"))
                            c.setStrokeColor(rl_colors.black)
                            c.setLineWidth(0.55)
                            c.rect(cx * RL_MM, y_bot, cw * RL_MM, row_h * RL_MM, stroke=1, fill=1)
                            c.setFillColor(rl_colors.black)
                            c.setFont(fn_b, fs)
                            t_fit = _fit_text_rl(clean_str(col.get("title")), fn_b, fs, cw * RL_MM - 3.0)
                            c.drawCentredString((cx + cw / 2.0) * RL_MM, y_bot + (row_h * RL_MM - fs) / 2.0 + 1.0, t_fit)
                            c.restoreState()
                            cx += cw
                        return y_cur_mm + row_h

                    if not state["block_stack"] and y_mm + row_h * 2 > usable_h_mm:
                        _new_page()
                        x_mm, y_mm = _resolve_xy(elem)

                    y_run = _draw_tbl_header(y_mm)
                    fn_r = _pick_rl_font(bold=False)
                    for idx_r, r_data in enumerate(t_rows, start=1):
                        if not state["block_stack"] and y_run + row_h > usable_h_mm:
                            _new_page()
                            y_run = _draw_tbl_header(0.0)
                        row_vars = dict(scope_vars)
                        for k, v in r_data.items():
                            if not str(k).startswith("_"):
                                row_vars[k] = v
                        row_vars["CycleCounter"] = str(idx_r)

                        cx = ml + x_mm
                        y_bot = _top_mm_to_pdf_y(y_run, row_h)
                        for col in cols:
                            cw = max(6.0, _to_float(col.get("width_mm"), 20.0))
                            c.saveState()
                            c.setStrokeColor(rl_colors.HexColor("#475569"))
                            c.setLineWidth(0.35)
                            c.rect(cx * RL_MM, y_bot, cw * RL_MM, row_h * RL_MM, stroke=1, fill=0)
                            c.setFillColor(rl_colors.black)
                            c.setFont(fn_r, fs)
                            val_s = substitute_vars(col.get("template", ""), row_vars)
                            t_fit = _fit_text_rl(val_s, fn_r, fs, cw * RL_MM - 3.0)
                            al = clean_str(col.get("align", "L")).upper()
                            yb = y_bot + (row_h * RL_MM - fs) / 2.0 + 1.0
                            if al == "C":
                                c.drawCentredString((cx + cw / 2.0) * RL_MM, yb, t_fit)
                            elif al == "R":
                                c.drawRightString((cx + cw) * RL_MM - 1.8, yb, t_fit)
                            else:
                                c.drawString(cx * RL_MM + 1.8, yb, t_fit)
                            c.restoreState()
                            cx += cw
                        y_run += row_h

                    if elem.get("advance_y", True):
                        state["cur_y"] = max(state["cur_y"], y_run)

            i += 1

    _draw_page_header()
    root_vars = dict(context.get("globals") or {})
    root_vars.setdefault("Counter", "0")
    root_vars.setdefault("CycleCounter", "1")
    root_vars["PageNum"] = "1"
    _render_sequence(form_def.get("elements") or [], root_vars, cur_item=None)

    c.save()
    return state["page_num"]
