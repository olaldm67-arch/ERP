# -*- coding: utf-8 -*-
"""
Временный модуль тестирования (Ядро): print_forms_engine.py (v2.3 — без затирания штапиков надписью СП, без голубой заливки СП, все размеры снаружи слева/справа/снизу/сверху)
Движок конструктора печатных форм для раздела «Печать» (бывш. «Задания в цех»):
  - Работа строго по реальным данным БД MySQL (без демо-данных):
      * расширенный выбор заказов и заявок из LIST1 (+ LIST11 / BASE1 / RASKROI);
      * переменные из BASE1, BASE3, BASE4, BASE6, BASE7, BASE8, BASE10, BASE14, LIST1, LIST11;
      * 5 циклов: По конструкциям, По СП, По москитам, По листам раскроя стекла, По деталям раскроя профиля;
  - Векторные эскизы конструкций (IZDCUR) в PDF строятся как точные уменьшенные копии
    чертежей из construction_preview.py (заливка стекла и цветного профиля, штапики, сэндвич со штриховкой,
    линии открывания из BASE8, ручки/замки, оконные и дверные петли, подписи СП в ячейках,
    многоуровневые размерные линии без шпросов);
  - Возврат карты координат элементов (layout_boxes) для визуального выделения,
    перетаскивания и изменения размеров элементов мышью на предпросмотре PDF.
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
    ("IZDCUR",      "Чертёж текущей конструкции (уменьшенный чертёж ERP)"),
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
            "x": 2.0,
            "y": 0.0,
            "width": 84.0,
            "height": 68.0,
            "show_part_codes": False,
            "show_dims": True,
            "show_impost_dims": True,
            "show_names": True,
            "show_sp_dims": False,
            "scale": 0.96,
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
    kp = make_blank_form("Коммерческое предложение (компактное)", category="Заказы и КП")
    kp["id"] = "tpl_kp_compact"
    kp["code"] = "00000001"
    kp["is_builtin"] = True
    kp["description"] = "Шапка заказа (BASE1 / LIST1 / LIST11) и цикл по конструкциям с уменьшенным чертежом слева и таблицами справа."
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
        {**make_default_element("drawable"), "var_name": "IZDCUR", "x": 1.0, "width": 86.0, "height": 68.0, "show_dims": True, "show_impost_dims": True, "show_sp_dims": False, "show_names": True},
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
        {**make_default_element("label"), "text": "Построчный вывод в цикле «По СП» (сетка 2 столбца):", "width": 196.0, "height": 5.0},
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
    f = copy.deepcopy(src_form)
    f["id"] = f"custom_{uuid.uuid4().hex[:10]}"
    f["is_builtin"] = False
    f["name"] = new_name or f"{clean_str(src_form.get('name'))} (копия)"
    f["sort_order"] = 200
    return f


# ================== ЗАГРУЗКА ЗАКАЗОВ ИЗ LIST1 И КОНТЕКСТА ИЗ MYSQL (БЕЗ ДЕМО-ДАННЫХ) ==================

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


def make_empty_context(current_user: str = "", status_msg: str = "Заказ не выбран") -> dict[str, Any]:
    """Пустой контекст (без демо-данных), когда заказ ещё не выбран или БД недоступна."""
    now = datetime.now()
    return {
        "is_empty": True,
        "status_msg": status_msg,
        "zaknums": [],
        "globals": {
            "PrintDate": now.strftime("%d.%m.%Y"),
            "PrintDateTime": now.strftime("%d.%m.%Y %H:%M"),
            "CurrentUser": current_user,
        },
        "cycles": {
            "CONSTRUCTIONS": [],
            "SP": [],
            "MOSKIT": [],
            "GLASS_SHEETS": [],
            "PROFILE_PARTS": [],
        },
    }


def fetch_list1_orders(limit: int = 800) -> tuple[list[dict[str, Any]], list[str], list[str], str]:
    """
    Загружает расширенный список заказов из CCALC.LIST1 (обогащённый LIST11 и BASE1),
    а также списки уникальных Заявок № из LIST1 и Раскроев № из RASKROI.
    Возвращает: (orders_list, zayavki_list, raskrois_list, error_text).
    """
    if connect_db is None:
        return [], [], [], "Модуль config_db.py недоступен (запустите из папки ERP)"

    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            # 1. LIST1 (основной реестр заказов)
            rows1 = []
            c1_zak = c1_zay = c1_dzay = c1_dship = c1_car = c1_prof = c1_ser = c1_col = c1_pl = c1_com = None
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'LIST1'")
            if cur.fetchone():
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                cols1 = [r["Field"] for r in cur.fetchall()]
                c1_zak   = _find_col(cols1, ["Заказчи", "Заказчик", "ZAKNUM"], ["заказч", "zak"])
                c1_zay   = _find_col(cols1, ["заявка", "Заявка"], ["заявк"])
                c1_dzay  = _find_col(cols1, ["дата заявки", "Дата заявки"], ["дата заяв"])
                c1_dship = _find_col(cols1, ["Дата отгрузки"], ["отгруз"])
                c1_car   = _find_col(cols1, ["Отливы", "Машина"], ["машин"])
                c1_prof  = _find_col(cols1, ["Проф"], ["проф"])
                c1_ser   = _find_col(cols1, ["Серия"], ["сери"])
                c1_col   = _find_col(cols1, ["Цвет"], ["цвет"])
                c1_pl    = _find_col(cols1, ["мкв", "Площадь"], ["мкв", "площ"])
                c1_com   = _find_col(cols1, ["комент", "Примечание"], ["комент", "прим"])
                if c1_zak:
                    cur.execute(f"SELECT * FROM `{SRC_DB}`.`LIST1`")
                    rows1 = cur.fetchall() or []

            # 2. LIST11 (актуальные отгрузки и номера машин)
            l11_by_zak: dict[str, dict] = {}
            c11_dship = c11_car = c11_dzay = None
            try:
                cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'LIST11'")
                if cur.fetchone():
                    cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST11`")
                    cols11 = [r["Field"] for r in cur.fetchall()]
                    c11_zak   = _find_col(cols11, ["Заказчи", "Заказчик", "ZAKNUM"], ["заказч", "zak"])
                    c11_dship = _find_col(cols11, ["Дата отгрузки"], ["отгруз"])
                    c11_car   = _find_col(cols11, ["Отливы", "Машина"], ["машин"])
                    c11_dzay  = _find_col(cols11, ["дата заявки", "Дата заявки"], ["дата заяв"])
                    if c11_zak:
                        cur.execute(f"SELECT * FROM `{SRC_DB}`.`LIST11`")
                        for r11 in (cur.fetchall() or []):
                            zk = clean_str(r11.get(c11_zak))
                            if zk:
                                l11_by_zak[zk] = r11
            except Exception:
                pass

            # 3. BASE1 (серия, цвет, адрес)
            b1_by_zak: dict[str, dict] = {}
            try:
                cur.execute(
                    f"SELECT ZAKNUM, MAX(SERIES) AS SERIES, MAX(COLORNAME) AS COLORNAME, MAX(ADRESS) AS ADRESS "
                    f"FROM `{SRC_DB}`.`BASE1` WHERE ZAKNUM IS NOT NULL GROUP BY ZAKNUM"
                )
                for rb1 in (cur.fetchall() or []):
                    zk = clean_str(rb1.get("ZAKNUM"))
                    if zk:
                        b1_by_zak[zk] = rb1
            except Exception:
                pass

            orders_map: dict[str, dict[str, Any]] = {}
            zayavki_set: set[str] = set()

            for r1 in rows1:
                zk = clean_str(r1.get(c1_zak)) if c1_zak else ""
                if not zk:
                    continue
                r11 = l11_by_zak.get(zk, {})
                rb1 = b1_by_zak.get(zk, {})

                zay_s = clean_str(r1.get(c1_zay)) if c1_zay else ""
                if zay_s.endswith(".0"):
                    zay_s = zay_s[:-2]
                if zay_s and zay_s not in ("0", "999"):
                    zayavki_set.add(zay_s)

                d_ship = parse_db_date(r11.get(c11_dship) if c11_dship else None) or parse_db_date(r1.get(c1_dship) if c1_dship else None)
                d_zay  = parse_db_date(r11.get(c11_dzay) if c11_dzay else None) or parse_db_date(r1.get(c1_dzay) if c1_dzay else None)
                car_s  = clean_str(r11.get(c11_car) if c11_car else "") or clean_str(r1.get(c1_car) if c1_car else "")
                if car_s.endswith(".0"):
                    car_s = car_s[:-2]

                orders_map[zk] = {
                    "zaknum": zk,
                    "zayavka": zay_s,
                    "date_zay_obj": d_zay,
                    "date_zay": format_date_obj(d_zay),
                    "date_ship_obj": d_ship,
                    "date_ship": format_date_obj(d_ship),
                    "car_num": car_s,
                    "proizvod": clean_str(r1.get(c1_prof)) if c1_prof else "",
                    "series": (clean_str(r1.get(c1_ser)) if c1_ser else "") or clean_str(rb1.get("SERIES")),
                    "color": (clean_str(r1.get(c1_col)) if c1_col else "") or clean_str(rb1.get("COLORNAME")),
                    "plosh": _to_float(r1.get(c1_pl) if c1_pl else 0.0, 0.0),
                    "comment": (clean_str(r1.get(c1_com)) if c1_com else "") or clean_str(rb1.get("ADRESS")),
                }

            orders_list = sorted(
                orders_map.values(),
                key=lambda x: (
                    x["date_ship_obj"] or date.min,
                    x["date_zay_obj"] or date.min,
                    x["zaknum"],
                ),
                reverse=True,
            )
            if limit and len(orders_list) > limit:
                orders_list = orders_list[:limit]

            zayavki_list = sorted(
                zayavki_set,
                key=lambda s: (0, -int(s)) if s.isdigit() else (1, s),
            )

            raskrois_list: list[str] = []
            try:
                cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'RASKROI'")
                if cur.fetchone():
                    cur.execute(
                        f"SELECT DISTINCT RASKROI_NUM FROM `{SRC_DB}`.`RASKROI` "
                        f"WHERE RASKROI_NUM IS NOT NULL ORDER BY RASKROI_NUM DESC LIMIT 200"
                    )
                    raskrois_list = [clean_str(r["RASKROI_NUM"]) for r in cur.fetchall() if clean_str(r["RASKROI_NUM"])]
            except Exception:
                pass

            return orders_list, zayavki_list, raskrois_list, ""
    except Exception as e:
        return [], [], [], f"Ошибка чтения LIST1 из БД: {e}"
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def load_print_context_from_db(
    zaknums: Optional[list[str]] = None,
    zayavka_num: Optional[str] = None,
    raskroi_num: Optional[str] = None,
    current_user: str = "Админ",
) -> dict[str, Any]:
    """
    Собирает полный контекст переменных и всех 5 циклов строго из реальной БД MySQL
    (BASE1..14, LIST1, LIST11, RASKROI, GLASS_RASKROI). Никаких демо-данных.
    """
    if connect_db is None:
        return make_empty_context(current_user=current_user, status_msg="Нет модуля подключения config_db.py")

    clean_zaks = [clean_str(z) for z in (zaknums or []) if clean_str(z)]
    zay_str = clean_str(zayavka_num)
    rnum_str = clean_str(raskroi_num)
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            # 1. Если выбрана Заявка № из LIST1 — подбираем все заказы этой заявки
            if zay_str and not clean_zaks:
                try:
                    cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                    cols1 = [r["Field"] for r in cur.fetchall()]
                    c1_zak = _find_col(cols1, ["Заказчи", "Заказчик", "ZAKNUM"], ["заказч", "zak"])
                    c1_zay = _find_col(cols1, ["заявка", "Заявка"], ["заявк"])
                    if c1_zak and c1_zay:
                        cur.execute(
                            f"SELECT DISTINCT `{c1_zak}` AS ZK FROM `{SRC_DB}`.`LIST1` "
                            f"WHERE TRIM(CAST(`{c1_zay}` AS CHAR)) = %s ORDER BY `{c1_zak}` ASC",
                            (zay_str,),
                        )
                        clean_zaks = [clean_str(r["ZK"]) for r in cur.fetchall() if clean_str(r["ZK"])]
                        if not rnum_str:
                            rnum_str = zay_str
                except Exception:
                    pass

            # 2. Если задан номер раскроя — подтягиваем строки RASKROI и заказы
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
                return make_empty_context(current_user=current_user, status_msg="Заказы не найдены по выбранному фильтру")

            ph = ", ".join(["%s"] * len(clean_zaks))
            t_zaks = tuple(clean_zaks)
            primary_zak = clean_zaks[0]

            # BASE1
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

            # LIST1 & LIST11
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
            if l1_zay.endswith(".0"):
                l1_zay = l1_zay[:-2]
            l1_dzay = format_date_obj(parse_db_date(_pick_list_val(l11, ["дата заявки", "Дата заявки"], ["дата заяв"]) or _pick_list_val(l1, ["дата заявки", "Дата заявки"], ["дата заяв"])))

            # BASE4
            b4_rows = []
            try:
                cur.execute(f"SELECT * FROM `{SRC_DB}`.`BASE4` WHERE ZAKNUM IN ({ph}) ORDER BY ZAKNUM, KONNUM, KONID", t_zaks)
                b4_rows = cur.fetchall() or []
            except Exception:
                pass

            # BASE8, BASE6, BASE3, BASE14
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

            # Полная геометрия конструкций (точно такая же структура, как в construction_preview.py!)
            geom_by_kon: dict[tuple[str, int], dict] = {}
            if _cp_mod is not None:
                for zk in clean_zaks[:20]:
                    try:
                        for item in _cp_mod.fetch_order_constructions_geometry(zk):
                            kn = _to_int(item.get("konnum") or item.get("konid"))
                            kid = _to_int(item.get("konid") or kn)
                            geom_by_kon[(zk, kn)] = item
                            geom_by_kon.setdefault((zk, kid), item)
                    except Exception:
                        pass

            # Цикл CONSTRUCTIONS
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
                    if "замок" in ml14 and not any(ex in ml14 for ex in ("планк", "ответн", "цилиндр", "ключ", "винт", "саморез", "ручк")):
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

            # Цикл SP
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

            # Цикл MOSKIT (BASE10)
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

            # Цикл GLASS_SHEETS
            glass_sheets = []
            eff_rnum = rnum_str or l1_zay
            if eff_rnum and _gpf_mod is not None:
                try:
                    _hdr_g, raw_sheets = _gpf_mod.fetch_saved_glass_sheets(eff_rnum)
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
                            "SheetRaskroiNum": eff_rnum,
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

            # Цикл PROFILE_PARTS (RASKROI или BASE7 без шпросов)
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
                        f"  AND LOWER(COALESCE(MATART, '')) NOT LIKE '%%шпр%%' "
                        f"ORDER BY ZAKNUM, KONNUM, ELEMID LIMIT 400",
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
                "is_empty": False,
                "status_msg": "",
                "zaknums": clean_zaks,
                "globals": globals_vars,
                "cycles": {
                    "CONSTRUCTIONS": constructions,
                    "SP": sp_list,
                    "MOSKIT": moskit_list,
                    "GLASS_SHEETS": glass_sheets,
                    "PROFILE_PARTS": profile_parts,
                },
            }
    except Exception as e:
        return make_empty_context(current_user=current_user, status_msg=f"Ошибка загрузки из БД: {e}")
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


# ------------------ ПОМОЩНИКИ ДЛЯ УМЕНЬШЕННОГО ЧЕРТЕЖА КОНСТРУКЦИИ ------------------
# Повторяют логику construction_preview.py (при наличии модуля — используют его напрямую)

def _fb_parse_pts(geom_str) -> list[tuple[float, float]]:
    if _cp_mod is not None:
        return _cp_mod.parse_geometry_points(geom_str)
    pts = []
    for tok in clean_str(geom_str).split("|"):
        if ";" in tok:
            a, b = tok.split(";", 1)
            try:
                pts.append((float(a.replace(",", ".")), float(b.replace(",", "."))))
            except Exception:
                pass
    return pts


def _fb_resolve_pale_color(matcolor, fallback_color="") -> str:
    if _cp_mod is not None:
        return _cp_mod.resolve_profile_pale_color(matcolor, fallback_color)
    s = (clean_str(matcolor) or clean_str(fallback_color)).lower()
    if not s or "бел" in s or "white" in s:
        return "#ffffff"
    if any(k in s for k in ("антрац", "сер", "7016", "7024", "граф")):
        return "#cbd5e1"
    if any(k in s for k in ("зол", "дуб", "орех", "махаг", "корич", "венге", "шокол", "болот")):
        return "#e6d5c3"
    if any(k in s for k in ("черн", "black", "9005")):
        return "#94a3b8"
    return "#f1f5f9"


def _fb_is_shpros_name(matname) -> bool:
    m = clean_str(matname).lower()
    return any(t in m for t in ("шпрос", "шпр ", "шпр.", "shpros", "раскладк", "фальш"))


def _fb_is_shtulp_name(matname) -> bool:
    m = clean_str(matname).lower()
    return ("штульп" in m) or ("shtulp" in m)


def _pdf_draw_poly(c, pts_pt: list[tuple[float, float]], fill_hex: Optional[str], stroke_hex: Optional[str], lw: float = 0.6):
    if len(pts_pt) < 2:
        return
    c.saveState()
    if stroke_hex:
        c.setStrokeColor(_parse_hex_color(stroke_hex))
        c.setLineWidth(lw)
    if fill_hex:
        c.setFillColor(_parse_hex_color(fill_hex))
    path = c.beginPath()
    path.moveTo(pts_pt[0][0], pts_pt[0][1])
    for px, py in pts_pt[1:]:
        path.lineTo(px, py)
    if len(pts_pt) >= 3:
        path.close()
        c.drawPath(path, stroke=1 if stroke_hex else 0, fill=1 if fill_hex else 0)
    else:
        c.drawPath(path, stroke=1, fill=0)
    c.restoreState()


def _pdf_draw_sandwich_hatch(c, x0: float, y0: float, x1: float, y1: float, fill_hex: str = "#f1f5f9"):
    """Заливка и диагональная штриховка сэндвич-панели (как в construction_preview.py)."""
    xa, xb = min(x0, x1), max(x0, x1)
    ya, yb = min(y0, y1), max(y0, y1)
    w, h = xb - xa, yb - ya
    if w <= 2 or h <= 2:
        return
    c.saveState()
    c.setFillColor(_parse_hex_color(fill_hex, rl_colors.HexColor("#f1f5f9")))
    c.rect(xa, ya, w, h, stroke=0, fill=1)
    # Clip & hatch
    clip_p = c.beginPath()
    clip_p.rect(xa, ya, w, h)
    c.clipPath(clip_p, stroke=0, fill=0)
    c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
    c.setLineWidth(0.35)
    step = 4.5
    off = -h
    while off < w + h:
        c.line(xa + off, ya, xa + off + h, yb)
        off += step
    c.restoreState()


def _pdf_draw_handle(c, px_h: float, py_h: float, scx: float, scy: float, is_horizontal: bool, is_door: bool, pt_per_mm: float):
    """Рисует масштабируемую оконную или дверную ручку (+ замок) как в construction_preview.py."""
    c.saveState()
    c.setStrokeColor(rl_colors.HexColor("#0f172a"))
    c.setFillColor(rl_colors.HexColor("#334155"))
    c.setLineWidth(0.5)
    rw = max(1.8, min(3.2, 26.0 * pt_per_mm))
    rh = max(4.5, min(8.0, 64.0 * pt_per_mm))
    lever = max(6.0, min(11.0, 105.0 * pt_per_mm))

    if is_horizontal:
        c.rect(px_h - rh / 2.0, py_h - rw / 2.0, rh, rw, stroke=1, fill=1)
        c.setLineWidth(max(1.2, rw * 0.6))
        c.line(px_h, py_h, px_h + lever, py_h)
    else:
        c.rect(px_h - rw / 2.0, py_h - rh / 2.0, rw, rh, stroke=1, fill=1)
        c.setLineWidth(max(1.2, rw * 0.6))
        if is_door:
            dir_x = 1.0 if scx >= px_h else -1.0
            c.line(px_h, py_h, px_h + dir_x * lever, py_h)
            # Личинка замка ниже розетки (~92 мм)
            lock_y = py_h - max(6.5, 92.0 * pt_per_mm)
            c.setLineWidth(0.5)
            c.setFillColor(rl_colors.white)
            c.circle(px_h, lock_y, max(1.6, rw * 0.65), stroke=1, fill=1)
            c.setFillColor(rl_colors.HexColor("#0f172a"))
            c.circle(px_h, lock_y, max(0.7, rw * 0.25), stroke=0, fill=1)
        else:
            c.line(px_h, py_h, px_h, py_h - lever)
    c.restoreState()


def _pdf_draw_hinges(c, p1_pt: tuple[float, float], p2_pt: tuple[float, float], count: int, is_door: bool, pt_per_mm: float):
    """Рисует петли вдоль петлевой стороны створки (2 оконные или 3+ дверные)."""
    x1, y1 = p1_pt
    x2, y2 = p2_pt
    seg_l = math.hypot(x2 - x1, y2 - y1)
    if seg_l < 6.0 or count <= 0:
        return
    ux, uy = (x2 - x1) / seg_l, (y2 - y1) / seg_l
    if count == 2:
        fracs = (0.14, 0.86)
    elif count == 3:
        fracs = (0.13, 0.50, 0.87)
    else:
        fracs = [0.12 + i * (0.76 / max(1, count - 1)) for i in range(count)]

    hl = max(4.2, min(8.5, (85.0 if is_door else 62.0) * pt_per_mm))
    hw = max(1.8, min(3.4, (28.0 if is_door else 18.0) * pt_per_mm))
    nx, ny = -uy, ux

    c.saveState()
    c.setFillColor(rl_colors.HexColor("#475569") if is_door else rl_colors.HexColor("#334155"))
    c.setStrokeColor(rl_colors.HexColor("#0f172a"))
    c.setLineWidth(0.45)
    for f in fracs:
        cx, cy = x1 + (x2 - x1) * f, y1 + (y2 - y1) * f
        pts = [
            (cx - ux * hl / 2 - nx * hw / 2, cy - uy * hl / 2 - ny * hw / 2),
            (cx + ux * hl / 2 - nx * hw / 2, cy + uy * hl / 2 - ny * hw / 2),
            (cx + ux * hl / 2 + nx * hw / 2, cy + uy * hl / 2 + ny * hw / 2),
            (cx - ux * hl / 2 + nx * hw / 2, cy - uy * hl / 2 + ny * hw / 2),
        ]
        _pdf_draw_poly(c, pts, "#475569" if is_door else "#334155", "#0f172a", lw=0.45)
    c.restoreState()


def _pdf_draw_dim_label(c, x_pt: float, y_pt: float, text: str, color_hex: str = "#0f172a", angle: float = 0.0, fs: float = 5.8):
    fn = _pick_rl_font(bold=True)
    tw = pdfmetrics.stringWidth(text, fn, fs) + 2.4
    th = fs + 1.6
    c.saveState()
    c.translate(x_pt, y_pt)
    if angle:
        c.rotate(angle)
    c.setFillColor(rl_colors.white)
    c.rect(-tw / 2.0, -th / 2.0, tw, th, stroke=0, fill=1)
    c.setFillColor(_parse_hex_color(color_hex))
    c.setFont(fn, fs)
    c.drawCentredString(0.0, -fs * 0.34, text)
    c.restoreState()


def _assign_dim_tiers(dims: list[dict]) -> tuple[list[dict], int]:
    ordered = sorted(dims, key=lambda d: (d["dist"], d["origin"], 1 if d["kind"] == "frame" else 0))
    tiers_intervals: list[list[tuple[float, float]]] = []
    out: list[dict] = []
    for item in ordered:
        lo, hi = min(item["origin"], item["axis"]), max(item["origin"], item["axis"])
        placed_tier = None
        for t_idx, intervals in enumerate(tiers_intervals):
            if all(hi <= a + 1.0 or lo >= b - 1.0 for a, b in intervals):
                intervals.append((lo, hi))
                placed_tier = t_idx
                break
        if placed_tier is None:
            placed_tier = len(tiers_intervals)
            tiers_intervals.append([(lo, hi)])
        d_copy = dict(item)
        d_copy["tier"] = placed_tier
        out.append(d_copy)
    return out, len(tiers_intervals)


def _collect_external_dimensions(parsed, min_x: float, min_y: float, max_x: float, max_y: float):
    """
    Собирает ВСЕ размерные линии строго СНАРУЖИ чертежа (без размеров внутри):
      - Горизонтальные импосты (рамные, створочные и стыки рам) распределяются
        на ЛЕВУЮ и ПРАВУЮ стороны от чертежа для удобства чтения;
      - Вертикальные импосты (рамные, створочные и стыки рам) распределяются
        на НИЖНЮЮ (и при необходимости ВЕРХНЮЮ) стороны от чертежа;
      - Шпросы (PROFILTYPE=3) полностью исключаются.
    Возвращает:
      (left_dims, left_tier_cnt, right_dims, right_tier_cnt,
       bottom_dims, bottom_tier_cnt, top_dims, top_tier_cnt)
    """
    rama_boxes: dict[Any, list[float]] = {}
    for p, poly, _base in parsed:
        if _to_int(p.get("PROFILTYPE")) != 1:
            continue
        rid = p.get("RAMAID")
        if rid is None:
            continue
        xs, ys = [pt[0] for pt in poly], [pt[1] for pt in poly]
        if not xs or not ys:
            continue
        if rid not in rama_boxes:
            rama_boxes[rid] = [min(xs), min(ys), max(xs), max(ys)]
        else:
            b = rama_boxes[rid]
            b[0], b[1] = min(b[0], min(xs)), min(b[1], min(ys))
            b[2], b[3] = max(b[2], max(xs)), max(b[3], max(ys))

    sash_outer_boxes, sashes_by_key = [], {}
    for p, poly, base in parsed:
        if _to_int(p.get("PROFILTYPE")) == 2:
            sashes_by_key.setdefault((p.get("RAMAID"), p.get("OBJID")), []).append((p, poly, base))
    for (rid, oid), sbars in sashes_by_key.items():
        xs = [pt[0] for _, poly, _ in sbars for pt in poly]
        ys = [pt[1] for _, poly, _ in sbars for pt in poly]
        if xs and ys:
            sash_outer_boxes.append((rid, oid, min(xs), min(ys), max(xs), max(ys)))

    horiz_raw: list[dict] = []  # измеряют по Y -> выносятся ВЛЕВО или ВПРАВО
    vert_raw: list[dict] = []   # измеряют по X -> выносятся ВНИЗ или ВВЕРХ

    # 1. Стыки нескольких рам (балконные блоки, составные конструкции)
    if len(rama_boxes) > 1:
        for _rid, (rx0, ry0, rx1, ry1) in rama_boxes.items():
            if min_y + 1.0 < ry0 < max_y - 1.0:
                horiz_raw.append({
                    "origin": min_y, "axis": ry0, "dist": ry0 - min_y,
                    "span_0": rx0, "span_1": rx1, "kind": "frame",
                })
            if min_x + 1.0 < rx0 < max_x - 1.0:
                vert_raw.append({
                    "origin": min_x, "axis": rx0, "dist": rx0 - min_x,
                    "span_0": ry0, "span_1": ry1, "kind": "frame",
                })

    # 2. Импосты и штульпы (как рамные, так и створочные — ВСЕ выносим наружу!)
    for p, poly, base in parsed:
        if _to_int(p.get("PROFILTYPE")) != 3:
            continue
        mname = clean_str(p.get("MATNAME")).lower()
        if "порог" in mname or _fb_is_shpros_name(mname):
            continue
        is_shtulp = _fb_is_shtulp_name(mname)

        xs, ys = [pt[0] for pt in poly], [pt[1] for pt in poly]
        if not xs or not ys:
            continue

        if len(base) >= 2:
            b_dx, b_dy = abs(base[-1][0] - base[0][0]), abs(base[-1][1] - base[0][1])
            if b_dx > 5.0 and b_dy > 5.0 and min(b_dx, b_dy) / max(b_dx, b_dy) > 0.12:
                continue
            is_h = b_dx >= b_dy
        else:
            is_h = (max(xs) - min(xs)) >= (max(ys) - min(ys))

        bx, by = [pt[0] for pt in base], [pt[1] for pt in base]
        if is_h:
            axis_y = (by[0] + by[-1]) / 2.0 if len(by) >= 2 else (min(ys) + max(ys)) / 2.0
            span_x0, span_x1 = min(xs), max(xs)
            icx, icy = (span_x0 + span_x1) / 2.0, axis_y
        else:
            axis_x = (bx[0] + bx[-1]) / 2.0 if len(bx) >= 2 else (min(xs) + max(xs)) / 2.0
            span_y0, span_y1 = min(ys), max(ys)
            icx, icy = axis_x, (span_y0 + span_y1) / 2.0

        p_rid, parent_sash = p.get("RAMAID"), None
        if not is_shtulp:
            for rid, oid, sx0, sy0, sx1, sy1 in sash_outer_boxes:
                if rid == p_rid and (sx0 + 5.0 < icx < sx1 - 5.0) and (sy0 + 5.0 < icy < sy1 - 5.0):
                    parent_sash = (rid, oid, sx0, sy0, sx1, sy1)
                    break

        if parent_sash is not None:
            _rid, _oid, sx0, sy0, sx1, sy1 = parent_sash
            if is_h and (axis_y - sy0) > 1.0:
                horiz_raw.append({
                    "origin": sy0, "axis": axis_y, "dist": axis_y - sy0,
                    "span_0": sx0, "span_1": sx1, "kind": "sash_impost",
                })
            elif not is_h and (axis_x - sx0) > 1.0:
                vert_raw.append({
                    "origin": sx0, "axis": axis_x, "dist": axis_x - sx0,
                    "span_0": sy0, "span_1": sy1, "kind": "sash_impost",
                })
        else:
            rbox = rama_boxes.get(p_rid)
            item_x0, item_y0 = (rbox[0], rbox[1]) if rbox else (min_x, min_y)
            if is_h and (axis_y - item_y0) > 1.0:
                horiz_raw.append({
                    "origin": item_y0, "axis": axis_y, "dist": axis_y - item_y0,
                    "span_0": span_x0, "span_1": span_x1, "kind": "impost",
                })
            elif not is_h and (axis_x - item_x0) > 1.0:
                vert_raw.append({
                    "origin": item_x0, "axis": axis_x, "dist": axis_x - item_x0,
                    "span_0": span_y0, "span_1": span_y1, "kind": "impost",
                })

    def _dedup_spans(raw_list: list[dict]) -> list[dict]:
        out: list[dict] = []
        for item in sorted(
            raw_list,
            key=lambda d: (round(d["origin"], 0), round(d["axis"], 0), 0 if d["kind"] == "frame" else 1),
        ):
            if out and abs(item["origin"] - out[-1]["origin"]) <= 1.0 and abs(item["axis"] - out[-1]["axis"]) <= 1.0:
                out[-1]["span_0"] = min(out[-1]["span_0"], item["span_0"])
                out[-1]["span_1"] = max(out[-1]["span_1"], item["span_1"])
                if item["kind"] == "frame":
                    out[-1]["kind"] = "frame"
            else:
                out.append(dict(item))
        return out

    # Распределение горизонтальных размеров на ЛЕВО и ПРАВО
    left_raw: list[dict] = []
    right_raw: list[dict] = []
    center_h: list[dict] = []
    for item in _dedup_spans(horiz_raw):
        dist_l = max(0.0, item["span_0"] - min_x)
        dist_r = max(0.0, max_x - item["span_1"])
        if dist_r < dist_l - 8.0:
            right_raw.append(item)
        elif dist_l < dist_r - 8.0:
            left_raw.append(item)
        else:
            center_h.append(item)

    # Полноширинные / центрированные размеры распределяем так, чтобы минимизировать ярусы
    # (слева уже всегда идёт общий габарит высоты, поэтому при равенстве первый полноширинный удобно выносить вправо)
    for item in sorted(center_h, key=lambda d: (d["dist"], d["origin"])):
        _, l_tiers = _assign_dim_tiers(left_raw + [item])
        _, r_tiers = _assign_dim_tiers(right_raw + [item])
        if (r_tiers < l_tiers) or (r_tiers == l_tiers and len(right_raw) <= len(left_raw)):
            right_raw.append(item)
        else:
            left_raw.append(item)

    # Распределение вертикальных размеров на НИЗ и ВЕРХ (верхние фрамуги выносятся вверх)
    bottom_raw: list[dict] = []
    top_raw: list[dict] = []
    for item in _dedup_spans(vert_raw):
        dist_b = max(0.0, item["span_0"] - min_y)
        dist_t = max(0.0, max_y - item["span_1"])
        if dist_t < dist_b - 8.0:
            top_raw.append(item)
        else:
            bottom_raw.append(item)

    left_dims, left_tier_cnt = _assign_dim_tiers(left_raw)
    right_dims, right_tier_cnt = _assign_dim_tiers(right_raw)
    bottom_dims, bottom_tier_cnt = _assign_dim_tiers(bottom_raw)
    top_dims, top_tier_cnt = _assign_dim_tiers(top_raw)
    return (
        left_dims, left_tier_cnt,
        right_dims, right_tier_cnt,
        bottom_dims, bottom_tier_cnt,
        top_dims, top_tier_cnt,
    )


def _draw_construction_vector_pdf(c, geom: Optional[dict], x_pt: float, y_bot_pt: float, w_pt: float, h_pt: float, elem: dict):
    """
    Рисует уменьшенный векторный чертёж конструкции в PDF:
      1) Стеклопакеты БЕЗ голубой заливки (чистый белый фон для чёткой печати);
      2) Заливка и диагональная штриховка сэндвич-панелей;
      3) Профили (рама/порог -> импост/штульп/шпрос -> створка) с пастельной заливкой цвета;
      4) Штапики (PROFILTYPE=5) поверх стекла/сэндвича;
      5) Линии открывания (#2563eb) из BASE8, масштабированные ручки (+ замок для дверей) и петли;
      6) Подписи заполнения (формула, по умолчанию БЕЗ размеров СП внутри чертежа);
      7) Все размерные линии строго СНАРУЖИ чертежа (слева, справа, снизу и сверху; без размеров внутри и без шпросов).
    """
    c.saveState()
    if not geom or not geom.get("parts"):
        c.setStrokeColor(rl_colors.HexColor("#cbd5e1"))
        c.setLineWidth(0.5)
        c.setDash(2, 2)
        c.rect(x_pt, y_bot_pt, w_pt, h_pt, stroke=1, fill=0)
        c.setFont(_pick_rl_font(), 7.5)
        c.setFillColor(rl_colors.HexColor("#64748b"))
        c.drawCentredString(x_pt + w_pt / 2.0, y_bot_pt + h_pt / 2.0, "Нет данных чертежа")
        c.restoreState()
        return

    parts = geom.get("parts") or []
    bead_parts = geom.get("beads") or []
    openings = geom.get("openings") or {}
    infill_rows = geom.get("infill") or []
    kolvo_kon = int(geom.get("kolvo_kon") or 1)
    door_hinges_base3 = int(geom.get("door_hinges_base3") or 0)
    kon_color_fallback = clean_str((geom.get("meta") or {}).get("COLOR") or geom.get("color"))

    parsed, all_x, all_y = [], [], []
    for p in parts:
        poly = _fb_parse_pts(p.get("GEOMETRY"))
        base = _fb_parse_pts(p.get("GEOMETRYB"))
        if not poly and len(base) >= 2:
            poly = base
        if not poly:
            continue
        for px, py in poly:
            all_x.append(px); all_y.append(py)
        parsed.append((p, poly, base))

    if not all_x or not all_y:
        c.restoreState()
        return

    matched_infills = []
    if infill_rows and _cp_mod is not None:
        try:
            cells = _cp_mod._extract_opening_cells(parsed, bead_parts)
            matched_infills = _cp_mod._match_infill_to_cells(cells, infill_rows, kolvo_kon=kolvo_kon)
        except Exception:
            matched_infills = []

    default_profile_fill = _fb_resolve_pale_color(kon_color_fallback)
    rama_profile_colors: dict[Any, str] = {}
    for p, _poly, _base in parsed:
        if _to_int(p.get("PROFILTYPE")) not in (1, 2, 3):
            continue
        if "порог" in clean_str(p.get("MATNAME")).lower():
            continue
        col_hex = _fb_resolve_pale_color(p.get("MATCOLOR"), kon_color_fallback)
        rid = p.get("RAMAID")
        if col_hex != "#ffffff":
            if rid is not None and rid not in rama_profile_colors:
                rama_profile_colors[rid] = col_hex
            if default_profile_fill == "#ffffff":
                default_profile_fill = col_hex
        elif rid is not None and rid not in rama_profile_colors:
            rama_profile_colors[rid] = "#ffffff"

    min_x, max_x = min(all_x), max(all_x)
    min_y, max_y = min(all_y), max(all_y)
    span_x = max(1.0, max_x - min_x)
    span_y = max(1.0, max_y - min_y)

    show_dims = bool(elem.get("show_dims", True))
    show_imp_dims = bool(elem.get("show_impost_dims", True))
    left_dims, left_tier_cnt = [], 0
    right_dims, right_tier_cnt = [], 0
    bottom_dims, bottom_tier_cnt = [], 0
    top_dims, top_tier_cnt = [], 0
    if show_dims and show_imp_dims:
        (
            left_dims, left_tier_cnt,
            right_dims, right_tier_cnt,
            bottom_dims, bottom_tier_cnt,
            top_dims, top_tier_cnt,
        ) = _collect_external_dimensions(parsed, min_x, min_y, max_x, max_y)

    tier_step = 9.5
    if show_dims:
        pad_l = 16.0 + (left_tier_cnt + 1) * tier_step
        pad_r = (14.0 + right_tier_cnt * tier_step) if right_tier_cnt > 0 else 5.0
        pad_b = 14.0 + (bottom_tier_cnt + 1) * tier_step
        pad_t = (13.0 + top_tier_cnt * tier_step) if top_tier_cnt > 0 else 5.0
    else:
        pad_l = pad_r = pad_t = pad_b = 3.0

    avail_w = max(14.0, w_pt - pad_l - pad_r)
    avail_h = max(14.0, h_pt - pad_t - pad_b)
    scale_user = max(0.3, min(1.0, _to_float(elem.get("scale"), 0.96)))
    sc = min(avail_w / span_x, avail_h / span_y) * scale_user

    draw_w = span_x * sc
    draw_h = span_y * sc
    ox = x_pt + pad_l + (avail_w - draw_w) / 2.0
    oy = y_bot_pt + pad_b + (avail_h - draw_h) / 2.0

    def to_pt(xm, ym):
        return ox + (xm - min_x) * sc, oy + (ym - min_y) * sc

    # 1. Фон стеклопакетов в печатных формах — БЕЗ голубой заливки (чисто белый)
    # 1.5. Подготовка безопасных внутренних проёмов и подписей заполнений
    show_sp_dims = bool(elem.get("show_sp_dims", False))
    show_names = bool(elem.get("show_names", True))

    def _safe_inner_box_pt(box_mm):
        bx0, by0, bx1, by1 = box_mm
        p0 = to_pt(bx0, by0)
        p1 = to_pt(bx1, by1)
        x_a, x_b = min(p0[0], p1[0]), max(p0[0], p1[0])
        y_a, y_b = min(p0[1], p1[1]), max(p0[1], p1[1])
        return x_a, y_a, x_b, y_b

    # 2. Заливка и диагональная штриховка сэндвич-панелей + подготовка подложек строго ДО профилей/штапиков
    sandwich_fills: dict[int, str] = {}
    prepared_badges: list[dict[str, Any]] = []
    for idx_inf, inf in enumerate(matched_infills):
        x_a, y_a, x_b, y_b = _safe_inner_box_pt(inf["box"])
        if inf.get("kind") == "sandwich":
            sw_fill = (
                _cp_mod._resolve_sandwich_fill_color(inf, rama_profile_colors, default_profile_fill)
                if _cp_mod is not None else "#ffffff"
            )
            if sw_fill.lower() == "#f1f5f9":
                sw_fill = "#ffffff"
            sandwich_fills[idx_inf] = sw_fill
            _pdf_draw_sandwich_hatch(c, x_a, y_a, x_b, y_b, fill_hex=sw_fill)

        if not (show_names or show_sp_dims):
            continue
        cell_w, cell_h = x_b - x_a, y_b - y_a
        if cell_w < 16.0 or cell_h < 11.0:
            continue

        lines = []
        if show_names:
            sp_l = clean_str(inf.get("spname") or inf.get("label")).lstrip("*").strip()
            if sp_l:
                lines.append(sp_l)
            col_l = clean_str(inf.get("colorname"))
            if col_l and col_l.lower() not in sp_l.lower():
                lines.append(col_l)
        if show_sp_dims:
            lv, hv = _to_float(inf.get("l_mm")), _to_float(inf.get("h_mm"))
            if lv > 0 and hv > 0:
                lines.append(f"{round(lv):.0f} × {round(hv):.0f}")
        if not lines:
            continue

        fn_b = _pick_rl_font(bold=True)
        # Подбираем размер шрифта так, чтобы текст целиком помещался внутри светового проёма
        short_l = clean_str(inf.get("short_label"))
        cand_lists = [lines]
        if short_l and (len(lines) > 1 or len(lines[0]) > len(short_l)):
            cand_lists.append([short_l])

        chosen = None
        for clines in cand_lists:
            fs_try = min(6.0, cell_h / (len(clines) * 1.45))
            while fs_try >= 3.6:
                fitted = [_fit_text_rl(ln, fn_b, fs_try, cell_w - 4.0) for ln in clines]
                max_tw = max((pdfmetrics.stringWidth(ln, fn_b, fs_try) for ln in fitted), default=0.0)
                lh = fs_try * 1.22
                tot_th = lh * len(fitted)
                if max_tw <= cell_w - 3.5 and tot_th <= cell_h - 3.0 and all(fitted):
                    chosen = (fs_try, fitted, max_tw, lh, tot_th)
                    break
                fs_try -= 0.4
            if chosen is not None:
                break

        if chosen is None:
            continue

        fs_b, fitted, max_tw, lh, tot_th = chosen
        cx = (x_a + x_b) / 2.0
        cy = (y_a + y_b) / 2.0
        prepared_badges.append({
            "cx": cx, "cy": cy, "fs": fs_b, "fitted": fitted, "lh": lh, "tot_th": tot_th,
        })

        # Подложку рисуем ТОЛЬКО для сэндвича и СТРОГО ДО профилей/штапиков (никогда не затирает штапик!)
        if inf.get("kind") == "sandwich":
            px0 = max(x_a + 1.0, cx - max_tw / 2.0 - 1.5)
            py0 = max(y_a + 1.0, cy - tot_th / 2.0 - 1.0)
            px1 = min(x_b - 1.0, cx + max_tw / 2.0 + 1.5)
            py1 = min(y_b - 1.0, cy + tot_th / 2.0 + 1.0)
            if px1 > px0 and py1 > py0:
                c.saveState()
                c.setFillColor(_parse_hex_color(sandwich_fills.get(idx_inf, "#ffffff"), rl_colors.white))
                c.rect(px0, py0, px1 - px0, py1 - py0, stroke=0, fill=1)
                c.restoreState()

    # 3. Профили: рамы/пороги -> импосты/штульпы/шпросы -> створки
    prof_lw = 0.55
    for target_pt in (1, 3, 2):
        for p, poly, _base in parsed:
            if _to_int(p.get("PROFILTYPE")) != target_pt:
                continue
            mname = clean_str(p.get("MATNAME")).lower()
            is_shpr = _fb_is_shpros_name(mname)
            if target_pt == 1 and "порог" in mname:
                fill_col = "#94a3b8"
            else:
                fill_col = _fb_resolve_pale_color(p.get("MATCOLOR"), kon_color_fallback)
            pts_pt = [to_pt(*pt) for pt in poly]
            _pdf_draw_poly(c, pts_pt, fill_col, "#1e293b", lw=0.38 if is_shpr else prof_lw)

    # 3.1. Штапики (PROFILTYPE=5) поверх стекла/сэндвича
    for bp in bead_parts:
        poly = _fb_parse_pts(bp.get("GEOMETRY")) or _fb_parse_pts(bp.get("GEOMETRYB"))
        if not poly:
            continue
        fill_col = _fb_resolve_pale_color(bp.get("MATCOLOR"), kon_color_fallback)
        _pdf_draw_poly(c, [to_pt(*pt) for pt in poly], fill_col, "#1e293b", lw=0.4)

    # 4. Створки: линии открывания (#2563eb), ручки, замки, петли
    sashes: dict[tuple, list] = {}
    for p, poly, base in parsed:
        if _to_int(p.get("PROFILTYPE")) == 2:
            sashes.setdefault((p.get("RAMAID"), p.get("OBJID")), []).append((p, poly, base))

    sash_entries, door_sash_count = [], 0
    for _skey, sash_bars in sashes.items():
        open_info = handle_bar = fallback_open_type = None
        for p, poly, base in sash_bars:
            cd_base = clean_str(p.get("CODE_DETAL")).split()[0] if clean_str(p.get("CODE_DETAL")) else ""
            if isinstance(openings, dict) and cd_base in openings:
                open_info = openings[cd_base]
            if clean_str(p.get("RUCHKA")) not in ("", "0", "0.0", "False"):
                handle_bar = (p, poly, base)
            if p.get("OPENTYPE") not in (None, "", "\\N"):
                try:
                    fallback_open_type = int(p.get("OPENTYPE"))
                except Exception:
                    pass
        is_door = (
            _cp_mod._is_door_sash(sash_bars, open_info)
            if _cp_mod is not None
            else any(any(tok in clean_str(p.get("MATNAME")).lower() for tok in ("двер", "т118", "t118", "т94", "t94")) for p, _, _ in sash_bars)
        )
        if is_door:
            door_sash_count += 1
        sash_entries.append((sash_bars, open_info, handle_bar, fallback_open_type, is_door))

    base3_hinges_per_door = (
        max(2, int(round(door_hinges_base3 / door_sash_count)))
        if (door_sash_count > 0 and door_hinges_base3 > 0) else 0
    )

    for sash_bars, open_info, handle_bar, fallback_open_type, is_door in sash_entries:
        s_xs = [pt[0] for _, poly, _ in sash_bars for pt in poly]
        s_ys = [pt[1] for _, poly, _ in sash_bars for pt in poly]
        if not s_xs or not s_ys:
            continue
        sx_min, sx_max, sy_min, sy_max = min(s_xs), max(s_xs), min(s_ys), max(s_ys)
        ux, uy = sorted({round(x, 1) for x in s_xs}), sorted({round(y, 1) for y in s_ys})
        ix0, ix1 = (ux[1], ux[-2]) if len(ux) >= 4 else (sx_min + 55.0, sx_max - 55.0)
        iy0, iy1 = (uy[1], uy[-2]) if len(uy) >= 4 else (sy_min + 55.0, sy_max - 55.0)

        tname = (open_info or {}).get("type", "")
        napr = (open_info or {}).get("napr", "")
        if not tname and (fallback_open_type or handle_bar):
            if fallback_open_type == 4:
                tname = "О"
            else:
                tname = "П"
                if fallback_open_type == 2 or (handle_bar and clean_str(handle_bar[0].get("ORIENT")).upper() == "Л"):
                    napr = "Пр"
                elif fallback_open_type == 1 or (handle_bar and clean_str(handle_bar[0].get("ORIENT")).upper() == "П"):
                    napr = "Лв"

        c.saveState()
        c.setStrokeColor(rl_colors.HexColor("#2563eb"))
        c.setLineWidth(0.55)
        if tname in ("П", "ПО", "П/О"):
            if napr == "Пр":
                a, b, d = to_pt(ix1, iy0), to_pt(ix0, (iy0 + iy1) / 2.0), to_pt(ix1, iy1)
                c.line(a[0], a[1], b[0], b[1]); c.line(b[0], b[1], d[0], d[1])
            elif napr == "Лв":
                a, b, d = to_pt(ix0, iy0), to_pt(ix1, (iy0 + iy1) / 2.0), to_pt(ix0, iy1)
                c.line(a[0], a[1], b[0], b[1]); c.line(b[0], b[1], d[0], d[1])
        if tname in ("ПО", "П/О", "О"):
            a, b, d = to_pt(ix0, iy0), to_pt((ix0 + ix1) / 2.0, iy1), to_pt(ix1, iy0)
            c.line(a[0], a[1], b[0], b[1]); c.line(b[0], b[1], d[0], d[1])
        c.restoreState()

        if handle_bar:
            hp, hpoly, _hb = handle_bar
            px_h, py_h = to_pt(
                sum(pt[0] for pt in hpoly) / len(hpoly),
                sum(pt[1] for pt in hpoly) / len(hpoly),
            )
            scx_pt, scy_pt = to_pt((sx_min + sx_max) / 2.0, (sy_min + sy_max) / 2.0)
            is_h_handle = clean_str(hp.get("ORIENT2")).upper() == "H"
            _pdf_draw_handle(c, px_h, py_h, scx_pt, scy_pt, is_horizontal=is_h_handle, is_door=is_door, pt_per_mm=sc)

        hinge_seg = None
        if _cp_mod is not None:
            try:
                hinge_seg = _cp_mod._find_hinge_segment(sash_bars, handle_bar, tname, napr, sx_min, sx_max, sy_min, sy_max)
            except Exception:
                hinge_seg = None
        if hinge_seg:
            if is_door:
                h_cnt = base3_hinges_per_door
                if h_cnt <= 0 and open_info:
                    m_h = re.search(r"(\d+)\s*шт", clean_str(open_info.get("name")).lower())
                    if m_h:
                        h_cnt = max(2, int(m_h.group(1)))
                h_cnt = h_cnt if h_cnt > 0 else 3
            else:
                h_cnt = 2
            _pdf_draw_hinges(c, to_pt(*hinge_seg[0]), to_pt(*hinge_seg[1]), h_cnt, is_door, pt_per_mm=sc)

    # 5. Надписи заполнений (прозрачный текст без белой/цветной плашки — не затирает штапики и профили!)
    if prepared_badges:
        fn_b = _pick_rl_font(bold=True)
        c.saveState()
        c.setFillColor(rl_colors.HexColor("#0f172a"))
        for bdg in prepared_badges:
            c.setFont(fn_b, bdg["fs"])
            cx, cy, lh, tot_th = bdg["cx"], bdg["cy"], bdg["lh"], bdg["tot_th"]
            for li, ln in enumerate(bdg["fitted"]):
                ly = cy + tot_th / 2.0 - (li + 0.82) * lh
                c.drawCentredString(cx, ly, ln)
        c.restoreState()

    # 6. Все размерные линии строго СНАРУЖИ чертежа (слева, справа, снизу, сверху)
    if show_dims:
        x0_p, y0_p = to_pt(min_x, min_y)
        x1_p, y1_p = to_pt(max_x, max_y)

        c.saveState()
        # 6.1. ЛЕВАЯ сторона (левые импосты + общий габарит высоты)
        outer_x = x0_p - 8.5 - left_tier_cnt * tier_step
        c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
        c.setLineWidth(0.4)
        c.line(x0_p - 1.5, y0_p, outer_x - 2.0, y0_p)
        c.line(x0_p - 1.5, y1_p, outer_x - 2.0, y1_p)

        for item in left_dims:
            dim_x = x0_p - 8.5 - item["tier"] * tier_step
            _, ay_p = to_pt(min_x, item["axis"])
            _, oy_p = to_pt(min_x, item["origin"])
            col = "#1d4ed8" if item["kind"] == "frame" else "#0f766e"
            c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
            c.setLineWidth(0.35)
            c.line(x0_p - 1.2, ay_p, dim_x - 1.8, ay_p)
            if abs(item["origin"] - min_y) > 1.0:
                c.line(x0_p - 1.2, oy_p, dim_x - 1.8, oy_p)
            c.setStrokeColor(_parse_hex_color(col))
            c.setLineWidth(0.55)
            c.line(dim_x, ay_p, dim_x, oy_p)
            _pdf_draw_dim_label(c, dim_x, (oy_p + ay_p) / 2.0, f"{round(item['dist']):.0f}", color_hex=col, angle=90, fs=5.2)

        c.setStrokeColor(rl_colors.HexColor("#334155"))
        c.setLineWidth(0.65)
        c.line(outer_x, y0_p, outer_x, y1_p)
        _pdf_draw_dim_label(c, outer_x, (y0_p + y1_p) / 2.0, f"{round(span_y):.0f}", color_hex="#0f172a", angle=90, fs=5.8)

        # 6.2. ПРАВАЯ сторона (правые и вынесенные импосты / створочные импосты)
        for item in right_dims:
            dim_x = x1_p + 8.5 + item["tier"] * tier_step
            _, ay_p = to_pt(max_x, item["axis"])
            _, oy_p = to_pt(max_x, item["origin"])
            col = "#1d4ed8" if item["kind"] == "frame" else "#0f766e"
            c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
            c.setLineWidth(0.35)
            c.line(x1_p + 1.2, ay_p, dim_x + 1.8, ay_p)
            c.line(x1_p + 1.2, oy_p, dim_x + 1.8, oy_p)
            c.setStrokeColor(_parse_hex_color(col))
            c.setLineWidth(0.55)
            c.line(dim_x, ay_p, dim_x, oy_p)
            _pdf_draw_dim_label(c, dim_x, (oy_p + ay_p) / 2.0, f"{round(item['dist']):.0f}", color_hex=col, angle=90, fs=5.2)

        # 6.3. НИЖНЯЯ сторона (вертикальные импосты + общий габарит ширины)
        outer_y = y0_p - 8.5 - bottom_tier_cnt * tier_step
        c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
        c.setLineWidth(0.4)
        c.line(x0_p, y0_p - 1.5, x0_p, outer_y - 2.0)
        c.line(x1_p, y0_p - 1.5, x1_p, outer_y - 2.0)

        for item in bottom_dims:
            dim_y = y0_p - 8.5 - item["tier"] * tier_step
            ax_p, _ = to_pt(item["axis"], min_y)
            ox_p, _ = to_pt(item["origin"], min_y)
            col = "#1d4ed8" if item["kind"] == "frame" else "#0f766e"
            c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
            c.setLineWidth(0.35)
            c.line(ax_p, y0_p - 1.2, ax_p, dim_y - 1.8)
            if abs(item["origin"] - min_x) > 1.0:
                c.line(ox_p, y0_p - 1.2, ox_p, dim_y - 1.8)
            c.setStrokeColor(_parse_hex_color(col))
            c.setLineWidth(0.55)
            c.line(ox_p, dim_y, ax_p, dim_y)
            _pdf_draw_dim_label(c, (ox_p + ax_p) / 2.0, dim_y, f"{round(item['dist']):.0f}", color_hex=col, angle=0, fs=5.2)

        c.setStrokeColor(rl_colors.HexColor("#334155"))
        c.setLineWidth(0.65)
        c.line(x0_p, outer_y, x1_p, outer_y)
        _pdf_draw_dim_label(c, (x0_p + x1_p) / 2.0, outer_y, f"{round(span_x):.0f}", color_hex="#0f172a", angle=0, fs=5.8)

        # 6.4. ВЕРХНЯЯ сторона (вертикальные импосты в верхней зоне / фрамугах)
        for item in top_dims:
            dim_y = y1_p + 8.5 + item["tier"] * tier_step
            ax_p, _ = to_pt(item["axis"], max_y)
            ox_p, _ = to_pt(item["origin"], max_y)
            col = "#1d4ed8" if item["kind"] == "frame" else "#0f766e"
            c.setStrokeColor(rl_colors.HexColor("#94a3b8"))
            c.setLineWidth(0.35)
            c.line(ax_p, y1_p + 1.2, ax_p, dim_y + 1.8)
            c.line(ox_p, y1_p + 1.2, ox_p, dim_y + 1.8)
            c.setStrokeColor(_parse_hex_color(col))
            c.setLineWidth(0.55)
            c.line(ox_p, dim_y, ax_p, dim_y)
            _pdf_draw_dim_label(c, (ox_p + ax_p) / 2.0, dim_y, f"{round(item['dist']):.0f}", color_hex=col, angle=0, fs=5.2)
        c.restoreState()

    c.restoreState()


def _draw_glass_sheet_vector_pdf(c, sheet: Optional[dict], x_pt: float, y_bot_pt: float, w_pt: float, h_pt: float):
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


def render_form_to_pdf(
    form_def: dict[str, Any],
    context: dict[str, Any],
    out_pdf_path: str,
    layout_boxes_out: Optional[list[dict[str, Any]]] = None,
) -> int:
    """
    Рендерит печатную форму (form_def) в векторный PDF по данным context.
    Если передан список `layout_boxes_out`, заполняет его координатами (в мм от края страницы)
    каждого отрисованного элемента для интерактивного выделения и перемещения мышью.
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

    if layout_boxes_out is not None:
        layout_boxes_out.clear()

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

    def _record_box(elem_idx: int, etype: str, x_mm: float, y_mm: float, bw_mm: float, bh_mm: float):
        if layout_boxes_out is None:
            return
        layout_boxes_out.append({
            "elem_idx": elem_idx,
            "page": state["page_num"] - 1,
            "page_w_mm": w_mm,
            "page_h_mm": h_mm,
            "x_mm": ml + x_mm,
            "y_mm": mt + y_mm,
            "w_mm": max(4.0, bw_mm),
            "h_mm": max(3.0, bh_mm),
            "etype": etype,
            "resizable": etype in ("label", "drawable", "image", "line"),
        })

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

    def _get_table_rows(source: str, cur_item: Optional[dict]) -> list[dict]:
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

    def _render_sequence(indexed_elems: list[tuple[int, dict]], scope_vars: dict[str, Any], cur_item: Optional[dict] = None):
        i = 0
        n = len(indexed_elems)
        while i < n:
            orig_idx, elem = indexed_elems[i]
            etype = elem.get("type", "")

            if etype == "cycle_start":
                cycle_code = elem.get("cycle", "CONSTRUCTIONS")
                depth = 1
                j = i + 1
                end_elem = {}
                while j < n:
                    t_j = indexed_elems[j][1].get("type")
                    if t_j == "cycle_start":
                        depth += 1
                    elif t_j == "cycle_end":
                        depth -= 1
                        if depth == 0:
                            end_elem = indexed_elems[j][1]
                            break
                    j += 1
                body = indexed_elems[i + 1:j]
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
                _record_box(orig_idx, etype, x_mm, y_mm, w_line, max(2.5, h_line))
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

                _record_box(orig_idx, etype, x_mm, y_mm, w_box, h_box)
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
                _record_box(orig_idx, etype, x_mm, y_mm, w_box, h_box)
                if elem.get("advance_y", True):
                    state["cur_y"] = max(state["cur_y"], y_mm + h_box)

            elif etype == "drawable":
                dvar = clean_str(elem.get("var_name", "IZDCUR")).upper()
                w_box = max(12.0, _to_float(elem.get("width"), 84.0))
                h_box = max(8.0, _to_float(elem.get("height"), 68.0))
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

                _record_box(orig_idx, etype, x_mm, y_mm, w_box, h_box)
                if elem.get("advance_y", True):
                    state["cur_y"] = max(state["cur_y"], y_mm + h_box)

            elif etype == "table":
                src_code = elem.get("source", "KON_FURN_INFILL")
                cols = elem.get("columns") or DEFAULT_TABLE_COLUMNS.get(src_code) or []
                t_rows = _get_table_rows(src_code, cur_item)
                if cols and t_rows:
                    row_h = max(3.6, _to_float(elem.get("row_height"), 4.8))
                    fs = max(6.0, _to_float(elem.get("font_size"), 8.0))
                    show_hdr = bool(elem.get("show_header", True))
                    x_mm, y_mm = _resolve_xy(elem)
                    tot_w_tbl = sum(max(6.0, _to_float(col.get("width_mm"), 20.0)) for col in cols)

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

                    tbl_start_page = state["page_num"]
                    tbl_start_y = y_mm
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

                    if state["page_num"] == tbl_start_page:
                        _record_box(orig_idx, etype, x_mm, tbl_start_y, tot_w_tbl, max(row_h, y_run - tbl_start_y))
                    else:
                        _record_box(orig_idx, etype, x_mm, 0.0, tot_w_tbl, max(row_h, y_run))

                    if elem.get("advance_y", True):
                        state["cur_y"] = max(state["cur_y"], y_run)

            i += 1

    _draw_page_header()
    root_vars = dict(context.get("globals") or {})
    root_vars.setdefault("Counter", "0")
    root_vars.setdefault("CycleCounter", "1")
    root_vars["PageNum"] = "1"

    indexed = list(enumerate(form_def.get("elements") or []))
    _render_sequence(indexed, root_vars, cur_item=None)

    c.save()
    return state["page_num"]
