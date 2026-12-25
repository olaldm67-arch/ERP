# -*- coding: utf-8 -*-
"""
Модуль 4 (Точка входа): main_erp.py (Версия 9.0 — накопительная фильтрация по столбцам и датам)
Главное окно приложения с авторизацией пользователей, разграничением прав доступа
(CCALC.ERP_USERS по матрице 'роли.xlsx'), режимом «Только просмотр», верхней линейкой
разделов с меню «Настройки» и информационным экраном «Заказы» (точечная коррекция
статуса и заявки, каскадная фильтрация по заголовкам столбцов, настраиваемые
ограничения по датам и точность вывода чисел).
"""

import startup_debug
startup_debug.init_debug()
from startup_debug import step, log_exception, attach_tk_hook

step("01. Importing stdlib & tkinter")
import json
import os
import re
import threading
from datetime import date, datetime
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox

step("02. Importing config_db")
import config_db
from config_db import (
    SRC_DB,
    MIN_SHIP_DATE,
    connect_db,
    parse_db_date,
    format_date_obj,
    is_non_zero_flag,
    clean_str,
    ToolTip,
    StatusIconsGenerator
)
step(
    f"02a. config_db loaded: APP_ENV={getattr(config_db, 'APP_ENV', '?')}, "
    f"DB_HOST={getattr(config_db, 'DB_HOST', '?')}, SRC_DB={SRC_DB}"
)

step("03. Importing auth_users")
from auth_users import (
    UserAccount,
    ensure_users_table,
    load_users,
    LoginDialog,
    UsersAdminDialog,
    apply_readonly_mode,
)

step("03.5. Importing access_table_menu")
from access_table_menu import eval_column_filter, format_filter_short, merge_column_filter, show_access_cell_menu, show_base3_materials_dialog

step("03a. Importing sync_bus")
import sync_bus
from sync_bus import (
    CLIENT_ID,
    set_current_user_name,
    bump_sync_state,
    fetch_sync_state,
    acquire_named_lock,
    release_named_lock,
)

step("04. Importing migration_engine")
import migration_engine
from migration_engine import force_update_ship_date_and_zayavka

step("05. Importing screen_raskroy")
from screen_raskroy import RaskroyFrame

step("06. Importing screen_raskroy_glass")
from screen_raskroy_glass import RaskroyGlassFrame

step("07. Importing screen_shop_tasks")
from screen_shop_tasks import ShopTasksFrame

step("08. Importing screen_cnc")
from screen_cnc import CNCFrame

step("09. Importing screen_migration")
from screen_migration import MigrationDialog

step("10. Importing screen_about")
from screen_about import AboutFrame

step("11. Importing screen_workshop")
from screen_workshop import WorkshopFrame

step("12. Importing construction_preview")
from construction_preview import OrderConstructionsPopup

step("12a. Importing screen_svodnaya")
from screen_svodnaya import SvodnayaFrame

step("12b. Importing screen_uchet")
from screen_uchet import UchetFrame

step("12c. Importing screen_zp")
from screen_zp import ZPFrame

step("13. All top-level imports succeeded")

# Временная кнопка «Обновить из ACCESS» на экране «Выбор» (поставьте False для отключения)
ENABLE_TEMP_ACCESS_BTN = True


APP_SETTINGS_FILE = config_db.get_app_path("erp_settings.json")

DEFAULT_APP_SETTINGS = {
    "filter_min_ship_enabled": True,
    "min_ship_date": format_date_obj(MIN_SHIP_DATE) or "01.08.2026",
    "include_empty_ship_date": True,
    "filter_min_zay_enabled": False,
    "min_zay_date": format_date_obj(MIN_SHIP_DATE) or "01.08.2026",
    "auto_sync_list11_min": 20,
    "sync_poll_sec": 12,
    "precision_plosh": 2,
    "precision_ves": 1,
    "precision_plosh_sp": 2,
}


def load_app_settings() -> dict:
    cfg = dict(DEFAULT_APP_SETTINGS)
    try:
        if os.path.isfile(APP_SETTINGS_FILE):
            with open(APP_SETTINGS_FILE, "r", encoding="utf-8-sig") as f:
                raw = json.load(f)
            if isinstance(raw, dict):
                for k in cfg:
                    if k in raw and raw[k] is not None:
                        cfg[k] = raw[k]
    except Exception as exc:
        print(f"[main_erp] Ошибка чтения {APP_SETTINGS_FILE}: {exc}")

    # Приводим типы к безопасным значениям
    cfg["filter_min_ship_enabled"] = bool(cfg.get("filter_min_ship_enabled", True))
    cfg["include_empty_ship_date"] = bool(cfg.get("include_empty_ship_date", True))
    cfg["filter_min_zay_enabled"] = bool(cfg.get("filter_min_zay_enabled", False))
    try:
        cfg["auto_sync_list11_min"] = max(0, min(180, int(cfg.get("auto_sync_list11_min", 20))))
    except (ValueError, TypeError):
        cfg["auto_sync_list11_min"] = 20
    try:
        cfg["sync_poll_sec"] = max(0, min(300, int(cfg.get("sync_poll_sec", 12))))
    except (ValueError, TypeError):
        cfg["sync_poll_sec"] = 12

    for pkey, pdef in (("precision_plosh", 2), ("precision_ves", 1), ("precision_plosh_sp", 2)):
        try:
            cfg[pkey] = max(0, min(4, int(cfg.get(pkey, pdef))))
        except (ValueError, TypeError):
            cfg[pkey] = pdef

    d_ship = parse_db_date(cfg.get("min_ship_date"))
    if d_ship is not None:
        config_db.MIN_SHIP_DATE = d_ship
        cfg["min_ship_date"] = format_date_obj(d_ship)
    else:
        cfg["min_ship_date"] = format_date_obj(MIN_SHIP_DATE)

    d_zay = parse_db_date(cfg.get("min_zay_date"))
    cfg["min_zay_date"] = format_date_obj(d_zay) if d_zay is not None else format_date_obj(MIN_SHIP_DATE)
    return cfg


def save_app_settings(cfg: dict) -> None:
    clean_cfg = {k: cfg.get(k, DEFAULT_APP_SETTINGS[k]) for k in DEFAULT_APP_SETTINGS}
    with open(APP_SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(clean_cfg, f, ensure_ascii=False, indent=2)
    d_ship = parse_db_date(clean_cfg.get("min_ship_date"))
    if d_ship is not None:
        config_db.MIN_SHIP_DATE = d_ship


class AppSettingsDialog(tk.Toplevel):
    """Окно настроек среды (ограничения по датам, автообновление) и точности вывода чисел."""

    def __init__(self, parent, current_settings: dict, on_apply, initial_tab: int = 0):
        super().__init__(parent)
        self.title("Настройки программы и среды")
        self.geometry("560x470")
        self.minsize(480, 380)
        self.transient(parent)
        self.grab_set()

        self.cur = dict(current_settings)
        self.on_apply = on_apply

        self._build_ui(initial_tab=initial_tab)
        self.bind("<Escape>", lambda _e: self.destroy())

    def _make_date_field(self, parent_frame, init_str: str):
        try:
            from tkcalendar import DateEntry
            w = DateEntry(parent_frame, width=13, date_pattern="dd.mm.yyyy", font=("Segoe UI", 9))
            d_obj = parse_db_date(init_str)
            if d_obj:
                w.set_date(d_obj)
            return w, None
        except ImportError:
            var = tk.StringVar(value=init_str)
            w = ttk.Entry(parent_frame, textvariable=var, width=14, font=("Segoe UI", 9))
            return w, var

    def _build_ui(self, initial_tab: int = 0):
        nb = ttk.Notebook(self)
        nb.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(10, 6))

        # --- ВКЛАДКА 1: НАЧАЛЬНЫЕ НАСТРОЙКИ СРЕДЫ И ФИЛЬТРЫ ДАТ ---
        tab_env = ttk.Frame(nb, padding=12)
        nb.add(tab_env, text=" 📅 Начальные настройки среды ")

        env_box = ttk.LabelFrame(tab_env, text="Текущая среда подключения", padding=(10, 6))
        env_box.pack(side=tk.TOP, fill=tk.X, pady=(0, 10))
        env_txt = (
            f"Профиль: {config_db.APP_ENV}  |  БД: {config_db.DB_HOST}:{config_db.DB_PORT} ({config_db.SRC_DB})\n"
            f"Access: {config_db.ACCESS_DIR}\n"
            f"DBF: {config_db.DBF_DIR}"
        )
        ttk.Label(env_box, text=env_txt, font=("Segoe UI", 8), foreground="#334155").pack(anchor=tk.W)

        date_box = ttk.LabelFrame(tab_env, text="Ограничение отображения заказов в окне «Заказы»", padding=(10, 8))
        date_box.pack(side=tk.TOP, fill=tk.X, pady=(0, 10))

        row1 = ttk.Frame(date_box)
        row1.pack(fill=tk.X, pady=3)
        self.var_ship_en = tk.BooleanVar(value=bool(self.cur.get("filter_min_ship_enabled", True)))
        ttk.Checkbutton(
            row1, text="Дата отгрузки не раньше (ДД.ММ.ГГГГ):", variable=self.var_ship_en
        ).pack(side=tk.LEFT)
        self.w_min_ship, self._var_min_ship = self._make_date_field(row1, str(self.cur.get("min_ship_date") or ""))
        self.w_min_ship.pack(side=tk.RIGHT)

        row1b = ttk.Frame(date_box)
        row1b.pack(fill=tk.X, pady=(2, 6), padx=(22, 0))
        self.var_empty_ship = tk.BooleanVar(value=bool(self.cur.get("include_empty_ship_date", True)))
        ttk.Checkbutton(
            row1b, text="Показывать заказы с пустой датой отгрузки", variable=self.var_empty_ship
        ).pack(side=tk.LEFT)

        row2 = ttk.Frame(date_box)
        row2.pack(fill=tk.X, pady=3)
        self.var_zay_en = tk.BooleanVar(value=bool(self.cur.get("filter_min_zay_enabled", False)))
        ttk.Checkbutton(
            row2, text="Дата заявки не раньше (ДД.ММ.ГГГГ):", variable=self.var_zay_en
        ).pack(side=tk.LEFT)
        self.w_min_zay, self._var_min_zay = self._make_date_field(row2, str(self.cur.get("min_zay_date") or ""))
        self.w_min_zay.pack(side=tk.RIGHT)

        sync_box = ttk.LabelFrame(tab_env, text="Многопользовательская синхронизация и отгрузки", padding=(10, 8))
        sync_box.pack(side=tk.TOP, fill=tk.X)
        row_sync = ttk.Frame(sync_box)
        row_sync.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(row_sync, text="Автообновление LIST11 (2010.mdb), мин (0 = выкл):").pack(side=tk.LEFT)
        self.var_sync_min = tk.IntVar(value=int(self.cur.get("auto_sync_list11_min", 20)))
        ttk.Spinbox(row_sync, from_=0, to=180, increment=5, textvariable=self.var_sync_min, width=7).pack(side=tk.RIGHT)

        row_poll = ttk.Frame(sync_box)
        row_poll.pack(fill=tk.X)
        ttk.Label(row_poll, text="Проверка изменений других ПК (MySQL), сек (0 = выкл):").pack(side=tk.LEFT)
        self.var_poll_sec = tk.IntVar(value=int(self.cur.get("sync_poll_sec", 12)))
        ttk.Spinbox(row_poll, from_=0, to=300, increment=2, textvariable=self.var_poll_sec, width=7).pack(side=tk.RIGHT)

        # --- ВКЛАДКА 2: ТОЧНОСТЬ ВЫВОДИМЫХ РЕЗУЛЬТАТОВ ---
        tab_prec = ttk.Frame(nb, padding=12)
        nb.add(tab_prec, text=" 🔢 Точность результатов ")

        prec_box = ttk.LabelFrame(
            tab_prec, text="Количество знаков после запятой в таблице «Заказы» и строке итогов", padding=(12, 10)
        )
        prec_box.pack(side=tk.TOP, fill=tk.X)

        self.var_p_plosh = tk.IntVar(value=int(self.cur.get("precision_plosh", 2)))
        self.var_p_ves = tk.IntVar(value=int(self.cur.get("precision_ves", 1)))
        self.var_p_sp = tk.IntVar(value=int(self.cur.get("precision_plosh_sp", 2)))

        for r_idx, (lbl_txt, var_p) in enumerate((
            ("Площадь заказа (м²):", self.var_p_plosh),
            ("Вес заказа (кг):", self.var_p_ves),
            ("Площадь стеклопакетов (м²):", self.var_p_sp),
        )):
            rf = ttk.Frame(prec_box)
            rf.pack(fill=tk.X, pady=6)
            ttk.Label(rf, text=lbl_txt, font=("Segoe UI", 9)).pack(side=tk.LEFT)
            sp = ttk.Spinbox(rf, from_=0, to=4, increment=1, textvariable=var_p, width=6, command=self._update_preview)
            sp.pack(side=tk.RIGHT)
            var_p.trace_add("write", lambda *_: self._update_preview())

        self.lbl_prec_preview = ttk.Label(
            tab_prec, text="", font=("Segoe UI", 9, "bold"), foreground="#1d4ed8", padding=(4, 14)
        )
        self.lbl_prec_preview.pack(side=tk.TOP, anchor=tk.W)
        self._update_preview()

        if initial_tab in (0, 1):
            nb.select(initial_tab)

        # --- НИЖНЯЯ ПАНЕЛЬ ---
        btn_bar = ttk.Frame(self, padding=(10, 8))
        btn_bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(btn_bar, text="🔄 По умолчанию", command=self._reset_defaults).pack(side=tk.LEFT)
        ttk.Button(btn_bar, text="Отмена", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(
            btn_bar, text="💾 Сохранить и применить",
            bg="#16a34a", fg="#ffffff", activebackground="#15803d", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=4, cursor="hand2",
            command=self._save_and_close,
        ).pack(side=tk.RIGHT)

    def _update_preview(self):
        def _safe_p(v, d):
            try:
                return max(0, min(4, int(v.get())))
            except (tk.TclError, ValueError):
                return d
        p1 = _safe_p(self.var_p_plosh, 2)
        p2 = _safe_p(self.var_p_ves, 1)
        p3 = _safe_p(self.var_p_sp, 2)
        self.lbl_prec_preview.configure(
            text=f"Пример отображения:   Площадь = {12.3456:.{p1}f}   |   Вес = {148.64:.{p2}f}   |   Пл. пак. = {9.4281:.{p3}f}"
        )

    def _set_date_widget(self, widget, var_or_none, date_str: str):
        d_obj = parse_db_date(date_str)
        if hasattr(widget, "set_date") and d_obj:
            widget.set_date(d_obj)
        elif var_or_none is not None:
            var_or_none.set(date_str)

    def _reset_defaults(self):
        d = DEFAULT_APP_SETTINGS
        self.var_ship_en.set(d["filter_min_ship_enabled"])
        self._set_date_widget(self.w_min_ship, self._var_min_ship, d["min_ship_date"])
        self.var_empty_ship.set(d["include_empty_ship_date"])
        self.var_zay_en.set(d["filter_min_zay_enabled"])
        self._set_date_widget(self.w_min_zay, self._var_min_zay, d["min_zay_date"])
        self.var_sync_min.set(d["auto_sync_list11_min"])
        self.var_poll_sec.set(d["sync_poll_sec"])
        self.var_p_plosh.set(d["precision_plosh"])
        self.var_p_ves.set(d["precision_ves"])
        self.var_p_sp.set(d["precision_plosh_sp"])

    def _save_and_close(self):
        raw_ship = self.w_min_ship.get().strip()
        raw_zay = self.w_min_zay.get().strip()
        d_ship = parse_db_date(raw_ship)
        d_zay = parse_db_date(raw_zay)

        if self.var_ship_en.get() and d_ship is None:
            messagebox.showwarning("Некорректная дата", f"Укажите корректную дату отгрузки (ДД.ММ.ГГГГ): «{raw_ship}»", parent=self)
            return
        if self.var_zay_en.get() and d_zay is None:
            messagebox.showwarning("Некорректная дата", f"Укажите корректную дату заявки (ДД.ММ.ГГГГ): «{raw_zay}»", parent=self)
            return

        try:
            sync_min = max(0, min(180, int(self.var_sync_min.get())))
            poll_sec = max(0, min(300, int(self.var_poll_sec.get())))
            p_plosh = max(0, min(4, int(self.var_p_plosh.get())))
            p_ves = max(0, min(4, int(self.var_p_ves.get())))
            p_sp = max(0, min(4, int(self.var_p_sp.get())))
        except (tk.TclError, ValueError):
            messagebox.showwarning("Некорректное число", "Проверьте числовые параметры настроек.", parent=self)
            return

        new_cfg = {
            "filter_min_ship_enabled": bool(self.var_ship_en.get()),
            "min_ship_date": format_date_obj(d_ship) if d_ship else str(self.cur.get("min_ship_date") or "01.08.2026"),
            "include_empty_ship_date": bool(self.var_empty_ship.get()),
            "filter_min_zay_enabled": bool(self.var_zay_en.get()),
            "min_zay_date": format_date_obj(d_zay) if d_zay else str(self.cur.get("min_zay_date") or "01.08.2026"),
            "auto_sync_list11_min": sync_min,
            "sync_poll_sec": poll_sec,
            "precision_plosh": p_plosh,
            "precision_ves": p_ves,
            "precision_plosh_sp": p_sp,
        }
        try:
            save_app_settings(new_cfg)
        except Exception as exc:
            messagebox.showerror("Ошибка сохранения", f"Не удалось записать {APP_SETTINGS_FILE}:\n{exc}", parent=self)
            return

        if self.on_apply:
            self.on_apply(new_cfg)
        self.destroy()


class WindowProductionERP(tk.Tk):
    SUMMARY_IID = "__SUMMARY__"

    DATE_FILTER_COLS = {"date_zay", "date_ship"}
    NUM_FILTER_COLS = {"konstr", "izdel", "plosh", "ves", "sp_1k", "sp_2k", "plosh_sp"}
    FLAG_FILTER_COLS = {"shpros", "arka", "nepryamoe", "dver", "plenka", "shtulp"}

    STATUS_STAGE_META = [
        (0, "[1] Проверен",   "Проверен",    "Не проверен"),
        (1, "[2] Сводная",    "Сводная: Да", "Сводная: Нет"),
        (2, "[3] Наличие 1С", "1С: Да",      "1С: Нет"),
        (3, "[4] Списан",     "Списан",      "Не списан"),
        (4, "[5] Раскрой",    "Раскроен",    "Не раскроен"),
        (5, "[6] В цех",      "В цеху",      "Не в цеху"),
    ]

    SECTIONS = [
        "Заказы",
        "Сводная",
        "Учет",
        "Раскрой",
        "Раскрой стекла",
        "Задания в цех",
        "ЧПУ",
        "ЦЕХ",
        "ЗП",
        "О программе"
    ]

    AUTO_SYNC_LIST11_MS = 20 * 60 * 1000  # фоновое обновление LIST11 каждые 20 минут

    ACTIVE_SECTIONS = {
        "Заказы",
        "Сводная",
        "Учет",
        "Раскрой",
        "Раскрой стекла",
        "Задания в цех",
        "ЧПУ",
        "ЦЕХ",
        "ЗП",
        "О программе",
    }

    # Колонки данных в таблице «Заказы» (+ колонка #0 для квадратиков Статуса)
    ORDER_COLUMNS = [
        ("zaknum",      "№Заказа",       115, tk.W,      "№ Заказа (LIST11 / LIST1.Заказчи)"),
        ("date_zay",    "Дата",           82, tk.CENTER, "Дата заявки (LIST11 / LIST1.дата заявки)"),
        ("date_ship",   "Дата отгрузки",  95, tk.CENTER, "Дата отгрузки (LIST11.Дата отгрузки; пустая дата тоже отображается)"),
        ("zayavka",     "Заявка ✎",       82, tk.CENTER, "Заявка / № сводной и раскроя (LIST1.заявка — двойной клик для точечной коррекции)"),
        ("konstr",      "Констр",         58, tk.CENTER, "Общее количество конструкций в заказе (SUM BASE4.KOLVO)"),
        ("izdel",       "Издел",          56, tk.CENTER, "Количество изделий в заказе (BASE7: рамы PROFILTYPE=1 или створки без рамы PROFILTYPE=2; без СП, доборок, отливов и М/С)"),
        ("plosh",       "Площадь",        68, tk.E,      "Площадь заказа, м² (LIST11 / LIST1.мкв)"),
        ("ves",         "Вес",            68, tk.E,      "Общий вес заказа, кг (BASE4.VES)"),
        ("sp_1k",       "1К",             44, tk.CENTER, "Количество однокамерных стеклопакетов (BASE6)"),
        ("sp_2k",       "2К",             44, tk.CENTER, "Количество двухкамерных стеклопакетов (BASE6)"),
        ("shpros",      "ШП",             32, tk.CENTER, "Наличие шпросов в заказе (BASE7 / BASE6)"),
        ("plosh_sp",    "Пл. пак.",       68, tk.E,      "Площадь стеклопакетов, м² (BASE4.PLMKVSTEKL)"),
        ("proizvod",    "Производитель",  98, tk.W,      "Производитель профиля (LIST11 / LIST1.Проф)"),
        ("seriya",      "Серия",         100, tk.W,      "Серия профиля (LIST11 / BASE1.SERIES)"),
        ("color",       "Цвет",          110, tk.W,      "Цвет профиля (LIST11 / BASE1.COLORNAME)"),
        ("arka",        "А",              28, tk.CENTER, "Арка"),
        ("nepryamoe",   "Н",              28, tk.CENTER, "Непрямое"),
        ("dver",        "Д",              28, tk.CENTER, "Дверь"),
        ("plenka",      "П",              28, tk.CENTER, "Пленка"),
        ("shtulp",      "Ш",              28, tk.CENTER, "Штульп"),
        ("prim",        "Примечание",    180, tk.W,      "Примечание (LIST11 / LIST1.комент)"),
    ]

    def __init__(self):
        step("14. WindowProductionERP.__init__: calling tk.Tk.__init__()")
        super().__init__()
        attach_tk_hook(self)
        self._startup_ok = False

        step("15. Hiding root window (withdraw) and setting geometry")
        self.withdraw()  # Скрываем главное окно до успешной авторизации

        self.title("Управление производством окон ПВХ — ERP")
        self.geometry("1660x920")
        self.minsize(1320, 740)

        self.current_user: UserAccount | None = None

        step("16. Creating StatusIconsGenerator()")
        self.status_icons = StatusIconsGenerator()

        self.all_orders = []
        self.order_by_zaknum = {}
        self.list1_zak_col = "Заказчи"
        self.list1_zay_col = "заявка"

        self.sort_col = "date_zay"
        self.sort_desc = True
        self.column_filters = {}  # {col_id: {"op": str, "value": any, "raw": str, "label": str}}
        self._filter_popup = None
        self._updating_selection = False
        self._inline_entry = None
        self._order_preview_popup = None
        self._migration_dialog = None
        self.selected_zaknums_for_cut = []
        self._active_section = None
        self._auto_sync_after_id = None
        self._poll_after_id = None
        self._poll_running = False
        self._last_sync_revs = {}
        self._deferred_remote_notice = None
        self._summary_sync_pending = False
        self.app_settings = load_app_settings()
        self.AUTO_SYNC_LIST11_MS = int(self.app_settings.get("auto_sync_list11_min", 20)) * 60 * 1000
        self.SYNC_POLL_MS = int(self.app_settings.get("sync_poll_sec", 12)) * 1000

        # 1. Инициализация таблицы пользователей и окно входа
        step("17. Calling ensure_users_table()")
        try:
            ensure_users_table()
            step("17a. ensure_users_table() OK")
        except Exception as e:
            log_exception("ensure_users_table", type(e), e, e.__traceback__)
            messagebox.showerror("Ошибка БД", f"Не удалось инициализировать таблицу пользователей в {SRC_DB}:\n{e}")
            self.destroy()
            return

        step("18. Opening LoginDialog")
        login_dlg = LoginDialog(self, allow_cancel=True)
        step("18a. Waiting for LoginDialog (wait_window)")
        self.wait_window(login_dlg)
        if login_dlg.result_user is None:
            step("18b. LoginDialog closed without user (cancel or error) -> destroying root")
            self.destroy()
            return

        self.current_user = login_dlg.result_user
        step(
            f"19. Logged in as: {self.current_user.username} "
            f"(admin={self.current_user.is_admin}, ro={self.current_user.read_only})"
        )

        # 2. Построение интерфейса и применение прав доступа
        step("20. _setup_styles()")
        self._setup_styles()

        step("21. _build_top_nav_bar()")
        self._build_top_nav_bar()

        step("22. _build_screens_container()")
        self._build_screens_container()

        step("23. _apply_user_permissions()")
        self._apply_user_permissions(switch_to_default=True)

        step("24. deiconify() — showing main window")
        self._auto_sync_running = False
        self._startup_ok = True
        self.deiconify()
        self.after(150, self.load_orders_data)
        self._schedule_list11_auto_sync()
        self._schedule_sync_poll(initial=True)
        step("25. WindowProductionERP.__init__ finished")

    def _setup_styles(self):
        style = ttk.Style(self)
        style.configure("Treeview", rowheight=24, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    # ================== ВЕРХНЯЯ ПАНЕЛЬ РАЗДЕЛОВ И МЕНЮ «НАСТРОЙКИ» ==================
    def _build_top_nav_bar(self):
        self.nav_bar = tk.Frame(self, bg="#0f172a", height=44, padx=8, pady=5)
        self.nav_bar.pack(side=tk.TOP, fill=tk.X)

        self.nav_buttons = {}
        for sec_name in self.SECTIONS:
            is_enabled = sec_name in self.ACTIVE_SECTIONS
            btn = tk.Button(
                self.nav_bar,
                text=sec_name,
                font=("Segoe UI", 10, "bold"),
                relief=tk.FLAT,
                padx=11,
                pady=5,
                cursor="hand2" if is_enabled else "arrow",
                command=lambda s=sec_name: self.switch_screen(s)
            )
            self.nav_buttons[sec_name] = btn

        # Кнопка-меню «Настройки» справа на панели разделов
        self.btn_settings_menu = tk.Button(
            self.nav_bar,
            text="⚙ Настройки ▾",
            bg="#1e293b", fg="#f8fafc",
            activebackground="#334155", activeforeground="#ffffff",
            font=("Segoe UI", 10, "bold"),
            relief=tk.FLAT, padx=11, pady=5, cursor="hand2",
            command=self._show_settings_menu,
        )
        self.btn_settings_menu.pack(side=tk.RIGHT, padx=(6, 0))

        self.lbl_readonly_badge = tk.Label(
            self.nav_bar, text=" 🔒 Просмотр ",
            bg="#b45309", fg="#ffffff", font=("Segoe UI", 8, "bold"),
            padx=6, pady=3,
        )

    def _show_settings_menu(self):
        menu = tk.Menu(self, tearoff=0, font=("Segoe UI", 9))
        menu.add_command(
            label="📅 Начальные настройки среды (даты, автообновление)...",
            command=lambda: self.open_app_settings(initial_tab=0),
        )
        menu.add_command(
            label="🔢 Точность выводимых результатов...",
            command=lambda: self.open_app_settings(initial_tab=1),
        )
        menu.add_separator()
        menu.add_command(
            label="🔄 Сменить пользователя",
            command=self.switch_user,
        )
        if self.current_user and self.current_user.is_admin:
            menu.add_command(
                label="👥 Пользователи",
                command=self.open_users_admin,
            )

        bx = self.btn_settings_menu.winfo_rootx()
        by = self.btn_settings_menu.winfo_rooty() + self.btn_settings_menu.winfo_height()
        try:
            menu.tk_popup(bx, by)
        finally:
            menu.grab_release()

    def open_app_settings(self, initial_tab: int = 0):
        AppSettingsDialog(
            self,
            current_settings=self.app_settings,
            on_apply=self._on_app_settings_applied,
            initial_tab=initial_tab,
        )

    def _on_app_settings_applied(self, new_cfg: dict):
        old_cfg = self.app_settings
        date_changed = any(
            old_cfg.get(k) != new_cfg.get(k)
            for k in (
                "filter_min_ship_enabled", "min_ship_date",
                "include_empty_ship_date", "filter_min_zay_enabled", "min_zay_date"
            )
        )
        sync_changed = old_cfg.get("auto_sync_list11_min") != new_cfg.get("auto_sync_list11_min")
        poll_changed = old_cfg.get("sync_poll_sec") != new_cfg.get("sync_poll_sec")

        self.app_settings = dict(new_cfg)
        self.AUTO_SYNC_LIST11_MS = int(self.app_settings.get("auto_sync_list11_min", 20)) * 60 * 1000
        self.SYNC_POLL_MS = int(self.app_settings.get("sync_poll_sec", 12)) * 1000
        if sync_changed:
            self._schedule_list11_auto_sync()
        if poll_changed:
            self._schedule_sync_poll()

        if date_changed:
            self.load_orders_data()
        else:
            self._reformat_numeric_fields()
            self.refresh_orders_tree()

    def _fmt_num_setting(self, val, setting_key: str, default_digits: int) -> str:
        try:
            f = float(val or 0.0)
        except (ValueError, TypeError):
            return ""
        if abs(f) < 1e-9:
            return ""
        digits = max(0, min(4, int(self.app_settings.get(setting_key, default_digits))))
        return f"{f:.{digits}f}"

    def _reformat_numeric_fields(self):
        for item in self.all_orders:
            item["plosh"] = self._fmt_num_setting(item.get("plosh_val", 0.0), "precision_plosh", 2)
            item["ves"] = self._fmt_num_setting(item.get("ves_val", 0.0), "precision_ves", 1)
            item["plosh_sp"] = self._fmt_num_setting(item.get("plosh_sp_val", 0.0), "precision_plosh_sp", 2)

    def _is_read_only(self) -> bool:
        return bool(self.current_user and self.current_user.read_only and not self.current_user.is_admin)

    def _normalize_section_name(self, section_name: str) -> str:
        return "Заказы" if section_name == "Выбор" else section_name

    def _can_access_section(self, section_name: str) -> bool:
        if not self.current_user:
            return True
        norm = self._normalize_section_name(section_name)
        if norm == "Заказы":
            return self.current_user.can_access("Заказы") or self.current_user.can_access("Выбор")
        if norm == "Учет":
            return (
                self.current_user.can_access("Учет")
                or self.current_user.can_access("Наличие из 1С")
                or self.current_user.can_access("Выгрузка в 1С")
            )
        return self.current_user.can_access(norm)

    def _apply_user_permissions(self, switch_to_default: bool = True):
        """Применяет права текущего пользователя к меню, экранам и режиму «Только просмотр»."""
        user = self.current_user
        if not user:
            return

        set_current_user_name(user.username)
        role_tag = "Администратор" if user.is_admin else ("Только просмотр" if user.read_only else "Рабочий режим")
        env_tag = f"{config_db.APP_ENV}: {config_db.DB_HOST}"
        self.title(f"Управление производством окон ПВХ [{env_tag}] — {user.username} ({role_tag})")

        self.lbl_readonly_badge.pack_forget()
        if self._is_read_only():
            self.lbl_readonly_badge.pack(side=tk.RIGHT, padx=(4, 4))

        for sec_name in self.SECTIONS:
            btn = self.nav_buttons[sec_name]
            btn.pack_forget()
            if self._can_access_section(sec_name):
                btn.pack(side=tk.LEFT, padx=2)

        ro = self._is_read_only()
        if hasattr(self, "btn_refresh_access"):
            self.btn_refresh_access.configure(state=tk.DISABLED if ro else tk.NORMAL)
        if hasattr(self, "btn_migrate_svods"):
            self.btn_migrate_svods.configure(state=tk.DISABLED if ro else tk.NORMAL)
        if hasattr(self, "btn_add_data"):
            can_add = self._can_access_section("Добавление данных")
            self.btn_add_data.pack_forget()
            if can_add:
                self.btn_add_data.pack(side=tk.RIGHT, padx=4)
                self.btn_add_data.configure(state=tk.DISABLED if ro else tk.NORMAL)

        if hasattr(self, "workshop_screen") and hasattr(self.workshop_screen, "set_user"):
            self.workshop_screen.set_user(user)

        for sec_name, screen in self.screens.items():
            if sec_name != "Заказы":
                apply_readonly_mode(screen, ro)

        if switch_to_default or (self._active_section not in self.ACTIVE_SECTIONS) or (not self._can_access_section(self._active_section)):
            first_allowed = next(
                (s for s in self.SECTIONS if s in self.ACTIVE_SECTIONS and self._can_access_section(s)),
                None,
            )
            if first_allowed:
                self.switch_screen(first_allowed)
            else:
                for f in self.screens.values():
                    f.pack_forget()
                messagebox.showwarning(
                    "Нет доступных разделов",
                    f"У пользователя «{user.username}» не открыт ни один активный раздел.\n"
                    "Обратитесь к Администратору.",
                )

    def switch_user(self):
        cur_name = self.current_user.username if self.current_user else None
        dlg = LoginDialog(self, preselect_username=cur_name, allow_cancel=True)
        self.wait_window(dlg)
        if dlg.result_user is not None:
            self.current_user = dlg.result_user
            self._apply_user_permissions(switch_to_default=True)

    def open_users_admin(self):
        if not self.current_user or not self.current_user.is_admin:
            messagebox.showerror("Доступ запрещен", "Управление пользователями доступно только Администратору.")
            return
        dlg = UsersAdminDialog(self, self.current_user, on_users_changed=self._refresh_current_user_from_db)
        self.wait_window(dlg)

    def _refresh_current_user_from_db(self):
        if not self.current_user:
            return
        try:
            users = load_users(only_active=False)
            updated = next((u for u in users if u.id == self.current_user.id), None)
            if updated:
                self.current_user = updated
                self._apply_user_permissions(switch_to_default=False)
        except Exception:
            pass

    def _get_selected_raskroi_num(self):
        if not self.selected_zaknums_for_cut:
            return None
        first_ord = self.order_by_zaknum.get(self.selected_zaknums_for_cut[0], {})
        if first_ord.get("raskroi_num"):
            return first_ord["raskroi_num"]
        zay = str(first_ord.get("zayavka") or "").strip()
        if zay.isdigit() and int(zay) not in (0, 999):
            return zay
        return None

    def switch_screen(self, section_name, open_saved_raskroi_num=None,
                      forced_raskroi_num=None, select_svod_num=None):
        section_name = self._normalize_section_name(section_name)
        if self.current_user and not self._can_access_section(section_name):
            messagebox.showwarning(
                "Доступ ограничен",
                f"У пользователя «{self.current_user.username}» нет прав для раздела «{section_name}»."
            )
            return

        if section_name not in self.ACTIVE_SECTIONS:
            messagebox.showinfo(
                "Раздел в разработке",
                f"Раздел «{section_name}» будет подключен на следующем этапе."
            )
            return

        self._active_section = section_name
        for s_name, btn in self.nav_buttons.items():
            if s_name == section_name:
                btn.configure(bg="#2563eb", fg="#ffffff")
            elif s_name in self.ACTIVE_SECTIONS:
                btn.configure(bg="#1e293b", fg="#e2e8f0")
            else:
                btn.configure(bg="#1e293b", fg="#64748b")

        for f in self.screens.values():
            f.pack_forget()
        self.screens[section_name].pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        if section_name == "Заказы":
            self._schedule_sync_summary_widths()
        elif section_name == "Сводная":
            self.svodnaya_screen.on_activate(
                select_svod_num=select_svod_num,
                preselect_zaknums=self.selected_zaknums_for_cut,
            )
        elif section_name == "Учет":
            self.uchet_screen.on_activate()
        elif section_name == "Раскрой":
            if hasattr(self.raskroy_screen, "on_activate"):
                self.raskroy_screen.on_activate(
                    selected_zaknums=self.selected_zaknums_for_cut,
                    open_saved_raskroi_num=open_saved_raskroi_num,
                    forced_raskroi_num=forced_raskroi_num,
                )
            elif open_saved_raskroi_num is not None:
                self.raskroy_screen.load_saved_raskroi_by_num(open_saved_raskroi_num)
            else:
                self.raskroy_screen.load_and_calculate_for_orders(self.selected_zaknums_for_cut)
        elif section_name == "Раскрой стекла":
            sel_rnum = open_saved_raskroi_num if open_saved_raskroi_num is not None else self._get_selected_raskroi_num()
            self.glass_raskroy_screen.on_activate(
                selected_zaknums=self.selected_zaknums_for_cut,
                select_raskroi_num=sel_rnum
            )
        elif section_name == "Задания в цех":
            sel_rnum = open_saved_raskroi_num if open_saved_raskroi_num is not None else self._get_selected_raskroi_num()
            self.shop_tasks_screen.on_activate(
                selected_zaknums=self.selected_zaknums_for_cut,
                select_raskroi_num=sel_rnum
            )
        elif section_name == "ЦЕХ":
            self.workshop_screen.ensure_loaded()
        elif section_name == "ЗП":
            self.zp_screen.on_activate(
                selected_zaknums=self.selected_zaknums_for_cut,
                orders_source=self.all_orders,
            )
        elif section_name == "ЧПУ":
            sel_rnum = open_saved_raskroi_num if open_saved_raskroi_num is not None else self._get_selected_raskroi_num()
            self.cnc_screen.load_saved_raskrois_list(select_raskroi_num=sel_rnum)

        if self._is_read_only() and section_name != "Заказы":
            apply_readonly_mode(self.screens[section_name], True)

    def _on_open_raskroy_from_svod(self, svod_num, zaknums):
        """Открывает Раскрой для выбранной сводной (номер раскроя = номер сводной)."""
        self.selected_zaknums_for_cut = list(zaknums)

        has_saved = False
        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor() as cur:
                cur.execute(
                    f"SELECT 1 FROM `{SRC_DB}`.`RASKROI` WHERE `RASKROI_NUM` = %s LIMIT 1",
                    (int(svod_num),),
                )
                has_saved = bool(cur.fetchone())
        except Exception:
            has_saved = False
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

        if has_saved:
            self.switch_screen("Раскрой", open_saved_raskroi_num=int(svod_num))
        else:
            self.switch_screen("Раскрой", forced_raskroi_num=int(svod_num))

    def _get_list11_sync_fn(self):
        return (
            getattr(migration_engine, "sync_list11_from_2010", None)
            or getattr(migration_engine, "sync_list11_from_2010_mdb", None)
            or force_update_ship_date_and_zayavka
        )

    def _schedule_list11_auto_sync(self):
        if getattr(self, "_auto_sync_after_id", None) is not None:
            try:
                self.after_cancel(self._auto_sync_after_id)
            except Exception:
                pass
            self._auto_sync_after_id = None
        if self.AUTO_SYNC_LIST11_MS and self.AUTO_SYNC_LIST11_MS > 0:
            self._auto_sync_after_id = self.after(self.AUTO_SYNC_LIST11_MS, self._run_background_list11_sync)

    def _run_background_list11_sync(self):
        self._auto_sync_after_id = None
        if not self.winfo_exists():
            return
        if self._is_read_only() or self._auto_sync_running:
            self._schedule_list11_auto_sync()
            return
        self._auto_sync_running = True
        sync_fn = self._get_list11_sync_fn()
        sync_min = int(self.app_settings.get("auto_sync_list11_min", 20))
        fresh_guard = max(1, sync_min - 2) if sync_min > 2 else 1

        def _worker():
            err = None
            res = None
            try:
                try:
                    res = sync_fn(silent=True, skip_if_fresh_minutes=fresh_guard)
                except TypeError:
                    try:
                        res = sync_fn(silent=True)
                    except TypeError:
                        res = sync_fn()
            except Exception as exc:
                err = exc
            self.after(0, lambda r=res, e=err: self._on_background_list11_done(r, e))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_background_list11_done(self, res, err):
        self._auto_sync_running = False
        if not self.winfo_exists():
            return
        skipped = isinstance(res, dict) and bool(res.get("skipped"))
        if err is None and not skipped:
            self.load_orders_data(preserve_view=True)
            if self._active_section == "Сводная":
                self.svodnaya_screen.refresh_if_idle()
        self._schedule_list11_auto_sync()

    # ================== МНОГОПОЛЬЗОВАТЕЛЬСКИЙ ОПРОС РЕВИЗИЙ (ERP_SYNC_STATE) ==================
    def _schedule_sync_poll(self, initial: bool = False):
        if getattr(self, "_poll_after_id", None) is not None:
            try:
                self.after_cancel(self._poll_after_id)
            except Exception:
                pass
            self._poll_after_id = None
        if self.SYNC_POLL_MS and self.SYNC_POLL_MS > 0:
            delay = 2500 if initial else self.SYNC_POLL_MS
            self._poll_after_id = self.after(delay, self._run_sync_poll)

    def _run_sync_poll(self):
        self._poll_after_id = None
        if not self.winfo_exists():
            return
        if self._poll_running:
            self._schedule_sync_poll()
            return
        self._poll_running = True

        def _worker():
            state = None
            try:
                state = fetch_sync_state()
            except Exception:
                state = None
            self.after(0, lambda st=state: self._on_sync_poll_done(st))

        threading.Thread(target=_worker, daemon=True).start()

    def _is_user_editing_orders(self) -> bool:
        if self._inline_entry is not None:
            try:
                if self._inline_entry.winfo_exists():
                    return True
            except tk.TclError:
                pass
        if self._filter_popup is not None:
            try:
                if self._filter_popup.winfo_exists():
                    return True
            except tk.TclError:
                pass
        return False

    def _on_sync_poll_done(self, state):
        self._poll_running = False
        if not self.winfo_exists():
            return

        if isinstance(state, dict) and state:
            if not self._last_sync_revs:
                self._last_sync_revs = {k: v["rev"] for k, v in state.items()}
            else:
                changed_remote = []
                for area, info in state.items():
                    new_rev = int(info.get("rev") or 0)
                    old_rev = int(self._last_sync_revs.get(area, 0))
                    if new_rev > old_rev:
                        self._last_sync_revs[area] = new_rev
                        if info.get("last_client_id") != CLIENT_ID:
                            changed_remote.append((area, info))

                if changed_remote:
                    last_info = changed_remote[-1][1]
                    who = last_info.get("updated_by") or "другой ПК"
                    note = last_info.get("note") or ", ".join(a for a, _ in changed_remote)
                    t_str = datetime.now().strftime("%H:%M:%S")
                    notice = f"🔄 Обновлено ({t_str}): {who} — {note}"
                    changed_areas = {a for a, _ in changed_remote}

                    if self._is_user_editing_orders():
                        self._deferred_remote_notice = notice
                        self.lbl_vybor_status.configure(
                            text=f"⚠ {notice} (обновится сразу после завершения ввода)"
                        )
                    else:
                        self._apply_remote_refresh(changed_areas, notice)

        self._schedule_sync_poll()

    def _apply_remote_refresh(self, changed_areas: set, notice: str):
        self._deferred_remote_notice = None
        if changed_areas & {"ORDERS", "SVOD", "RASKROI", "LIST11"}:
            self.load_orders_data(preserve_view=True, status_override=notice)
        if self._active_section == "Сводная" and (changed_areas & {"SVOD", "ORDERS", "LIST11", "NOM", "RASKROI", "UCHET"}):
            try:
                self.svodnaya_screen.refresh_if_idle(remote_notice=notice)
            except Exception:
                pass
        if self._active_section == "Учет" and (changed_areas & {"UCHET", "SVOD", "NOM"}):
            try:
                self.uchet_screen.refresh_if_idle(remote_notice=notice)
            except Exception:
                pass
        if self._active_section == "ЗП" and (changed_areas & {"ORDERS", "LIST11"}):
            try:
                self.zp_screen.refresh_if_idle(remote_notice=notice)
            except Exception:
                pass

    def _build_screens_container(self):
        self.container = ttk.Frame(self)
        self.container.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.vybor_screen = ttk.Frame(self.container)

        step("22a1. Init SvodnayaFrame")
        self.svodnaya_screen = SvodnayaFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы"),
            on_svod_changed=self.load_orders_data,
            on_open_raskroy=self._on_open_raskroy_from_svod,
        )

        step("22a2. Init UchetFrame")
        self.uchet_screen = UchetFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы"),
            on_uchet_changed=self.load_orders_data,
        )

        step("22b. Init RaskroyFrame")
        self.raskroy_screen = RaskroyFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы"),
            on_raskroi_saved=self.on_raskroi_saved_callback
        )

        step("22c. Init RaskroyGlassFrame")
        self.glass_raskroy_screen = RaskroyGlassFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы"),
            app=self
        )

        step("22d. Init ShopTasksFrame")
        self.shop_tasks_screen = ShopTasksFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы")
        )

        step("22e. Init CNCFrame")
        self.cnc_screen = CNCFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы")
        )

        step("22f. Init WorkshopFrame")
        self.workshop_screen = WorkshopFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы")
        )

        step("22f2. Init ZPFrame")
        self.zp_screen = ZPFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы"),
            orders_provider=lambda: self.all_orders,
        )

        step("22g. Init AboutFrame")
        self.about_screen = AboutFrame(
            self.container,
            on_back_to_vybor=lambda: self.switch_screen("Заказы")
        )

        self.screens = {
            "Заказы": self.vybor_screen,
            "Сводная": self.svodnaya_screen,
            "Учет": self.uchet_screen,
            "Раскрой": self.raskroy_screen,
            "Раскрой стекла": self.glass_raskroy_screen,
            "Задания в цех": self.shop_tasks_screen,
            "ЧПУ": self.cnc_screen,
            "ЦЕХ": self.workshop_screen,
            "ЗП": self.zp_screen,
            "О программе": self.about_screen,
        }

        step("22h. _build_screen_vybor()")
        self._build_screen_vybor(self.vybor_screen)

    # ================== ЭКРАН «ЗАКАЗЫ» ==================
    def _build_screen_vybor(self, parent):
        toolbar = ttk.Frame(parent, padding=(8, 6))
        toolbar.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(toolbar, text="Искать в:").pack(side=tk.LEFT)
        self.var_filter_col = tk.StringVar(value="ВСЕ СТОЛБЦЫ")
        col_names_list = ["ВСЕ СТОЛБЦЫ", "Статус (1..6)"] + [c[1] for c in self.ORDER_COLUMNS]
        self.cmb_filter_col = ttk.Combobox(
            toolbar, textvariable=self.var_filter_col, values=col_names_list, state="readonly", width=16
        )
        self.cmb_filter_col.pack(side=tk.LEFT, padx=(4, 8))
        self.cmb_filter_col.bind("<<ComboboxSelected>>", lambda e: self.refresh_orders_tree())

        ttk.Label(toolbar, text="Поиск:").pack(side=tk.LEFT)
        self.var_search = tk.StringVar()
        self.var_search.trace_add("write", lambda *args: self.refresh_orders_tree())
        ttk.Entry(toolbar, textvariable=self.var_search, width=24).pack(side=tk.LEFT, padx=(4, 6))

        ttk.Button(
            toolbar, text="✕ Сброс", width=8,
            command=self.reset_all_filters
        ).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(
            toolbar, text="🔄 Обновить список", command=lambda: self.load_orders_data(preserve_view=True)
        ).pack(side=tk.RIGHT, padx=4)

        if ENABLE_TEMP_ACCESS_BTN:
            self.btn_refresh_access = ttk.Button(
                toolbar, text="📥 Обновить из ACCESS", command=self._on_refresh_from_access
            )
            self.btn_refresh_access.pack(side=tk.RIGHT, padx=4)

            self.btn_migrate_svods = ttk.Button(
                toolbar, text="📥 Миграц. СВОДНЫХ", command=self._on_migrate_svods_from_access
            )
            self.btn_migrate_svods.pack(side=tk.RIGHT, padx=4)

        self.btn_add_data = ttk.Button(
            toolbar, text="➕ Добавление данных", command=self.open_migration_dialog
        )
        self.btn_add_data.pack(side=tk.RIGHT, padx=4)

        tree_container = ttk.Frame(parent, padding=(8, 2))
        tree_container.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        col_ids = [c[0] for c in self.ORDER_COLUMNS]

        # Верхняя часть: основная таблица + вертикальный скролл
        main_tree_frame = ttk.Frame(tree_container)
        main_tree_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree_orders = ttk.Treeview(
            main_tree_frame,
            columns=col_ids,
            show="tree headings",
            selectmode="extended"
        )

        # Нижняя закреплённая 1-строчная таблица итогов (выравнивается 1-в-1 с tree_orders)
        summary_frame = ttk.Frame(tree_container)
        summary_frame.pack(side=tk.TOP, fill=tk.X)

        self.tree_summary = ttk.Treeview(
            summary_frame,
            columns=col_ids,
            show="tree",
            height=1,
            selectmode="none"
        )
        self.tree_summary.tag_configure(
            "summary",
            background="#e2e8f0",
            foreground="#0f172a",
            font=("Segoe UI", 9, "bold"),
        )

        self.tree_orders.heading("#0", text="Статус", command=lambda: self.sort_by_column("status"))
        self.tree_orders.column("#0", width=118, minwidth=112, anchor=tk.W, stretch=False)
        self.tree_summary.column("#0", width=118, minwidth=1, anchor=tk.W, stretch=False)

        self.col_titles = {"status": "Статус"}
        self.col_tooltips = {
            "#0": "Этапы заказа в LIST1:\n1 — Проверен (клик по 1-му квадрату)\n2 — Сводная создана\n"
                  "3 — Проверено наличие материала\n4 — Материал списан\n"
                  "5 — Создан и сохранен раскрой\n6 — Передан в цех\n"
                  "(ЛКМ по заголовку — сортировка; ПКМ по ячейке — меню фильтров)"
        }

        for idx, (c_id, c_title, c_width, c_anchor, c_tip) in enumerate(self.ORDER_COLUMNS, start=1):
            self.col_titles[c_id] = c_title
            self.col_tooltips[f"#{idx}"] = c_tip + "\n(ЛКМ по заголовку — сортировка; ПКМ по ячейке — меню фильтров)"
            self.tree_orders.heading(c_id, text=c_title, command=lambda col=c_id: self.sort_by_column(col))
            is_narrow_flag = c_id in ("shpros", "arka", "nepryamoe", "dver", "plenka", "shtulp")
            min_w = 24 if is_narrow_flag else 40
            self.tree_orders.column(
                c_id, width=c_width, minwidth=min_w, anchor=c_anchor, stretch=not is_narrow_flag
            )
            # В строке итогов stretch=False и minwidth=1 — ширина задаётся строго из tree_orders
            self.tree_summary.column(
                c_id, width=c_width, minwidth=1, anchor=c_anchor, stretch=False
            )

        self.sb_orders_y = ttk.Scrollbar(main_tree_frame, orient=tk.VERTICAL, command=self.tree_orders.yview)
        self.sb_orders_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_orders.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Спейсер справа у строки итогов синхронизируется с реальной шириной sb_orders_y
        self.summary_sb_spacer = ttk.Frame(summary_frame, width=17)
        self.summary_sb_spacer.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_summary.pack(side=tk.LEFT, fill=tk.X, expand=True)

        def _sync_xscroll(*args):
            self.tree_orders.xview(*args)
            self.tree_summary.xview(*args)

        def _on_orders_xscroll(first, last):
            sb_x.set(first, last)
            self.tree_summary.xview_moveto(first)

        sb_x = ttk.Scrollbar(tree_container, orient=tk.HORIZONTAL, command=_sync_xscroll)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)

        self.tree_orders.configure(yscrollcommand=self.sb_orders_y.set, xscrollcommand=_on_orders_xscroll)
        self.tree_orders.bind("<ButtonRelease-1>", self._schedule_sync_summary_widths, add="+")
        self.tree_orders.bind("<B1-Motion>", self._on_tree_drag_resize, add="+")
        self.tree_orders.bind("<Configure>", self._schedule_sync_summary_widths, add="+")
        self.sb_orders_y.bind("<Configure>", self._schedule_sync_summary_widths, add="+")

        self.tree_orders.bind("<<TreeviewSelect>>", self.on_order_tree_select)
        self.tree_orders.bind("<Double-1>", self.on_order_tree_double_click)
        self.tree_orders.bind("<Button-1>", self.on_order_tree_click)
        self.tree_orders.bind("<Button-3>", self.on_order_tree_right_click)

        self.header_tooltip = ToolTip(self.tree_orders)
        self.tree_orders.bind("<Motion>", self._on_tree_mouse_motion)
        self.tree_orders.bind("<Leave>", lambda e: self.header_tooltip.hide())

        self.lbl_vybor_status = ttk.Label(
            parent,
            text="Загрузка заказов из БД...",
            font=("Segoe UI", 9, "bold"),
            padding=(8, 4)
        )
        self.lbl_vybor_status.pack(side=tk.BOTTOM, fill=tk.X)

    def _on_tree_drag_resize(self, event):
        if self.tree_orders.identify_region(event.x, event.y) == "separator":
            self._schedule_sync_summary_widths()

    def _schedule_sync_summary_widths(self, event=None):
        if not hasattr(self, "tree_summary") or self._summary_sync_pending:
            return
        self._summary_sync_pending = True
        self.after_idle(self._sync_summary_column_widths)

    def _sync_summary_column_widths(self, event=None):
        self._summary_sync_pending = False
        if not hasattr(self, "tree_summary") or not self.tree_summary.winfo_exists():
            return
        try:
            if hasattr(self, "sb_orders_y") and hasattr(self, "summary_sb_spacer"):
                sb_w = self.sb_orders_y.winfo_width()
                if sb_w > 1:
                    self.summary_sb_spacer.configure(width=sb_w)

            w0 = int(self.tree_orders.column("#0", "width"))
            self.tree_summary.column("#0", width=w0, minwidth=1, stretch=False)
            for c_id, _, _, _, _ in self.ORDER_COLUMNS:
                w = int(self.tree_orders.column(c_id, "width"))
                self.tree_summary.column(c_id, width=w, minwidth=1, stretch=False)

            x_first = self.tree_orders.xview()[0]
            self.tree_summary.xview_moveto(x_first)
        except tk.TclError:
            pass

    def _on_tree_mouse_motion(self, event):
        region = self.tree_orders.identify("region", event.x, event.y)
        if region == "heading":
            col_ident = self.tree_orders.identify_column(event.x)
            tip_text = self.col_tooltips.get(col_ident, "")
            if tip_text:
                self.header_tooltip.show_at(tip_text, event.x_root, event.y_root)
                return
        self.header_tooltip.hide()

    # ================== МНОГОУРОВНЕВАЯ ФИЛЬТРАЦИЯ ПО ШАПКЕ ==================
    def reset_all_filters(self):
        self.var_search.set("")
        self.var_filter_col.set("ВСЕ СТОЛБЦЫ")
        self.column_filters.clear()
        self.refresh_orders_tree()

    def _clear_column_filter(self, col_id):
        if col_id in self.column_filters:
            del self.column_filters[col_id]
            self.refresh_orders_tree()

    def _clear_all_column_filters(self):
        self.column_filters.clear()
        self.refresh_orders_tree()

    def _get_orders_for_filter_choices(self, exclude_col_id):
        """Возвращает заказы, прошедшие все остальные фильтры (каскадные списки как в Excel)."""
        return [
            item for item in self.all_orders
            if self._matches_column_filters(item, exclude_col=exclude_col_id)
        ]

    def _open_column_filter_popup(self, col_id, col_title, x_root, y_root):
        if self._filter_popup is not None:
            try:
                if self._filter_popup.winfo_exists():
                    self._filter_popup.destroy()
            except tk.TclError:
                pass
            self._filter_popup = None

        dlg = tk.Toplevel(self)
        self._filter_popup = dlg
        dlg.title(f"Фильтр: {col_title}")
        dlg.transient(self)
        dlg.resizable(True, True)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())

        cur_flt = self.column_filters.get(col_id)
        source_orders = self._get_orders_for_filter_choices(col_id)

        container = ttk.Frame(dlg, padding=10)
        container.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            container, text=f"Фильтр по столбцу «{col_title}»", font=("Segoe UI", 10, "bold")
        ).pack(anchor=tk.W, pady=(0, 6))

        apply_fn = None

        # ---------- 0. СТАТУС (6 КВАДРАТОВ: ПРОВЕРЕН, СВОДНАЯ, 1С, СПИСАН, РАСКРОЙ, ЦЕХ) ----------
        if col_id == "status":
            cur_map = cur_flt["value"] if (cur_flt and cur_flt.get("op") == "status_stages") else {}
            stage_vars = {}

            def _apply_status_map(s_map: dict):
                clean_map = {int(k): bool(v) for k, v in s_map.items()}
                if not clean_map:
                    self.column_filters.pop("status", None)
                else:
                    meta_by_i = {i: (y_lbl, n_lbl) for i, _t, y_lbl, n_lbl in self.STATUS_STAGE_META}
                    parts = [
                        meta_by_i[i][0] if val else meta_by_i[i][1]
                        for i, val in sorted(clean_map.items())
                        if i in meta_by_i
                    ]
                    self.column_filters["status"] = {
                        "op": "status_stages",
                        "value": clean_map,
                        "raw": ", ".join(parts),
                        "label": "",
                    }
                self.refresh_orders_tree()
                dlg.destroy()

            # Быстрые пресеты (в один клик)
            preset_box = ttk.LabelFrame(container, text="Быстрый выбор", padding=(6, 4))
            preset_box.pack(fill=tk.X, pady=(0, 8))

            pr1 = ttk.Frame(preset_box)
            pr1.pack(fill=tk.X, pady=2)
            ttk.Button(
                pr1, text="🟩 Проверенные",
                command=lambda: _apply_status_map({0: True})
            ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))
            ttk.Button(
                pr1, text="🟥 Непроверенные",
                command=lambda: _apply_status_map({0: False})
            ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

            pr2 = ttk.Frame(preset_box)
            pr2.pack(fill=tk.X, pady=2)
            ttk.Button(
                pr2, text="🟩 Проверен, без сводной",
                command=lambda: _apply_status_map({0: True, 1: False})
            ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))
            ttk.Button(
                pr2, text="🟥 Не раскроенные",
                command=lambda: _apply_status_map({4: False})
            ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

            # Детальная настройка по всем 6 этапам
            grid_box = ttk.LabelFrame(container, text="По этапам (зелёный / красный)", padding=(6, 4))
            grid_box.pack(fill=tk.BOTH, expand=True)

            ttk.Label(grid_box, text="Этап", font=("Segoe UI", 8, "bold")).grid(row=0, column=0, sticky=tk.W, padx=(2, 6))
            ttk.Label(grid_box, text="Все", font=("Segoe UI", 8, "bold")).grid(row=0, column=1, padx=4)
            ttk.Label(grid_box, text="🟩 Да", font=("Segoe UI", 8, "bold")).grid(row=0, column=2, padx=4)
            ttk.Label(grid_box, text="🟥 Нет", font=("Segoe UI", 8, "bold")).grid(row=0, column=3, padx=4)
            ttk.Label(grid_box, text="(Да/Нет)", font=("Segoe UI", 8), foreground="#64748b").grid(row=0, column=4, padx=(4, 2))

            for r_i, (s_idx, s_title, _y_lbl, _n_lbl) in enumerate(self.STATUS_STAGE_META, start=1):
                init_v = "any"
                if s_idx in cur_map:
                    init_v = "yes" if cur_map[s_idx] else "no"
                sv = tk.StringVar(value=init_v)
                stage_vars[s_idx] = sv

                yes_cnt = sum(1 for it in source_orders if bool((it.get("stages") or (False,) * 6)[s_idx]))
                no_cnt = len(source_orders) - yes_cnt

                ttk.Label(grid_box, text=s_title, font=("Segoe UI", 9)).grid(row=r_i, column=0, sticky=tk.W, padx=(2, 6), pady=2)
                ttk.Radiobutton(grid_box, variable=sv, value="any").grid(row=r_i, column=1, padx=4)
                ttk.Radiobutton(grid_box, variable=sv, value="yes").grid(row=r_i, column=2, padx=4)
                ttk.Radiobutton(grid_box, variable=sv, value="no").grid(row=r_i, column=3, padx=4)
                ttk.Label(
                    grid_box, text=f"{yes_cnt} / {no_cnt}", font=("Segoe UI", 8), foreground="#475569"
                ).grid(row=r_i, column=4, sticky=tk.E, padx=(4, 2))

            def _apply_status():
                res_map = {}
                for s_idx, sv in stage_vars.items():
                    v = sv.get()
                    if v == "yes":
                        res_map[s_idx] = True
                    elif v == "no":
                        res_map[s_idx] = False
                _apply_status_map(res_map)

            apply_fn = _apply_status
            win_w, win_h = 370, 365

        # ---------- 1. ФЛАГИ (ШП, А, Н, Д, П, Ш) ----------
        elif col_id in self.FLAG_FILTER_COLS:
            var_flag = tk.StringVar(value=cur_flt["op"] if cur_flt else "all")
            ttk.Radiobutton(container, text="Все значения", variable=var_flag, value="all").pack(anchor=tk.W, pady=2)
            ttk.Radiobutton(container, text="Есть (отмечено)", variable=var_flag, value="flag_yes").pack(anchor=tk.W, pady=2)
            ttk.Radiobutton(container, text="Нет (пусто)", variable=var_flag, value="flag_no").pack(anchor=tk.W, pady=2)

            def _apply_flag():
                v = var_flag.get()
                if v == "all":
                    self.column_filters.pop(col_id, None)
                else:
                    lbl = "Есть" if v == "flag_yes" else "Нет"
                    self.column_filters[col_id] = {"op": v, "value": None, "raw": lbl, "label": lbl}
                self.refresh_orders_tree()
                dlg.destroy()

            apply_fn = _apply_flag
            win_w, win_h = 260, 175

        # ---------- 2. ДАТЫ (Дата, Дата отгрузки) ----------
        elif col_id in self.DATE_FILTER_COLS:
            EMPTY_DATE_LBL = "(Пусто)"
            has_empty_date = any(it.get(f"{col_id}_obj") is None for it in source_orders)
            date_objs = sorted(
                {it.get(f"{col_id}_obj") for it in source_orders if it.get(f"{col_id}_obj") is not None},
                reverse=True,
            )
            date_strs = [format_date_obj(d) for d in date_objs]
            list_keys = ([""] if has_empty_date else []) + date_strs

            mode_map = [
                ("Выбор из списка", "in"),
                ("Равно (=)", "eq"),
                ("Не равно (≠)", "ne"),
                ("Раньше (<)", "lt"),
                ("Позже (>)", "gt"),
                ("Период (от — до)", "between"),
            ]
            op_to_lbl = {op: lbl for lbl, op in mode_map}
            lbl_to_op = {lbl: op for lbl, op in mode_map}

            init_op = cur_flt["op"] if cur_flt else "in"
            var_mode = tk.StringVar(value=op_to_lbl.get(init_op, "Выбор из списка"))

            mode_row = ttk.Frame(container)
            mode_row.pack(fill=tk.X, pady=(0, 6))
            ttk.Label(mode_row, text="Условие:").pack(side=tk.LEFT)
            cmb_mode = ttk.Combobox(
                mode_row, textvariable=var_mode, values=[m[0] for m in mode_map],
                state="readonly", width=20
            )
            cmb_mode.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            body = ttk.Frame(container)
            body.pack(fill=tk.BOTH, expand=True)

            # Подпанель 2А: список дат с галочками (включая (Пусто))
            list_panel = ttk.Frame(body)
            check_vars = {}
            pre_selected = cur_flt["value"] if (cur_flt and cur_flt["op"] == "in") else None

            btns_sel = ttk.Frame(list_panel)
            btns_sel.pack(fill=tk.X, pady=(0, 4))
            ttk.Button(btns_sel, text="Все", width=6, command=lambda: [v.set(True) for v in check_vars.values()]).pack(side=tk.LEFT)
            ttk.Button(btns_sel, text="Снять", width=7, command=lambda: [v.set(False) for v in check_vars.values()]).pack(side=tk.LEFT, padx=4)

            cv = tk.Canvas(list_panel, bg="#ffffff", highlightthickness=1, highlightbackground="#cbd5e1", height=180)
            sb = ttk.Scrollbar(list_panel, orient=tk.VERTICAL, command=cv.yview)
            cv.configure(yscrollcommand=sb.set)
            sb.pack(side=tk.RIGHT, fill=tk.Y)
            cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            inner = ttk.Frame(cv)
            cv.create_window((0, 0), window=inner, anchor="nw")
            inner.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
            cv.bind("<MouseWheel>", lambda e: cv.yview_scroll(int(-1 * (e.delta / 120)), "units"))

            for ds in list_keys:
                disp = EMPTY_DATE_LBL if ds == "" else ds
                is_on = True if pre_selected is None else (ds in pre_selected)
                bv = tk.BooleanVar(value=is_on)
                check_vars[ds] = bv
                ttk.Checkbutton(inner, text=disp, variable=bv).pack(anchor=tk.W, padx=4, pady=1)

            # Подпанель 2Б: ввод/выбор 1 или 2 дат
            input_panel = ttk.Frame(body)
            try:
                from tkcalendar import DateEntry
                has_cal = True
            except ImportError:
                has_cal = False

            def _make_date_widget(parent_f, init_str):
                if has_cal:
                    w = DateEntry(parent_f, width=14, date_pattern="dd.mm.yyyy", font=("Segoe UI", 9))
                    d_init = parse_db_date(init_str)
                    if d_init:
                        w.set_date(d_init)
                    return w
                v = tk.StringVar(value=init_str)
                return ttk.Combobox(parent_f, textvariable=v, values=date_strs, width=16)

            init_d1 = ""
            init_d2 = ""
            if cur_flt and cur_flt["op"] == "between":
                init_d1 = format_date_obj(cur_flt["value"][0])
                init_d2 = format_date_obj(cur_flt["value"][1])
            elif cur_flt and cur_flt["op"] in ("eq", "ne", "lt", "gt"):
                init_d1 = format_date_obj(cur_flt["value"])
            elif date_strs:
                init_d1 = date_strs[0]
                init_d2 = date_strs[0]

            row_d1 = ttk.Frame(input_panel)
            row_d1.pack(fill=tk.X, pady=4)
            lbl_d1 = ttk.Label(row_d1, text="Дата:", width=8)
            lbl_d1.pack(side=tk.LEFT)
            w_d1 = _make_date_widget(row_d1, init_d1)
            w_d1.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

            row_d2 = ttk.Frame(input_panel)
            lbl_d2 = ttk.Label(row_d2, text="По:", width=8)
            lbl_d2.pack(side=tk.LEFT)
            w_d2 = _make_date_widget(row_d2, init_d2)
            w_d2.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

            def _toggle_date_mode(_e=None):
                op = lbl_to_op.get(var_mode.get(), "in")
                list_panel.pack_forget()
                input_panel.pack_forget()
                if op == "in":
                    list_panel.pack(fill=tk.BOTH, expand=True)
                else:
                    input_panel.pack(fill=tk.X, pady=4)
                    if op == "between":
                        lbl_d1.configure(text="С:")
                        row_d2.pack(fill=tk.X, pady=4)
                    else:
                        lbl_d1.configure(text="Дата:")
                        row_d2.pack_forget()

            cmb_mode.bind("<<ComboboxSelected>>", _toggle_date_mode)
            _toggle_date_mode()

            def _apply_date():
                op = lbl_to_op.get(var_mode.get(), "in")
                if op == "in":
                    picked = {k for k, v in check_vars.items() if v.get()}
                    if not picked or len(picked) == len(check_vars):
                        self.column_filters.pop(col_id, None)
                    else:
                        disp_picked = [EMPTY_DATE_LBL if k == "" else k for k in sorted(picked)]
                        raw_lbl = ", ".join(disp_picked[:3]) + ("..." if len(disp_picked) > 3 else "")
                        self.column_filters[col_id] = merge_column_filter(
                            self.column_filters.get(col_id),
                            {"op": "in", "value": picked, "raw": raw_lbl, "label": "Выбрано"},
                            replace_same_in=True,
                        )
                elif op == "between":
                    d1 = parse_db_date(w_d1.get().strip())
                    d2 = parse_db_date(w_d2.get().strip())
                    if not d1 or not d2:
                        messagebox.showwarning("Дата", "Укажите корректные даты периода.", parent=dlg)
                        return
                    if d1 > d2:
                        d1, d2 = d2, d1
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {
                            "op": "between", "value": (d1, d2),
                            "raw": f"{format_date_obj(d1)}..{format_date_obj(d2)}", "label": "Период"
                        },
                    )
                else:
                    d1 = parse_db_date(w_d1.get().strip())
                    if not d1:
                        messagebox.showwarning("Дата", "Некорректный формат даты.", parent=dlg)
                        return
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {
                            "op": op, "value": d1, "raw": format_date_obj(d1), "label": var_mode.get()
                        },
                    )
                self.refresh_orders_tree()
                dlg.destroy()

            apply_fn = _apply_date
            win_w, win_h = 310, 320

        # ---------- 3. ЧИСЛА (Констр, Издел, Площадь, Вес, 1К, 2К, Пл. пак., № Раскроя) ----------
        elif col_id in self.NUM_FILTER_COLS:
            mode_map = [
                ("Равно (=)", "eq"),
                ("Не равно (≠)", "ne"),
                ("Больше или равно (≥)", "ge"),
                ("Меньше или равно (≤)", "le"),
                ("Диапазон (от — до)", "between"),
            ]
            op_to_lbl = {op: lbl for lbl, op in mode_map}
            lbl_to_op = {lbl: op for lbl, op in mode_map}

            init_op = cur_flt["op"] if cur_flt else "ge"
            var_mode = tk.StringVar(value=op_to_lbl.get(init_op, "Больше или равно (≥)"))

            row_m = ttk.Frame(container)
            row_m.pack(fill=tk.X, pady=4)
            ttk.Label(row_m, text="Условие:", width=9).pack(side=tk.LEFT)
            cmb_mode = ttk.Combobox(row_m, textvariable=var_mode, values=[m[0] for m in mode_map], state="readonly")
            cmb_mode.pack(side=tk.LEFT, fill=tk.X, expand=True)

            init_v1, init_v2 = "", ""
            if cur_flt and cur_flt["op"] == "between":
                init_v1, init_v2 = str(cur_flt["value"][0]), str(cur_flt["value"][1])
            elif cur_flt and cur_flt.get("op") not in ("and", "or"):
                init_v1 = cur_flt.get("raw", "")

            row_v1 = ttk.Frame(container)
            row_v1.pack(fill=tk.X, pady=4)
            lbl_v1 = ttk.Label(row_v1, text="Значение:", width=9)
            lbl_v1.pack(side=tk.LEFT)
            var_v1 = tk.StringVar(value=init_v1)
            ent_v1 = ttk.Entry(row_v1, textvariable=var_v1)
            ent_v1.pack(side=tk.LEFT, fill=tk.X, expand=True)

            row_v2 = ttk.Frame(container)
            ttk.Label(row_v2, text="До:", width=9).pack(side=tk.LEFT)
            var_v2 = tk.StringVar(value=init_v2)
            ent_v2 = ttk.Entry(row_v2, textvariable=var_v2)
            ent_v2.pack(side=tk.LEFT, fill=tk.X, expand=True)

            def _toggle_num_mode(_e=None):
                op = lbl_to_op.get(var_mode.get(), "eq")
                if op == "between":
                    lbl_v1.configure(text="От:")
                    row_v2.pack(fill=tk.X, pady=4)
                else:
                    lbl_v1.configure(text="Значение:")
                    row_v2.pack_forget()

            cmb_mode.bind("<<ComboboxSelected>>", _toggle_num_mode)
            _toggle_num_mode()
            ent_v1.focus_set()

            def _apply_num():
                op = lbl_to_op.get(var_mode.get(), "eq")
                s1 = var_v1.get().strip().replace(",", ".")
                if not s1:
                    self.column_filters.pop(col_id, None)
                    self.refresh_orders_tree()
                    dlg.destroy()
                    return
                try:
                    v1 = float(s1)
                except ValueError:
                    messagebox.showwarning("Число", f"Некорректное число «{var_v1.get()}».", parent=dlg)
                    return
                if op == "between":
                    s2 = var_v2.get().strip().replace(",", ".")
                    try:
                        v2 = float(s2)
                    except ValueError:
                        messagebox.showwarning("Число", f"Некорректное число «{var_v2.get()}».", parent=dlg)
                        return
                    if v1 > v2:
                        v1, v2 = v2, v1
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": "between", "value": (v1, v2), "raw": f"{v1:g}..{v2:g}", "label": "От—до"},
                    )
                else:
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": op, "value": v1, "raw": f"{v1:g}", "label": var_mode.get()},
                    )
                self.refresh_orders_tree()
                dlg.destroy()

            ent_v1.bind("<Return>", lambda _e: _apply_num())
            ent_v2.bind("<Return>", lambda _e: _apply_num())
            apply_fn = _apply_num
            win_w, win_h = 300, 210

        # ---------- 4. ТЕКСТ / СПРАВОЧНИКИ (Производитель, Серия, Цвет, Заявка и т.д.) ----------
        else:
            EMPTY_LABEL = "(Пусто)"
            raw_vals = sorted(
                {str(it.get(col_id) or "").strip() for it in source_orders},
                key=lambda s: (s == "", self._natural_key(s)),
            )
            display_vals = [EMPTY_LABEL if v == "" else v for v in raw_vals]

            var_q = tk.StringVar(value=cur_flt["raw"] if (cur_flt and cur_flt["op"] == "contains") else "")
            row_q = ttk.Frame(container)
            row_q.pack(fill=tk.X, pady=(0, 6))
            ttk.Label(row_q, text="Поиск:").pack(side=tk.LEFT)
            ent_q = ttk.Entry(row_q, textvariable=var_q)
            ent_q.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            pre_selected = cur_flt["value"] if (cur_flt and cur_flt["op"] == "in") else None
            check_vars = {}
            for v in raw_vals:
                is_on = True if pre_selected is None else (v in pre_selected)
                check_vars[v] = tk.BooleanVar(value=is_on)

            btns_sel = ttk.Frame(container)
            btns_sel.pack(fill=tk.X, pady=(0, 4))

            cv = tk.Canvas(container, bg="#ffffff", highlightthickness=1, highlightbackground="#cbd5e1", height=200)
            sb = ttk.Scrollbar(container, orient=tk.VERTICAL, command=cv.yview)
            cv.configure(yscrollcommand=sb.set)
            sb.pack(side=tk.RIGHT, fill=tk.Y)
            cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            inner = ttk.Frame(cv)
            cv.create_window((0, 0), window=inner, anchor="nw")
            inner.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
            cv.bind("<MouseWheel>", lambda e: cv.yview_scroll(int(-1 * (e.delta / 120)), "units"))

            visible_keys = []

            def _rebuild_checks(*_args):
                q_low = var_q.get().strip().lower()
                for w in inner.winfo_children():
                    w.destroy()
                visible_keys.clear()
                for raw_v, disp_v in zip(raw_vals, display_vals):
                    if q_low and q_low not in disp_v.lower():
                        continue
                    visible_keys.append(raw_v)
                    ttk.Checkbutton(inner, text=disp_v, variable=check_vars[raw_v]).pack(anchor=tk.W, padx=4, pady=1)

            ttk.Button(
                btns_sel, text="Выбрать все",
                command=lambda: [check_vars[k].set(True) for k in visible_keys]
            ).pack(side=tk.LEFT)
            ttk.Button(
                btns_sel, text="Снять все",
                command=lambda: [check_vars[k].set(False) for k in visible_keys]
            ).pack(side=tk.LEFT, padx=4)

            var_q.trace_add("write", _rebuild_checks)
            _rebuild_checks()
            ent_q.focus_set()

            def _apply_text():
                picked = {k for k in visible_keys if check_vars[k].get()}
                q_txt = var_q.get().strip()
                if len(picked) == len(raw_vals) and not q_txt:
                    self.column_filters.pop(col_id, None)
                elif picked:
                    disp_picked = [EMPTY_LABEL if k == "" else k for k in sorted(picked, key=self._natural_key)]
                    raw_lbl = ", ".join(disp_picked[:3]) + ("..." if len(disp_picked) > 3 else "")
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": "in", "value": picked, "raw": raw_lbl, "label": "Выбрано"},
                        replace_same_in=True,
                    )
                elif q_txt:
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": "contains", "value": q_txt.lower(), "raw": q_txt, "label": "Содержит"},
                    )
                else:
                    self.column_filters.pop(col_id, None)
                self.refresh_orders_tree()
                dlg.destroy()

            ent_q.bind("<Return>", lambda _e: _apply_text())
            apply_fn = _apply_text
            win_w, win_h = 320, 350

        # ---------- НИЖНЯЯ ПАНЕЛЬ КНОПОК ----------
        btn_bar = ttk.Frame(dlg, padding=(10, 6))
        btn_bar.pack(side=tk.BOTTOM, fill=tk.X)

        ttk.Button(btn_bar, text="✅ Применить", command=apply_fn).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(
            btn_bar, text="Сбросить",
            command=lambda: (self._clear_column_filter(col_id), dlg.destroy())
        ).pack(side=tk.LEFT)
        if self.column_filters:
            ttk.Button(
                btn_bar, text="Сбросить всё",
                command=lambda: (self._clear_all_column_filters(), dlg.destroy())
            ).pack(side=tk.LEFT, padx=4)

        scr_w, scr_h = self.winfo_screenwidth(), self.winfo_screenheight()
        px = max(10, min(x_root, scr_w - win_w - 20))
        py = max(10, min(y_root, scr_h - win_h - 45))
        dlg.geometry(f"{win_w}x{win_h}+{px}+{py}")

    def _matches_column_filters(self, item, exclude_col=None) -> bool:
        for col_id, flt in self.column_filters.items():
            if col_id == exclude_col:
                continue
            op = flt["op"]
            target = flt["value"]

            if col_id == "status" and op == "status_stages":
                stages = item.get("stages") or (False,) * 6
                for s_idx, expected in target.items():
                    if bool(stages[s_idx]) != bool(expected):
                        return False
                continue

            if col_id in self.DATE_FILTER_COLS:
                if not eval_column_filter(item.get(col_id), flt, col_type="date", date_obj=item.get(f"{col_id}_obj")):
                    return False
            elif col_id in self.NUM_FILTER_COLS:
                if not eval_column_filter(item.get(col_id), flt, col_type="number"):
                    return False
            elif col_id in self.FLAG_FILTER_COLS:
                if not eval_column_filter(item.get(col_id), flt, col_type="flag"):
                    return False
            else:
                if not eval_column_filter(item.get(col_id), flt, col_type="text"):
                    return False

        return True

    # ================== РАБОТА С LIST1 / LIST11 / BASE1 / BASE4 / BASE6 / BASE7 ==================
    @staticmethod
    def _find_column(columns, exact_candidates, substring_candidates):
        col_map = {c.strip().lower(): c for c in columns}
        for cand in exact_candidates:
            if cand.lower() in col_map:
                return col_map[cand.lower()]
        for c in columns:
            cl = c.strip().lower()
            if any(sub.lower() in cl for sub in substring_candidates):
                return c
        return None

    @staticmethod
    def _classify_sp_chambers(spname):
        """Возвращает 1 для 1К, 2 для 2К, None для сэндвича/прочего."""
        s = clean_str(spname)
        s_low = s.lower()
        if not s_low or 'сендвич' in s_low or 'сэндвич' in s_low or 'панел' in s_low:
            return None
        m_k = re.search(r'-?\s*([123])\s*к\b', s_low)
        if m_k:
            k = int(m_k.group(1))
            return k if k in (1, 2) else None
        m_par = re.search(r'\(([^)]+)\)', s)
        hyphens = (m_par.group(1) if m_par else s).count('-')
        if hyphens == 2:
            return 1
        if hyphens >= 4:
            return 2
        return None

    def _ensure_custom_columns(self, cur):
        cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
        existing = {r['Field'].lower(): r['Field'] for r in cur.fetchall()}

        required_cols = [
            ("списан",      "TINYINT(1) DEFAULT 0"),
            ("stage_1",     "TINYINT(1) DEFAULT 0"),
            ("stage_2",     "TINYINT(1) DEFAULT 0"),
            ("stage_3",     "TINYINT(1) DEFAULT 0"),
            ("stage_4",     "TINYINT(1) DEFAULT 0"),
            ("stage_5",     "TINYINT(1) DEFAULT 0"),
            ("RASKROI_NUM", "INT DEFAULT NULL"),
        ]

        for col_name, col_def in required_cols:
            if col_name.lower() not in existing:
                try:
                    cur.execute(f"ALTER TABLE `{SRC_DB}`.`LIST1` ADD COLUMN `{col_name}` {col_def}")
                except Exception:
                    pass

    def _ensure_list1_rows(self, cur, zaknums):
        clean_zaks = sorted({str(z).strip() for z in zaknums if str(z).strip()})
        if not clean_zaks:
            return
        ph = ", ".join(["%s"] * len(clean_zaks))
        cur.execute(
            f"SELECT `{self.list1_zak_col}` FROM `{SRC_DB}`.`LIST1` "
            f"WHERE `{self.list1_zak_col}` IN ({ph})",
            tuple(clean_zaks)
        )
        existing = {clean_str(r[0]) for r in cur.fetchall()}
        missing = [(zk,) for zk in clean_zaks if zk not in existing]
        if missing:
            cur.executemany(
                f"INSERT INTO `{SRC_DB}`.`LIST1` (`{self.list1_zak_col}`) VALUES (%s)",
                missing
            )

    def on_raskroi_saved_callback(self, zaknums, raskroi_num, orphaned_zaknums=None):
        if self._is_read_only():
            return
        clean_zaks = [str(z).strip() for z in zaknums if str(z).strip()]
        orphan_zaks = [str(z).strip() for z in (orphaned_zaknums or []) if str(z).strip()]
        if not clean_zaks:
            return

        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor() as cur:
                self._ensure_list1_rows(cur, clean_zaks)
                ph_new = ", ".join(["%s"] * len(clean_zaks))
                cur.execute(
                    f"UPDATE `{SRC_DB}`.`LIST1` "
                    f"SET `RASKROI_NUM` = %s, `stage_4` = 1 "
                    f"WHERE `{self.list1_zak_col}` IN ({ph_new})",
                    tuple([int(raskroi_num)] + clean_zaks)
                )

                if orphan_zaks:
                    ph_orph = ", ".join(["%s"] * len(orphan_zaks))
                    cur.execute(
                        f"UPDATE `{SRC_DB}`.`LIST1` "
                        f"SET `RASKROI_NUM` = NULL, `stage_4` = 0 "
                        f"WHERE `{self.list1_zak_col}` IN ({ph_orph})",
                        tuple(orphan_zaks)
                    )

                bump_sync_state(
                    ["ORDERS", "RASKROI", "SVOD"],
                    note=f"Раскрой № {raskroi_num} ({len(clean_zaks)} зак.)",
                    conn=conn,
                )
                conn.commit()
        except Exception as e:
            if conn:
                try:
                    conn.rollback()
                except Exception:
                    pass
            messagebox.showerror("Ошибка записи в LIST1", f"Не удалось обновить статусы раскроя в LIST1:\n{e}")
            return
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

        r_str = str(raskroi_num)
        for zk in clean_zaks:
            order = self.order_by_zaknum.get(zk)
            if not order:
                continue
            stages = list(order['stages'])
            stages[4] = True
            order['stages'] = tuple(stages)
            order['status_score'] = sum(1 for x in stages if x)
            order['raskroi_num'] = r_str

            iid = f"zak_{zk}"
            if self.tree_orders.exists(iid):
                icon = self.status_icons.get_icon(order['stages'])
                self.tree_orders.item(iid, image=icon)

        for ozk in orphan_zaks:
            order = self.order_by_zaknum.get(ozk)
            if not order:
                continue
            stages = list(order['stages'])
            stages[4] = False
            order['stages'] = tuple(stages)
            order['status_score'] = sum(1 for x in stages if x)
            order['raskroi_num'] = ""

            iid = f"zak_{ozk}"
            if self.tree_orders.exists(iid):
                icon = self.status_icons.get_icon(order['stages'])
                self.tree_orders.item(iid, image=icon)

        orphan_msg = f" | Сброшен раскрой у: {', '.join(orphan_zaks[:4])}" if orphan_zaks else ""
        self.lbl_vybor_status.configure(
            text=f"✅ Сохранен Раскрой № {raskroi_num} для: {', '.join(clean_zaks[:5])}{orphan_msg}"
        )

    def load_orders_data(self, preserve_view: bool = False, status_override: str = None):
        step("26. load_orders_data(): connecting to DB")
        saved_y = saved_x = None
        if preserve_view and hasattr(self, "tree_orders"):
            try:
                saved_y = self.tree_orders.yview()[0]
                saved_x = self.tree_orders.xview()[0]
            except Exception:
                saved_y = saved_x = None
        self.all_orders.clear()
        self.order_by_zaknum.clear()

        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor(dictionary=True) as cur:
                self._ensure_custom_columns(cur)
                conn.commit()

                cur.execute(f"SELECT * FROM `{SRC_DB}`.`LIST11`")
                rows11 = cur.fetchall()

                cur.execute(f"SELECT * FROM `{SRC_DB}`.`LIST1`")
                rows1 = cur.fetchall()

                list1_by_zak = {}
                if rows1:
                    c1 = list(rows1[0].keys())
                    self.list1_zak_col = self._find_column(c1, ['Заказчи', 'Заказчик'], ['заказч', 'zakaz']) or c1[0]
                    self.list1_zay_col = self._find_column(c1, ['заявка', 'Заявка'], ['заявк']) or 'заявка'
                    for r1 in rows1:
                        zk = clean_str(r1.get(self.list1_zak_col))
                        if zk:
                            list1_by_zak[zk] = r1
                else:
                    self.list1_zak_col = "Заказчи"
                    self.list1_zay_col = "заявка"

                base1_by_zak = {}
                try:
                    cur.execute(f"""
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
                        WHERE ZAKNUM IS NOT NULL
                        GROUP BY ZAKNUM
                    """)
                    for rb1 in cur.fetchall():
                        zk = clean_str(rb1.get('ZAKNUM'))
                        if zk:
                            base1_by_zak[zk] = rb1
                except Exception:
                    pass

                base4_by_zak = {}
                try:
                    cur.execute(f"""
                        SELECT
                            ZAKNUM,
                            SUM(COALESCE(KOLVO, 0))      AS KONSTR_SUM,
                            SUM(COALESCE(PLMKV, 0))      AS PLMKV_SUM,
                            SUM(COALESCE(VES, 0))        AS VES_SUM,
                            SUM(COALESCE(PLMKVSTEKL, 0)) AS PL_SP_SUM
                        FROM `{SRC_DB}`.`BASE4`
                        WHERE ZAKNUM IS NOT NULL
                        GROUP BY ZAKNUM
                    """)
                    for rb4 in cur.fetchall():
                        zk = clean_str(rb4.get('ZAKNUM'))
                        if zk:
                            base4_by_zak[zk] = rb4
                except Exception:
                    pass

                izdel_by_zak = {}
                try:
                    # Подсчёт изделий точно как в zp_engine.py:
                    # изделие = уникальная часть конструкции, состоящая из рамы (PROFILTYPE=1, RAMAID>0)
                    # или створки без рамы (PROFILTYPE=2), без уплотнителей, СП, доборок, отливов и М/С.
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

                    cur.execute(f"""
                        SELECT
                            ZAKNUM,
                            COUNT(DISTINCT CONCAT_WS(
                                '|',
                                COALESCE(NULLIF(KONNUM, 0), KONID, 0),
                                COALESCE(NUMIZDELIE, 1),
                                {unit_key_expr}
                            )) AS IZDEL_CNT
                        FROM `{SRC_DB}`.`BASE7`
                        WHERE ZAKNUM IS NOT NULL
                          AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%уплотн%'
                          AND (
                              (PROFILTYPE = 1 AND COALESCE(RAMAID, 0) > 0)
                              OR PROFILTYPE = 2
                          )
                        GROUP BY ZAKNUM
                    """)
                    for rb7 in cur.fetchall():
                        zk = clean_str(rb7.get('ZAKNUM'))
                        if zk:
                            izdel_by_zak[zk] = izdel_by_zak.get(zk, 0) + int(rb7.get('IZDEL_CNT') or 0)
                except Exception:
                    pass

                shpros_zaks = set()
                try:
                    cur.execute(f"""
                        SELECT DISTINCT ZAKNUM
                        FROM `{SRC_DB}`.`BASE7`
                        WHERE ZAKNUM IS NOT NULL
                          AND (
                              LOWER(COALESCE(MATNAME, '')) LIKE '%шпрос%'
                              OR LOWER(COALESCE(MATNAME, '')) LIKE '%раскладк%'
                          )
                    """)
                    for rb7s in cur.fetchall():
                        zk = clean_str(rb7s.get('ZAKNUM'))
                        if zk:
                            shpros_zaks.add(zk)
                except Exception:
                    pass

                sp_by_zak = {}
                try:
                    cur.execute(f"""
                        SELECT ZAKNUM, SPNAME, KOLVO
                        FROM `{SRC_DB}`.`BASE6`
                        WHERE ZAKNUM IS NOT NULL
                    """)
                    for rb6 in cur.fetchall():
                        zk = clean_str(rb6.get('ZAKNUM'))
                        if not zk:
                            continue
                        sp_name_low = clean_str(rb6.get('SPNAME')).lower()
                        if 'шпрос' in sp_name_low or 'раскладк' in sp_name_low:
                            shpros_zaks.add(zk)
                        ch = self._classify_sp_chambers(rb6.get('SPNAME'))
                        if ch not in (1, 2):
                            continue
                        try:
                            qty = int(round(float(rb6.get('KOLVO') or 0)))
                        except (ValueError, TypeError):
                            qty = 0
                        if qty <= 0:
                            continue
                        rec_sp = sp_by_zak.setdefault(zk, [0, 0])
                        rec_sp[0 if ch == 1 else 1] += qty
                except Exception:
                    pass

                list11_by_zak = {}
                c11_ship = c11_date = None
                if rows11:
                    c11 = list(rows11[0].keys())
                    col11_zak = self._find_column(c11, ['Заказчи', 'Заказчик', 'Заказ', 'ZAKNUM'], ['заказ', 'zak']) or c11[0]
                    c11_ship = self._find_column(c11, ['Дата отгрузки', 'дата отгрузки', 'Отгрузка'], ['отгруз', 'ship'])
                    c11_date = self._find_column(c11, ['дата заявки', 'Дата заявки', 'Дата'], ['дата заяв', 'дата'])
                    for r11 in rows11:
                        zk11 = clean_str(r11.get(col11_zak))
                        if zk11 and zk11 not in list11_by_zak:
                            list11_by_zak[zk11] = r11

                c1_date = c1_ship = None
                if rows1:
                    c1_keys = list(rows1[0].keys())
                    c1_date = self._find_column(c1_keys, ['Дата заявки', 'дата заявки', 'Дата'], ['дата заяв'])
                    c1_ship = self._find_column(c1_keys, ['Дата отгрузки', 'дата отгрузки'], ['отгруз'])

                # Ограничения по датам из «Настройки → Начальные настройки среды» (вычисляем один раз до цикла)
                min_ship_en = bool(self.app_settings.get("filter_min_ship_enabled", True))
                min_ship_dt = parse_db_date(self.app_settings.get("min_ship_date")) if min_ship_en else None
                incl_empty_ship = bool(self.app_settings.get("include_empty_ship_date", True))
                min_zay_en = bool(self.app_settings.get("filter_min_zay_enabled", False))
                min_zay_dt = parse_db_date(self.app_settings.get("min_zay_date")) if min_zay_en else None

                all_zaks = list(dict.fromkeys(list(list1_by_zak.keys()) + list(list11_by_zak.keys())))
                for zk in all_zaks:
                    r1 = list1_by_zak.get(zk, {})
                    r11 = list11_by_zak.get(zk, {})
                    b1 = base1_by_zak.get(zk, {})
                    b4 = base4_by_zak.get(zk, {})
                    sp1, sp2 = sp_by_zak.get(zk, [0, 0])

                    d_ship = (parse_db_date(r11.get(c11_ship)) if (r11 and c11_ship) else None) or (
                        parse_db_date(r1.get(c1_ship)) if (r1 and c1_ship) else None
                    )
                    d_zay = (parse_db_date(r1.get(c1_date)) if (r1 and c1_date) else None) or (
                        parse_db_date(r11.get(c11_date)) if (r11 and c11_date) else None
                    )

                    if min_ship_dt is not None:
                        if d_ship is not None:
                            if d_ship < min_ship_dt:
                                continue
                        else:
                            if not incl_empty_ship:
                                continue
                            if d_zay is not None and d_zay < min_ship_dt:
                                continue

                    if min_zay_dt is not None:
                        if d_zay is None or d_zay < min_zay_dt:
                            continue

                    proizvod_str = clean_str(r11.get('Проф')) or clean_str(r1.get('Проф'))
                    if proizvod_str.lower() in ('ав', 'алюминий'):
                        continue

                    zay_val = clean_str(r1.get(self.list1_zay_col))
                    if zay_val.endswith('.0'):
                        zay_val = zay_val[:-2]

                    raskroi_raw = r1.get('RASKROI_NUM')
                    raskroi_str = clean_str(raskroi_raw)
                    if raskroi_str.endswith('.0'):
                        raskroi_str = raskroi_str[:-2]
                    if raskroi_str == "0":
                        raskroi_str = ""

                    konstr_raw = b4.get('KONSTR_SUM')
                    if konstr_raw is None or float(konstr_raw or 0) == 0:
                        konstr_raw = r11.get('Кол-во') if r11.get('Кол-во') is not None else r1.get('Кол-во')
                    try:
                        konstr_val = int(round(float(str(konstr_raw or 0).replace(',', '.'))))
                    except ValueError:
                        konstr_val = 0
                    konstr_str = str(konstr_val) if konstr_val > 0 else ""

                    izdel_val = izdel_by_zak.get(zk, 0)
                    izdel_str = str(izdel_val) if izdel_val > 0 else ""

                    plosh_raw = r11.get('мкв') if r11.get('мкв') is not None else r1.get('мкв')
                    if plosh_raw is None or str(plosh_raw).strip() in ('', '0', '0.0'):
                        plosh_raw = b4.get('PLMKV_SUM')
                    try:
                        plosh_val = float(str(plosh_raw or 0).replace(',', '.').strip() or 0.0)
                    except ValueError:
                        plosh_val = 0.0
                    plosh_str = self._fmt_num_setting(plosh_val, "precision_plosh", 2)

                    ves_val = float(b4.get('VES_SUM') or 0.0)
                    ves_str = self._fmt_num_setting(ves_val, "precision_ves", 1)

                    pl_sp_val = float(b4.get('PL_SP_SUM') or 0.0)
                    pl_sp_str = self._fmt_num_setting(pl_sp_val, "precision_plosh_sp", 2)

                    sp1_str = str(sp1) if sp1 > 0 else ""
                    sp2_str = str(sp2) if sp2 > 0 else ""

                    seriya_str = clean_str(r11.get('SERIES')) or clean_str(b1.get('SERIES'))
                    color_str  = clean_str(r11.get('COLORNAME')) or clean_str(b1.get('COLORNAME'))

                    has_arka = is_non_zero_flag(r11.get('KONISARKA')) or is_non_zero_flag(b1.get('KONISARKA'))
                    has_nepr = is_non_zero_flag(r11.get('KONISNOSQ')) or is_non_zero_flag(b1.get('KONISNOSQ'))
                    has_dver = is_non_zero_flag(r11.get('KONISDOOR')) or is_non_zero_flag(b1.get('KONISDOOR'))
                    has_plen = is_non_zero_flag(r11.get('KONISPLENK')) or is_non_zero_flag(b1.get('KONISPLENK'))
                    has_shtu = is_non_zero_flag(r11.get('KONHASSTLP')) or is_non_zero_flag(b1.get('KONHASSTLP'))

                    prim_str   = clean_str(r11.get('комент')) or clean_str(r1.get('комент'))
                    adress_str = clean_str(r11.get('ADRESS')) or clean_str(b1.get('ADRESS'))

                    s_checked = is_non_zero_flag(r1.get('списан'))
                    s4_done = is_non_zero_flag(r1.get('stage_4')) or bool(raskroi_str)
                    stages = (
                        s_checked,
                        is_non_zero_flag(r1.get('stage_1')),
                        is_non_zero_flag(r1.get('stage_2')),
                        is_non_zero_flag(r1.get('stage_3')),
                        s4_done,
                        is_non_zero_flag(r1.get('stage_5')),
                    )

                    order_dict = {
                        'zaknum': zk,
                        'stages': stages,
                        'status_score': sum(1 for s in stages if s),
                        'date_zay_obj': d_zay,
                        'date_ship_obj': d_ship,
                        'date_zay': format_date_obj(d_zay),
                        'date_ship': format_date_obj(d_ship),
                        'zayavka': zay_val,
                        'raskroi_num': raskroi_str,
                        'konstr': konstr_str,
                        'izdel': izdel_str,
                        'plosh_val': plosh_val,
                        'ves_val': ves_val,
                        'plosh_sp_val': pl_sp_val,
                        'plosh': plosh_str,
                        'ves': ves_str,
                        'sp_1k': sp1_str,
                        'sp_2k': sp2_str,
                        'shpros': "⬜" if (zk in shpros_zaks) else "",
                        'plosh_sp': pl_sp_str,
                        'proizvod': proizvod_str,
                        'seriya': seriya_str,
                        'color': color_str,
                        'arka': "🟨" if has_arka else "",
                        'nepryamoe': "🟨" if has_nepr else "",
                        'dver': "🟨" if has_dver else "",
                        'plenka': "🟨" if has_plen else "",
                        'shtulp': "🟨" if has_shtu else "",
                        'prim': prim_str,
                        'adress': adress_str,
                    }
                    self.all_orders.append(order_dict)
                    self.order_by_zaknum[zk] = order_dict

            step(f"26a. load_orders_data(): loaded {len(self.all_orders)} orders, refreshing tree")
            self.refresh_orders_tree()
            if saved_y is not None:
                try:
                    self.tree_orders.yview_moveto(saved_y)
                except Exception:
                    pass
            if saved_x is not None:
                try:
                    self.tree_orders.xview_moveto(saved_x)
                    self.tree_summary.xview_moveto(saved_x)
                except Exception:
                    pass
            if status_override:
                self.lbl_vybor_status.configure(text=status_override)
            step("26b. load_orders_data(): tree refreshed OK")
        except Exception as e:
            log_exception("load_orders_data", type(e), e, e.__traceback__)
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить данные из {SRC_DB}:\n{e}")
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

    # ================== ВСПЛЫВАЮЩЕЕ ОКНО МИГРАЦИИ «ДОБАВЛЕНИЕ ДАННЫХ» ==================
    def open_migration_dialog(self):
        if self._is_read_only():
            return
        if self.current_user and not self._can_access_section("Добавление данных"):
            messagebox.showwarning(
                "Доступ ограничен",
                f"У пользователя «{self.current_user.username}» нет прав для раздела «Добавление данных».",
                parent=self,
            )
            return

        if self._migration_dialog is not None:
            try:
                if self._migration_dialog.winfo_exists():
                    self._migration_dialog.deiconify()
                    self._migration_dialog.lift()
                    self._migration_dialog.focus_force()
                    return
            except tk.TclError:
                pass
            self._migration_dialog = None

        self._migration_dialog = MigrationDialog(
            self,
            on_migration_finished=self._on_migration_finished,
        )

    def _on_migration_finished(self, success: bool):
        if not self.winfo_exists():
            return
        if success:
            self.load_orders_data()
            if self._active_section == "Сводная":
                self.svodnaya_screen.refresh_all()

    # ================== ОБНОВЛЕНИЕ ОТГРУЗОК ИЗ ACCESS (2010.mdb -> LIST11) ==================
    def _on_refresh_from_access(self):
        if self._is_read_only():
            return
        if not messagebox.askyesno(
            "Обновление LIST11 из 2010.mdb",
            "Обновить таблицу отгрузок LIST11 (даты отгрузки и номера машин) напрямую из 2010.mdb [Лист1]?\n"
            "(Заявки, статусы и номера раскроя в LIST1 не изменяются.)",
            parent=self,
        ):
            return

        self.btn_refresh_access.configure(state=tk.DISABLED, text="⏳ Обновление...")
        self.lbl_vybor_status.configure(text="Чтение 2010.mdb [Лист1] → CCALC.LIST11...")
        sync_fn = self._get_list11_sync_fn()

        def _worker():
            try:
                stats = sync_fn()
                self.after(0, lambda s=stats: self._on_refresh_from_access_done(s, None))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_refresh_from_access_done(None, e))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_refresh_from_access_done(self, stats, error):
        if not self.winfo_exists():
            return
        if hasattr(self, "btn_refresh_access"):
            self.btn_refresh_access.configure(
                state=tk.DISABLED if self._is_read_only() else tk.NORMAL,
                text="📥 Обновить из ACCESS",
            )
        if error:
            self.lbl_vybor_status.configure(text="Ошибка обновления LIST11 из 2010.mdb")
            messagebox.showerror("Ошибка обновления LIST11", str(error), parent=self)
            return

        self.load_orders_data()
        if self._active_section == "Сводная":
            self.svodnaya_screen.refresh_all()
        rows_l11 = stats.get('list11_rows', stats.get('ship_date', 0)) if isinstance(stats, dict) else stats
        upd_l1 = stats.get('list1_updated', 0) if isinstance(stats, dict) else 0
        messagebox.showinfo(
            "Обновление LIST11 завершено",
            f"Отгрузки обновлены из 2010.mdb [Лист1]:\n"
            f"• Строк загружено в LIST11: {rows_l11}\n"
            f"• Обновлено отгрузок в LIST1: {upd_l1}",
            parent=self,
        )

    # ================== ВРЕМЕННАЯ МИГРАЦИЯ СВОДНЫХ (СПИСАНИЕ 2007.mdb [Лист1] -> LIST1.заявка) ==================
    @staticmethod
    def _normalize_zayavka_val(raw_val):
        """Приводит значение «заявка» из Access к int / None (если пусто) или чистой строке."""
        s = clean_str(raw_val)
        if not s:
            return None, ""
        if s.endswith(".0"):
            try:
                f = float(s)
                if f.is_integer():
                    iv = int(f)
                    return iv, str(iv)
            except ValueError:
                pass
        if s.isdigit():
            iv = int(s)
            return iv, str(iv)
        return s, s

    @classmethod
    def _sync_zayavka_from_access_2007(cls):
        """
        Читает `СПИСАНИЕ 2007.mdb` (таблица `Лист1` / `LIST1`, ReadOnly) и переписывает
        номера заявок (`заявка`) в `CCALC.LIST1` (а также обновляет `stage_1`: 1 для реальной
        сводной, 0 для 0 / 999 / пусто). Остальные статусы (`списан`, `stage_2..5`, `RASKROI_NUM`)
        и таблица `LIST11` не изменяются.
        """
        import pyodbc

        mdb_2007 = Path(config_db.ACCESS_DIR) / "СПИСАНИЕ 2007.mdb"
        if not mdb_2007.exists():
            raise FileNotFoundError(f"Файл СПИСАНИЕ 2007.mdb не найден: {mdb_2007}")

        acc_conn = None
        last_err = None
        for drv in (
            r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};",
            r"DRIVER={Microsoft Access Driver (*.mdb)};",
        ):
            try:
                acc_conn = pyodbc.connect(f"{drv}DBQ={mdb_2007};ReadOnly=1;", autocommit=True)
                break
            except Exception as exc:
                last_err = exc
        if acc_conn is None:
            raise RuntimeError(f"Не удалось открыть {mdb_2007.name} через ODBC Access: {last_err}")

        zayavka_map = {}  # zak_upper -> (zak_orig, db_val, disp_str)
        try:
            ac = acc_conn.cursor()
            tables = [row.table_name for row in ac.tables(tableType="TABLE")]
            tmap = {str(t).strip().lower(): str(t) for t in tables}
            tbl_name = tmap.get("лист1") or tmap.get("list1")
            if not tbl_name:
                raise RuntimeError(f"В {mdb_2007.name} не найдена таблица [Лист1] / [LIST1].")

            ac.execute(f"SELECT TOP 1 * FROM [{tbl_name}]")
            cols = [c[0] for c in ac.description]
            c_zak = next((c for c in cols if c.strip().lower() in ("заказчи", "заказчик", "заказ", "zaknum")), None)
            c_zay = next((c for c in cols if c.strip().lower() in ("заявка",)), None)
            if not c_zak or not c_zay:
                raise RuntimeError(
                    f"В {mdb_2007.name} [{tbl_name}] не найдены столбцы Заказчи/заявка (найдены: {cols})."
                )

            ac.execute(f"SELECT [{c_zak}], [{c_zay}] FROM [{tbl_name}] WHERE [{c_zak}] IS NOT NULL")
            for raw_zk, raw_zay in ac.fetchall():
                zk = clean_str(raw_zk)
                if not zk:
                    continue
                db_v, disp_s = cls._normalize_zayavka_val(raw_zay)
                zk_key = zk.upper()
                if zk_key not in zayavka_map:
                    zayavka_map[zk_key] = (zk, db_v, disp_s)
                else:
                    _prev_zk, prev_v, prev_s = zayavka_map[zk_key]
                    prev_is_real = isinstance(prev_v, int) and prev_v not in (0, 999)
                    new_is_real = isinstance(db_v, int) and db_v not in (0, 999)
                    if new_is_real or (not prev_is_real and disp_s and not prev_s):
                        zayavka_map[zk_key] = (zk, db_v, disp_s)
            ac.close()
        finally:
            try:
                acc_conn.close()
            except Exception:
                pass

        conn = connect_db(SRC_DB)
        got_lock = False
        lock_name = "erp_migrate_svods_lock"
        try:
            with conn.cursor(buffered=True) as cur_l:
                got_lock = acquire_named_lock(cur_l, lock_name, 10)
            if not got_lock:
                raise RuntimeError("Другой пользователь сейчас обновляет заявки. Повторите через несколько секунд.")

            updated_cnt = 0
            unchanged_cnt = 0
            inserted_cnt = 0

            with conn.cursor(buffered=True) as cur:
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                l1_cols = [r[0] for r in cur.fetchall()]
                l1_map = {c.strip().lower(): c for c in l1_cols}
                k_col = l1_map.get("заказчи") or l1_map.get("заказчик") or l1_map.get("заказ") or l1_map.get("zaknum")
                z_col = l1_map.get("заявка")
                has_stage1 = "stage_1" in l1_map
                if not k_col or not z_col:
                    raise RuntimeError(f"В {SRC_DB}.LIST1 не найдены обязательные столбцы Заказчи / заявка.")

                sel_st1 = ", `stage_1`" if has_stage1 else ", 0"
                cur.execute(
                    f"SELECT `{k_col}`, `{z_col}`{sel_st1} FROM `{SRC_DB}`.`LIST1` "
                    f"WHERE `{k_col}` IS NOT NULL AND TRIM(`{k_col}`) <> ''"
                )
                existing_l1 = {}
                for row_zk, row_zay, row_st1 in cur.fetchall():
                    rzk = clean_str(row_zk)
                    if not rzk:
                        continue
                    _, cur_disp = cls._normalize_zayavka_val(row_zay)
                    existing_l1[rzk.upper()] = (rzk, cur_disp, 1 if is_non_zero_flag(row_st1) else 0)

                upd_batch = []
                ins_batch = []
                for zk_key, (acc_zk, db_v, disp_s) in zayavka_map.items():
                    new_st1 = 1 if (isinstance(db_v, int) and db_v not in (0, 999)) else 0
                    if zk_key in existing_l1:
                        orig_zk, cur_disp, cur_st1 = existing_l1[zk_key]
                        if cur_disp != disp_s or (has_stage1 and cur_st1 != new_st1):
                            if has_stage1:
                                upd_batch.append((db_v, new_st1, orig_zk))
                            else:
                                upd_batch.append((db_v, orig_zk))
                            updated_cnt += 1
                        else:
                            unchanged_cnt += 1
                    elif disp_s:
                        if has_stage1:
                            ins_batch.append((acc_zk, db_v, new_st1))
                        else:
                            ins_batch.append((acc_zk, db_v))
                        inserted_cnt += 1

                if upd_batch:
                    if has_stage1:
                        sql_u = f"UPDATE `{SRC_DB}`.`LIST1` SET `{z_col}` = %s, `stage_1` = %s WHERE TRIM(`{k_col}`) = %s"
                    else:
                        sql_u = f"UPDATE `{SRC_DB}`.`LIST1` SET `{z_col}` = %s WHERE TRIM(`{k_col}`) = %s"
                    for i in range(0, len(upd_batch), 300):
                        cur.executemany(sql_u, upd_batch[i:i + 300])

                if ins_batch:
                    if has_stage1:
                        sql_i = f"INSERT INTO `{SRC_DB}`.`LIST1` (`{k_col}`, `{z_col}`, `stage_1`) VALUES (%s, %s, %s)"
                    else:
                        sql_i = f"INSERT INTO `{SRC_DB}`.`LIST1` (`{k_col}`, `{z_col}`) VALUES (%s, %s)"
                    for i in range(0, len(ins_batch), 300):
                        cur.executemany(sql_i, ins_batch[i:i + 300])

            if updated_cnt > 0 or inserted_cnt > 0:
                bump_sync_state(
                    ["ORDERS", "SVOD"],
                    note=f"Миграц. СВОДНЫХ из СПИСАНИЕ 2007.mdb (обн: {updated_cnt}, доб: {inserted_cnt})",
                    conn=conn,
                )
            conn.commit()
            return {
                "total_access": len(zayavka_map),
                "updated": updated_cnt,
                "inserted": inserted_cnt,
                "unchanged": unchanged_cnt,
            }
        except Exception:
            try:
                conn.rollback()
            except Exception:
                pass
            raise
        finally:
            if got_lock:
                release_named_lock(conn, lock_name)
            try:
                conn.close()
            except Exception:
                pass

    def _on_migrate_svods_from_access(self):
        if self._is_read_only():
            return
        if not messagebox.askyesno(
            "Миграция сводных из ACCESS",
            "Переписать номера заявок (`заявка`) в CCALC.LIST1 из базы Access\n"
            "«СПИСАНИЕ 2007.mdb» [Лист1]?\n\n"
            "• Обновятся номера заявок (сводных) и этап [2] Сводная.\n"
            "• Остальные статусы, номера раскроев и даты отгрузки (LIST11) не затрагиваются.",
            parent=self,
        ):
            return

        self.btn_migrate_svods.configure(state=tk.DISABLED, text="⏳ Миграц. СВОДНЫХ...")
        self.lbl_vybor_status.configure(text="Чтение СПИСАНИЕ 2007.mdb [Лист1] → CCALC.LIST1.заявка...")

        def _worker():
            try:
                stats = self._sync_zayavka_from_access_2007()
                self.after(0, lambda s=stats: self._on_migrate_svods_done(s, None))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_migrate_svods_done(None, e))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_migrate_svods_done(self, stats, error):
        if not self.winfo_exists():
            return
        if hasattr(self, "btn_migrate_svods"):
            self.btn_migrate_svods.configure(
                state=tk.DISABLED if self._is_read_only() else tk.NORMAL,
                text="📥 Миграц. СВОДНЫХ",
            )
        if error:
            self.lbl_vybor_status.configure(text="Ошибка миграции сводных из СПИСАНИЕ 2007.mdb")
            messagebox.showerror("Ошибка миграции сводных", str(error), parent=self)
            return

        self.load_orders_data(preserve_view=True)
        if self._active_section == "Сводная":
            try:
                self.svodnaya_screen.refresh_all()
            except Exception:
                pass
        messagebox.showinfo(
            "Миграция сводных завершена",
            f"Номера заявок переписаны из СПИСАНИЕ 2007.mdb [Лист1] → CCALC.LIST1:\n"
            f"• Прочитано заказов в Access: {stats['total_access']:,}\n"
            f"• Обновлено заявок в LIST1: {stats['updated']:,}\n"
            f"• Добавлено новых строк в LIST1: {stats['inserted']:,}\n"
            f"• Без изменений: {stats['unchanged']:,}",
            parent=self,
        )

    # ================== ПОИСК, ФИЛЬТР «ТОЛЬКО НЕРАСКРОЕННЫЕ» И СОРТИРОВКА ==================
    def sort_by_column(self, col_id):
        if self.sort_col == col_id:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col_id
            self.sort_desc = False
        self.refresh_orders_tree()

    def sort_by_column_dir(self, col_id, descending=False):
        self.sort_col = col_id
        self.sort_desc = bool(descending)
        self.refresh_orders_tree()

    def _apply_access_filter(self, col_id, flt_dict):
        self.column_filters[col_id] = merge_column_filter(self.column_filters.get(col_id), flt_dict)
        self.refresh_orders_tree()

    @staticmethod
    def _natural_key(text):
        return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r'(\d+)', str(text or ''))]

    def refresh_orders_tree(self):
        if self._inline_entry:
            try:
                self._inline_entry.destroy()
            except tk.TclError:
                pass
            self._inline_entry = None

        status_mark = " ⧩" if "status" in self.column_filters else ""
        status_arrow = (" ▼" if self.sort_desc else " ▲") if self.sort_col == "status" else ""
        self.tree_orders.heading("#0", text="Статус" + status_mark + status_arrow)

        for c_id, base_title, _, _, _ in self.ORDER_COLUMNS:
            mark = " ⧩" if c_id in self.column_filters else ""
            arrow = (" ▼" if self.sort_desc else " ▲") if c_id == self.sort_col else ""
            self.tree_orders.heading(c_id, text=base_title + mark + arrow)

        query = self.var_search.get().strip().lower()
        filter_col_title = self.var_filter_col.get()
        title_to_cid = {c[1]: c[0] for c in self.ORDER_COLUMNS}
        target_cid = title_to_cid.get(filter_col_title)

        filtered = []
        for item in self.all_orders:
            if self.column_filters and not self._matches_column_filters(item):
                continue

            if not query:
                filtered.append(item)
                continue
            if filter_col_title == "Статус (1..6)":
                stage_str = "".join("1" if s else "0" for s in item['stages'])
                if query in stage_str or query in str(item['status_score']):
                    filtered.append(item)
            elif target_cid:
                val_str = str(item.get(target_cid) or '').lower()
                if target_cid in ("shpros", "arka", "nepryamoe", "dver", "plenka", "shtulp") and query in ("1", "да", "+"):
                    if item.get(target_cid):
                        filtered.append(item)
                elif query in val_str:
                    filtered.append(item)
            else:
                if any(query in str(item.get(c[0]) or '').lower() for c in self.ORDER_COLUMNS):
                    filtered.append(item)

        if self.sort_col == "status":
            filtered.sort(key=lambda x: (x['status_score'], x['stages'], x['zaknum']), reverse=self.sort_desc)
        elif self.sort_col == "date_zay":
            filtered.sort(key=lambda x: (x['date_zay_obj'] or date.min, x['zaknum']), reverse=self.sort_desc)
        elif self.sort_col == "date_ship":
            filtered.sort(key=lambda x: (x['date_ship_obj'] or date.min, x['zaknum']), reverse=self.sort_desc)
        elif self.sort_col in ("konstr", "izdel", "plosh", "ves", "sp_1k", "sp_2k", "plosh_sp"):
            def _num_key(x):
                try:
                    return float(str(x.get(self.sort_col) or '0').replace(',', '.'))
                except ValueError:
                    return 0.0
            filtered.sort(key=_num_key, reverse=self.sort_desc)
        else:
            filtered.sort(key=lambda x: self._natural_key(x.get(self.sort_col)), reverse=self.sort_desc)

        prev_selected_zaks = set(self.selected_zaknums_for_cut)
        restored_iids = []

        self._updating_selection = True
        try:
            self.tree_orders.delete(*self.tree_orders.get_children())
            for item in filtered:
                iid = f"zak_{item['zaknum']}"
                icon = self.status_icons.get_icon(item['stages'])
                row_vals = tuple(item.get(c[0], '') for c in self.ORDER_COLUMNS)
                self.tree_orders.insert("", tk.END, iid=iid, text="", image=icon, values=row_vals)
                if item['zaknum'] in prev_selected_zaks:
                    restored_iids.append(iid)

            def _to_float(v):
                try:
                    return float(str(v or '0').replace(',', '.'))
                except ValueError:
                    return 0.0

            sum_konstr   = sum(int(round(_to_float(x.get('konstr')))) for x in filtered)
            sum_izdel    = sum(int(round(_to_float(x.get('izdel')))) for x in filtered)
            sum_plosh    = sum(float(x.get('plosh_val') or 0.0) for x in filtered)
            sum_ves      = sum(float(x.get('ves_val') or 0.0) for x in filtered)
            sum_sp1      = sum(int(round(_to_float(x.get('sp_1k')))) for x in filtered)
            sum_sp2      = sum(int(round(_to_float(x.get('sp_2k')))) for x in filtered)
            sum_shpros   = sum(1 for x in filtered if x.get('shpros'))
            sum_plosh_sp = sum(float(x.get('plosh_sp_val') or 0.0) for x in filtered)

            sum_arka   = sum(1 for x in filtered if x.get('arka'))
            sum_nepr   = sum(1 for x in filtered if x.get('nepryamoe'))
            sum_dver   = sum(1 for x in filtered if x.get('dver'))
            sum_plenka = sum(1 for x in filtered if x.get('plenka'))
            sum_shtulp = sum(1 for x in filtered if x.get('shtulp'))

            summary_map = {
                'konstr':    str(sum_konstr) if sum_konstr else "",
                'izdel':     str(sum_izdel) if sum_izdel else "",
                'plosh':     self._fmt_num_setting(sum_plosh, "precision_plosh", 2),
                'ves':       self._fmt_num_setting(sum_ves, "precision_ves", 1),
                'sp_1k':     str(sum_sp1) if sum_sp1 else "",
                'sp_2k':     str(sum_sp2) if sum_sp2 else "",
                'shpros':    str(sum_shpros) if sum_shpros else "",
                'plosh_sp':  self._fmt_num_setting(sum_plosh_sp, "precision_plosh_sp", 2),
                'arka':      str(sum_arka) if sum_arka else "",
                'nepryamoe': str(sum_nepr) if sum_nepr else "",
                'dver':      str(sum_dver) if sum_dver else "",
                'plenka':    str(sum_plenka) if sum_plenka else "",
                'shtulp':    str(sum_shtulp) if sum_shtulp else "",
            }
            summary_vals = tuple(summary_map.get(c[0], "") for c in self.ORDER_COLUMNS)
            self.tree_summary.delete(*self.tree_summary.get_children())
            self.tree_summary.insert(
                "", tk.END, iid=self.SUMMARY_IID, text="", values=summary_vals, tags=("summary",)
            )
            self._schedule_sync_summary_widths()
            self.after(35, self._sync_summary_column_widths)

            if restored_iids:
                self.tree_orders.selection_set(restored_iids)
        finally:
            self._updating_selection = False

        self.selected_zaknums_for_cut = [
            str(self.tree_orders.item(iid, "values")[0]).strip()
            for iid in restored_iids
            if self.tree_orders.item(iid, "values")
        ]

        if self.column_filters:
            active_txt = ", ".join(
                f"{self.col_titles.get(c, c)} ({format_filter_short(f)})"
                for c, f in self.column_filters.items()
            )
            self.lbl_vybor_status.configure(
                text=f"Фильтры ({len(filtered)} из {len(self.all_orders)}): {active_txt}"
            )
        else:
            self.lbl_vybor_status.configure(
                text=f"Показано заказов: {len(filtered)} из {len(self.all_orders)} шт."
            )

    # ================== КЛИК ПО 1-МУ КВАДРАТУ СТАТУСА, ПКМ-ЭСКИЗЫ И ТОЧЕЧНАЯ КОРРЕКЦИЯ ==================
    def _is_click_on_first_status_square(self, event, iid) -> bool:
        """Точно определяет клик по 1-му квадрату иконки статуса с учётом реального отступа дерева/DPI."""
        bbox = self.tree_orders.bbox(iid, "#0")
        if not bbox:
            return False
        x0, y0, col_w, row_h = bbox
        ymid = y0 + row_h // 2

        img_left = None
        max_scan = min(x0 + col_w, x0 + 60)
        for px in range(x0, max_scan):
            elem = str(self.tree_orders.identify_element(px, ymid) or "").lower()
            if "image" in elem:
                img_left = px
                break

        if img_left is None:
            # Резерв: если тема не возвращает элемент image, используем стандартный отступ 20px
            img_left = x0 + 20

        # В StatusIconsGenerator: pad_x=4, sq_size=11, gap=3 -> квадрат 1: +4..+15, квадрат 2 с +18
        return (img_left + 2) <= event.x <= (img_left + 17)

    def on_order_tree_click(self, event):
        region = self.tree_orders.identify("region", event.x, event.y)
        if region == "tree":
            iid = self.tree_orders.identify_row(event.y)
            if not iid or iid == self.SUMMARY_IID:
                return
            if self._is_click_on_first_status_square(event, iid):
                if self._is_read_only():
                    return "break"
                self.toggle_checked_status(iid)
                return "break"

    def on_order_tree_right_click(self, event):
        region = self.tree_orders.identify("region", event.x, event.y)
        if region == "heading":
            return "break"
        if region not in ("cell", "tree"):
            return
        iid = self.tree_orders.identify_row(event.y)
        if not iid or iid == self.SUMMARY_IID:
            return
        vals = self.tree_orders.item(iid, "values")
        if not vals:
            return
        zaknum = str(vals[0]).strip()
        if not zaknum:
            return

        # Выделяем строку под курсором, если она ещё не входит в текущее выделение
        if iid not in self.tree_orders.selection():
            self.tree_orders.selection_set(iid)
            self.tree_orders.focus(iid)

        order = self.order_by_zaknum.get(zaknum, {})
        col_ident = self.tree_orders.identify_column(event.x)

        if col_ident == "#0":
            col_id = "status"
            col_title = "Статус"
            col_type = "text"
            cell_disp = ""
            cell_d = None
            cell_n = None
        else:
            try:
                c_idx = int(col_ident.lstrip("#")) - 1
            except ValueError:
                c_idx = 0
            if not (0 <= c_idx < len(self.ORDER_COLUMNS)):
                c_idx = 0
            col_id, col_title = self.ORDER_COLUMNS[c_idx][0], self.ORDER_COLUMNS[c_idx][1]
            cell_disp = str(vals[c_idx] if c_idx < len(vals) else "").strip()
            if col_id in self.DATE_FILTER_COLS:
                col_type = "date"
                cell_d = order.get(f"{col_id}_obj")
                cell_n = None
            elif col_id in self.NUM_FILTER_COLS:
                col_type = "number"
                cell_d = None
                cell_n = None
            elif col_id in self.FLAG_FILTER_COLS:
                col_type = "flag"
                cell_d = None
                cell_n = None
            else:
                col_type = "text"
                cell_d = None
                cell_n = None

        show_access_cell_menu(
            self,
            event.x_root,
            event.y_root,
            col_id=col_id,
            col_title=col_title,
            col_type=col_type,
            cell_display=cell_disp,
            cell_date_obj=cell_d,
            cell_num_val=cell_n,
            has_col_filter=(col_id in self.column_filters),
            has_any_filter=bool(self.column_filters),
            on_sort=self.sort_by_column_dir,
            on_apply_filter=(None if col_id == "status" else self._apply_access_filter),
            on_clear_col_filter=self._clear_column_filter,
            on_clear_all_filters=self.reset_all_filters,
            on_open_list_filter=self._open_column_filter_popup,
            list_filter_label=("📋 Фильтр по статусам (6 квадратов)..." if col_id == "status" else None),
            preview_label=f"🖼 Показать эскизы заказа ({zaknum})",
            on_preview=lambda zk=zaknum: self.open_order_constructions_preview(zk),
            materials_label=f"🧾 Показать материал заказа ({zaknum})",
            on_show_materials=lambda zk=zaknum: show_base3_materials_dialog(self, zk),
            copy_order_value=zaknum,
        )
        return "break"

    def open_order_constructions_preview(self, zaknum):
        if self._order_preview_popup is not None:
            try:
                if self._order_preview_popup.winfo_exists():
                    self._order_preview_popup.destroy()
            except tk.TclError:
                pass
            self._order_preview_popup = None

        order_info = self.order_by_zaknum.get(zaknum, {})
        self._order_preview_popup = OrderConstructionsPopup(self, zaknum, order_info=order_info)

    def toggle_checked_status(self, iid):
        if self._is_read_only() or iid == self.SUMMARY_IID:
            return
        vals = self.tree_orders.item(iid, "values")
        if not vals:
            return

        zaknum = str(vals[0]).strip()
        order = self.order_by_zaknum.get(zaknum)
        if not order:
            return

        stages = list(order['stages'])
        old_status = bool(stages[0])
        new_status = not old_status
        conflict_notice = None

        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor(buffered=True) as cur:
                self._ensure_list1_rows(cur, [zaknum])
                cur.execute(
                    f"UPDATE `{SRC_DB}`.`LIST1` SET `списан` = %s "
                    f"WHERE `{self.list1_zak_col}` = %s AND COALESCE(`списан`, 0) = %s",
                    (int(new_status), zaknum, int(old_status))
                )
                if cur.rowcount == 0:
                    # Запись была изменена с другого компьютера — считываем фактический статус
                    cur.execute(
                        f"SELECT COALESCE(`списан`, 0) FROM `{SRC_DB}`.`LIST1` WHERE `{self.list1_zak_col}` = %s",
                        (zaknum,)
                    )
                    row = cur.fetchone()
                    actual_status = bool(row and is_non_zero_flag(row[0]))
                    new_status = actual_status
                    conflict_notice = (
                        f"⚠ Заказ {zaknum}: статус «Проверен» уже изменён другим пользователем "
                        f"→ синхронизировано ({'✓ Проверен' if actual_status else 'Не проверен'})"
                    )
                else:
                    bump_sync_state(
                        ["ORDERS", "SVOD"],
                        note=f"Статус «Проверен» {zaknum} -> {'Да' if new_status else 'Нет'}",
                        conn=conn,
                    )
                conn.commit()
        except Exception as e:
            if conn:
                try:
                    conn.rollback()
                except Exception:
                    pass
            messagebox.showerror("Ошибка БД", f"Не удалось обновить статус 'Проверен':\n{e}")
            return
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

        stages[0] = new_status
        order['stages'] = tuple(stages)
        order['status_score'] = sum(1 for s in stages if s)
        icon = self.status_icons.get_icon(order['stages'])
        self.tree_orders.item(iid, image=icon)
        if conflict_notice:
            self.lbl_vybor_status.configure(text=conflict_notice)

    def on_order_tree_select(self, event=None):
        if self._updating_selection:
            return
        selected = [iid for iid in self.tree_orders.selection() if iid != self.SUMMARY_IID]
        self.selected_zaknums_for_cut = [
            str(self.tree_orders.item(iid, "values")[0]).strip()
            for iid in selected
            if self.tree_orders.item(iid, "values")
        ]

    def on_order_tree_double_click(self, event):
        region = self.tree_orders.identify("region", event.x, event.y)
        if region != "cell":
            return
        col = self.tree_orders.identify_column(event.x)
        iid = self.tree_orders.identify_row(event.y)
        if not iid or iid == self.SUMMARY_IID:
            return

        if col == "#4":
            if self._is_read_only():
                return
            self._open_inline_zayavka_editor(iid, col)

    def _open_inline_zayavka_editor(self, iid, col):
        if self._is_read_only() or iid == self.SUMMARY_IID:
            return
        if self._inline_entry:
            self._inline_entry.destroy()
            self._inline_entry = None

        bbox = self.tree_orders.bbox(iid, col)
        if not bbox:
            return
        x, y, width, height = bbox
        vals = list(self.tree_orders.item(iid, "values"))
        zaknum = str(vals[0]).strip()
        cur_zay = str(vals[3]).strip()

        entry = ttk.Entry(self.tree_orders, font=("Segoe UI", 9, "bold"))
        entry.place(x=x, y=y, width=max(width, 80), height=height)
        entry.insert(0, cur_zay)
        entry.select_range(0, tk.END)
        entry.focus_set()
        self._inline_entry = entry

        def _flush_deferred():
            if self._deferred_remote_notice:
                notice = self._deferred_remote_notice
                self._apply_remote_refresh({"ORDERS", "SVOD"}, notice)

        def _commit(event=None):
            if not self._inline_entry:
                return
            new_val = self._inline_entry.get().strip()
            self._inline_entry.destroy()
            self._inline_entry = None
            if new_val != cur_zay:
                self._save_zayavka_for_orders([zaknum], new_val, expected_old_map={zaknum: cur_zay})
            _flush_deferred()

        def _cancel(event=None):
            if self._inline_entry:
                self._inline_entry.destroy()
                self._inline_entry = None
            _flush_deferred()

        entry.bind("<Return>", _commit)
        entry.bind("<FocusOut>", _commit)
        entry.bind("<Escape>", _cancel)

    def _save_zayavka_for_orders(self, zaknums, new_zayavka, expected_old_map=None):
        if self._is_read_only():
            return
        clean_zaks = [str(z).strip() for z in zaknums if str(z).strip()]
        if not clean_zaks:
            return

        raw_str = str(new_zayavka or "").strip()
        if raw_str == "":
            db_val = None
            disp_val = ""
            reset_stage1 = True
        elif raw_str.isdigit():
            db_val = int(raw_str)
            disp_val = str(db_val)
            reset_stage1 = db_val in (0, 999)
        else:
            messagebox.showwarning(
                "Некорректный номер заявки",
                f"Поле «Заявка» должно быть целым числом (0 — просчёт/снят, 999 — не распределён, либо номер сводной).\nПолучено: «{raw_str}»"
            )
            return

        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor(buffered=True) as cur:
                self._ensure_list1_rows(cur, clean_zaks)
                ph = ", ".join(["%s"] * len(clean_zaks))

                # Оптимистичная проверка конфликта (аналог MS Access)
                if expected_old_map:
                    cur.execute(
                        f"SELECT `{self.list1_zak_col}`, `{self.list1_zay_col}` "
                        f"FROM `{SRC_DB}`.`LIST1` WHERE `{self.list1_zak_col}` IN ({ph})",
                        tuple(clean_zaks),
                    )
                    conflicts = []
                    for row_zk, row_zay in cur.fetchall():
                        rzk = clean_str(row_zk)
                        cur_db_s = clean_str(row_zay)
                        if cur_db_s.endswith(".0"):
                            cur_db_s = cur_db_s[:-2]
                        exp_s = clean_str(expected_old_map.get(rzk))
                        if cur_db_s != exp_s and cur_db_s != disp_val:
                            conflicts.append((rzk, exp_s or "(пусто)", cur_db_s or "(пусто)"))

                    if conflicts:
                        c_lines = "\n".join(
                            f"• {rzk}: на экране было «{exp_s}», в БД уже «{cur_s}»"
                            for rzk, exp_s, cur_s in conflicts[:6]
                        )
                        overwrite = messagebox.askyesno(
                            "Конфликт редактирования (изменено другим пользователем)",
                            f"Запись была изменена с другого компьютера до вашего сохранения:\n\n"
                            f"{c_lines}\n\n"
                            f"Вы пытаетесь записать: «{disp_val or '(пусто)'}».\n\n"
                            f"• Да — перезаписать вашим значением («{disp_val or '(пусто)'}»)\n"
                            f"• Нет — оставить актуальное значение из БД и обновить экран",
                            parent=self,
                        )
                        if not overwrite:
                            conn.rollback()
                            self.load_orders_data(preserve_view=True)
                            return

                if reset_stage1:
                    cur.execute(
                        f"UPDATE `{SRC_DB}`.`LIST1` SET `{self.list1_zay_col}` = %s, `stage_1` = 0 "
                        f"WHERE `{self.list1_zak_col}` IN ({ph})",
                        tuple([db_val] + clean_zaks)
                    )
                else:
                    cur.execute(
                        f"UPDATE `{SRC_DB}`.`LIST1` SET `{self.list1_zay_col}` = %s "
                        f"WHERE `{self.list1_zak_col}` IN ({ph})",
                        tuple([db_val] + clean_zaks)
                    )

                bump_sync_state(
                    ["ORDERS", "SVOD"],
                    note=f"Заявка {', '.join(clean_zaks[:3])} -> {disp_val or 'пусто'}",
                    conn=conn,
                )
                conn.commit()
        except Exception as e:
            if conn:
                try:
                    conn.rollback()
                except Exception:
                    pass
            messagebox.showerror("Ошибка записи в LIST1", f"Не удалось сохранить заявку «{disp_val}» в БД:\n{e}")
            return
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

        for zk in clean_zaks:
            order = self.order_by_zaknum.get(zk)
            if order:
                order['zayavka'] = disp_val
                if reset_stage1:
                    stages = list(order['stages'])
                    stages[1] = False
                    order['stages'] = tuple(stages)
                    order['status_score'] = sum(1 for x in stages if x)
            iid = f"zak_{zk}"
            if self.tree_orders.exists(iid):
                vals = list(self.tree_orders.item(iid, "values"))
                vals[3] = disp_val
                if order and reset_stage1:
                    self.tree_orders.item(iid, image=self.status_icons.get_icon(order['stages']), values=vals)
                else:
                    self.tree_orders.item(iid, values=vals)

        self.lbl_vybor_status.configure(
            text=f"✅ Заявка «{disp_val}» сохранена в LIST1 для заказов: {', '.join(clean_zaks[:5])}"
        )


if __name__ == "__main__":
    try:
        step("00. __main__: creating WindowProductionERP()")
        app = WindowProductionERP()
        if getattr(app, "_startup_ok", False):
            step("27. Entering app.mainloop()")
            app.mainloop()
            step("28. Exited app.mainloop() normally")
        else:
            step("27-ABORT. _startup_ok is False, skipping mainloop()")
    except BaseException as exc:
        log_exception("__main__", type(exc), exc, exc.__traceback__)
        raise