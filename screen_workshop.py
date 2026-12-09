# -*- coding: utf-8 -*-
"""
Модуль: screen_workshop.py
Экран «ЦЕХ» — анализ таблиц WORKER_TIME и DETAL_TIME в БД `workshop`.
Во вкладке «Заказы» отображаются все заказы из `CCALC`.`LIST1`, имеющие изделия
в `workshop`.`CCALC` (включая те, по которым ещё не было фиксаций на рабочих местах),
а после рабочих мест добавлены столбцы из `CCALC`.`LIST11`:
  - «Дата отгрузки» <- `CCALC`.`LIST11`.`Дата отгрузки` (двойной клик — фильтр)
  - «МАШИНА»        <- `CCALC`.`LIST11`.`Отливы` (двойной клик — фильтр)
  - ПКМ по строке заказа — просмотр плитки квадратных эскизов конструкций заказа
    (OrderConstructionsPopup, аналогично окну «Выбор»).
"""

import re
import csv
import logging
import threading
from pathlib import Path
from datetime import datetime, date, timedelta

import pymysql
from pymysql.err import MySQLError
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from config_db import (
    DB_HOST,
    DB_USER,
    DB_PASSWORD,
    DB_CHARSET,
    SRC_DB,
    DST_DB,
    parse_db_date,
    format_date_obj,
    clean_str,
)
from migration_engine import force_update_ship_date_and_zayavka
from construction_preview import OrderConstructionsPopup

DB_NAME = DST_DB

# Временная кнопка «Обновить из ACCESS» (поставьте False для отключения)
ENABLE_TEMP_ACCESS_BTN = True

ALLOWED_WORKPLACE_IPS = (201, 202, 203, 204, 205, 206)
EXCLUDED_WORKPLACES = ('ТЕСТ0',)
EXCLUDED_WORKPLACE_IPS = (250,)
ORDERS_DAYS_BACK = 90
TAXEL_DAYS_DEFAULT = 30
AUTO_REFRESH_MS = 30000

LOG_DIR = Path('./logs')
LOG_DIR.mkdir(parents=True, exist_ok=True)
workshop_logger = logging.getLogger('workshop_screen')
if not any(
    isinstance(h, logging.FileHandler)
    and Path(h.baseFilename) == (LOG_DIR / 'workshop_analyzer.log').resolve()
    for h in workshop_logger.handlers
):
    fh = logging.FileHandler(str(LOG_DIR / 'workshop_analyzer.log'), encoding='utf-8')
    fh.setFormatter(logging.Formatter('%(asctime)s [%(levelname)s] %(message)s'))
    workshop_logger.addHandler(fh)
    workshop_logger.setLevel(logging.INFO)


def connect_workshop_db():
    return pymysql.connect(
        host=DB_HOST,
        user=DB_USER,
        password=DB_PASSWORD,
        database=DB_NAME,
        charset=DB_CHARSET,
        autocommit=False,
        connect_timeout=5,
        read_timeout=15,
        write_timeout=15,
    )


def day_bounds(target_date: date):
    start_dt = datetime.combine(target_date, datetime.min.time())
    end_dt = start_dt + timedelta(days=1)
    return start_dt, end_dt


def period_bounds(date_from: date, date_to: date):
    start_dt = datetime.combine(date_from, datetime.min.time())
    end_dt = datetime.combine(date_to + timedelta(days=1), datetime.min.time())
    return start_dt, end_dt


def _resolve_exact_column(cols, candidates):
    col_map = {c.strip().lower(): c for c in cols}
    for cand in candidates:
        key = cand.strip().lower()
        if key in col_map:
            return col_map[key]
    return None


def _format_machine_value(raw_val):
    s = clean_str(raw_val)
    if not s:
        return ""
    if s.endswith(".0"):
        try:
            f = float(s)
            if f.is_integer():
                return str(int(f))
        except ValueError:
            pass
    return s


def get_list11_order_meta(cursor, zaknums):
    """
    Возвращает кортеж (meta_dict, warning_text).
    meta_dict: {ZAKNUM_UPPER: (ship_date_obj, ship_date_str, machine_str)}
    Источник данных — исключительно `CCALC`.`LIST11`:
      - «Дата отгрузки» <- `LIST11`.`Дата отгрузки`
      - «МАШИНА»        <- `LIST11`.`Отливы`
    """
    clean_zaks = sorted({str(z).strip() for z in zaknums if str(z).strip()})
    if not clean_zaks:
        return {}, ""

    result = {}
    try:
        cursor.execute(
            "SELECT COLUMN_NAME FROM information_schema.COLUMNS "
            "WHERE TABLE_SCHEMA = %s AND TABLE_NAME = 'LIST11'",
            (SRC_DB,),
        )
        cols = [r[0] for r in cursor.fetchall()]
        if not cols:
            msg = f"Таблица {SRC_DB}.LIST11 не найдена или нет прав чтения"
            workshop_logger.warning(msg)
            return {}, msg

        zak_col = _resolve_exact_column(cols, ("Заказчи", "Заказчик"))
        ship_col = _resolve_exact_column(cols, ("Дата отгрузки",))
        machine_col = _resolve_exact_column(cols, ("Отливы",))

        missing = []
        if not zak_col:
            missing.append("Заказчи")
        if not ship_col:
            missing.append("Дата отгрузки")
        if not machine_col:
            missing.append("Отливы")

        warn_msg = ""
        if missing:
            warn_msg = f"В {SRC_DB}.LIST11 не найдены столбцы: {', '.join(missing)}"
            workshop_logger.warning("%s | Доступные столбцы: %s", warn_msg, cols)
            if not zak_col:
                return {}, warn_msg

        sel_zak = f"`{zak_col}`"
        sel_ship = f"`{ship_col}`" if ship_col else "NULL"
        sel_mach = f"`{machine_col}`" if machine_col else "NULL"

        chunk_size = 500
        for i in range(0, len(clean_zaks), chunk_size):
            chunk = clean_zaks[i:i + chunk_size]
            placeholders = ",".join(["%s"] * len(chunk))
            cursor.execute(
                f"SELECT {sel_zak}, {sel_ship}, {sel_mach} "
                f"FROM `{SRC_DB}`.`LIST11` "
                f"WHERE TRIM({sel_zak}) IN ({placeholders})",
                tuple(chunk),
            )
            for raw_zak, raw_ship, raw_mach in cursor.fetchall():
                zk = clean_str(raw_zak).strip()
                if not zk:
                    continue
                zk_key = zk.upper()
                d_ship = parse_db_date(raw_ship)
                ship_str = format_date_obj(d_ship) if d_ship else clean_str(raw_ship)
                mach_str = _format_machine_value(raw_mach)

                if zk_key not in result:
                    result[zk_key] = (d_ship or date.min, ship_str, mach_str)
                else:
                    cur_d, cur_s, cur_m = result[zk_key]
                    new_d, new_s = cur_d, cur_s
                    if d_ship and d_ship > cur_d:
                        new_d, new_s = d_ship, ship_str
                    elif not cur_s and ship_str:
                        new_s = ship_str

                    new_m = cur_m
                    if mach_str and (not cur_m or cur_m == "0"):
                        new_m = mach_str

                    result[zk_key] = (new_d, new_s, new_m)

        return result, warn_msg
    except Exception as e:
        err_msg = f"Ошибка чтения {SRC_DB}.LIST11: {e}"
        workshop_logger.warning(err_msg)
        return {}, err_msg


def get_workplaces(cursor):
    effective_ips = tuple(
        ip for ip in ALLOWED_WORKPLACE_IPS if ip not in EXCLUDED_WORKPLACE_IPS
    )
    if not effective_ips:
        return []

    placeholders = ','.join(['%s'] * len(effective_ips))
    cursor.execute(
        f"SELECT IP, NAME FROM WORKPLACE WHERE IP IN ({placeholders}) ORDER BY IP",
        effective_ips,
    )
    excluded_names = {n.strip() for n in EXCLUDED_WORKPLACES if n}
    result = []
    for ip, name in cursor.fetchall():
        clean_name = name.strip() if isinstance(name, str) else name
        if clean_name and clean_name in excluded_names:
            continue
        result.append((ip, clean_name))
    return result


def get_workers_data(cursor, target_date: date, workplaces=None):
    if workplaces is None:
        workplaces = get_workplaces(cursor)
    cursor.execute("SELECT RAB, FIO FROM WORKER ORDER BY FIO")
    workers = cursor.fetchall()

    allowed_ips = tuple(ip for ip, _ in workplaces)
    if not allowed_ips:
        return workplaces, workers, {}

    start_dt, end_dt = day_bounds(target_date)
    placeholders = ','.join(['%s'] * len(allowed_ips))
    cursor.execute(
        f"SELECT wt.RAB, wt.IP, MIN(wt.TIME_START_W) "
        f"FROM WORKER_TIME wt "
        f"WHERE wt.TIME_START_W >= %s AND wt.TIME_START_W < %s "
        f"  AND wt.IP IN ({placeholders}) "
        f"GROUP BY wt.RAB, wt.IP",
        (start_dt, end_dt, *allowed_ips),
    )
    cells = {(rab, ip): start_time for rab, ip, start_time in cursor.fetchall()}
    return workplaces, workers, cells


def get_detals_data(cursor, target_date: date, workplaces=None, zaknum_filter=None):
    if workplaces is None:
        workplaces = get_workplaces(cursor)
    allowed_ips = tuple(ip for ip, _ in workplaces)
    if not allowed_ips:
        return workplaces, [], {}

    start_dt, end_dt = day_bounds(target_date)
    placeholders = ','.join(['%s'] * len(allowed_ips))

    sql = (
        f"SELECT cc.ZAKNUM, cc.KONNAME, cc.NUMIZDELIE, dt.IP, MIN(dt.TIME_START_D) "
        f"FROM DETAL_TIME dt "
        f"JOIN CCALC cc ON dt.DETAL = cc.DETAL "
        f"WHERE dt.TIME_START_D >= %s AND dt.TIME_START_D < %s "
        f"  AND dt.IP IN ({placeholders}) "
    )
    params = [start_dt, end_dt, *allowed_ips]

    if zaknum_filter:
        sql += " AND cc.ZAKNUM = %s "
        params.append(zaknum_filter)

    sql += (
        "GROUP BY cc.ZAKNUM, cc.KONNAME, cc.NUMIZDELIE, dt.IP "
        "ORDER BY cc.ZAKNUM, cc.KONNAME, cc.NUMIZDELIE, dt.IP"
    )
    cursor.execute(sql, tuple(params))

    cells = {}
    detals_set = set()
    for zaknum, konname, numizdelie, ip, start_time in cursor.fetchall():
        detals_set.add((zaknum, konname, numizdelie))
        cells[(zaknum, konname, numizdelie, ip)] = start_time

    return workplaces, sorted(detals_set, key=lambda x: (str(x[0]), str(x[1]), str(x[2]))), cells


def get_orders_data(cursor, zaknum_filter=None, days_back=ORDERS_DAYS_BACK, workplaces=None):
    if workplaces is None:
        workplaces = get_workplaces(cursor)
    allowed_ips = tuple(ip for ip, _ in workplaces)
    if not allowed_ips:
        return workplaces, [], {}

    # 1. Находим столбец номера заказа в CCALC.LIST1
    cursor.execute(
        "SELECT COLUMN_NAME FROM information_schema.COLUMNS "
        "WHERE TABLE_SCHEMA = %s AND TABLE_NAME = 'LIST1'",
        (SRC_DB,),
    )
    l1_cols = [r[0] for r in cursor.fetchall()]
    l1_zak_col = _resolve_exact_column(l1_cols, ("Заказчи", "Заказчик", "ZAKNUM"))

    orders_set = set()

    # 2. Все заказы из LIST1, имеющие изделия в workshop.CCALC
    if l1_zak_col:
        sql_items = (
            f"SELECT DISTINCT cc.ZAKNUM, cc.KONNAME, cc.NUMIZDELIE "
            f"FROM `{SRC_DB}`.`LIST1` l1 "
            f"INNER JOIN CCALC cc ON TRIM(cc.ZAKNUM) = TRIM(l1.`{l1_zak_col}`) "
            f"WHERE l1.`{l1_zak_col}` IS NOT NULL AND TRIM(l1.`{l1_zak_col}`) <> '' "
        )
        params_items = []
        if zaknum_filter:
            sql_items += " AND cc.ZAKNUM LIKE %s "
            params_items.append(f"%{zaknum_filter}%")
        cursor.execute(sql_items, tuple(params_items))
        for zaknum, konname, numizdelie in cursor.fetchall():
            orders_set.add((zaknum, konname, numizdelie))

    # 3. Фиксации на рабочих местах из DETAL_TIME
    placeholders = ','.join(['%s'] * len(allowed_ips))
    sql_dt = (
        f"SELECT cc.ZAKNUM, cc.KONNAME, cc.NUMIZDELIE, dt.IP, MAX(dt.TIME_START_D) "
        f"FROM DETAL_TIME dt "
        f"JOIN CCALC cc ON dt.DETAL = cc.DETAL "
        f"WHERE dt.IP IN ({placeholders}) "
    )
    params_dt = list(allowed_ips)
    if zaknum_filter:
        sql_dt += " AND cc.ZAKNUM LIKE %s "
        params_dt.append(f"%{zaknum_filter}%")
    sql_dt += " GROUP BY cc.ZAKNUM, cc.KONNAME, cc.NUMIZDELIE, dt.IP "

    cursor.execute(sql_dt, tuple(params_dt))
    cells = {}
    for zaknum, konname, numizdelie, ip, start_time in cursor.fetchall():
        key_item = (zaknum, konname, numizdelie)
        if not l1_zak_col:
            orders_set.add(key_item)
        if key_item in orders_set:
            cells[(zaknum, konname, numizdelie, ip)] = start_time

    return workplaces, sorted(orders_set, key=lambda x: (str(x[0]), str(x[1]), str(x[2]))), cells


def get_timesheet_data(cursor, date_from: date, date_to: date):
    days = (date_to - date_from).days + 1
    dates_list = [date_from + timedelta(days=i) for i in range(days)]

    cursor.execute("SELECT RAB, FIO FROM WORKER ORDER BY FIO")
    workers = cursor.fetchall()

    start_dt, end_dt = period_bounds(date_from, date_to)
    cursor.execute(
        "SELECT wt.RAB, DATE(wt.TIME_START_W) AS work_day, "
        "SUM(TIMESTAMPDIFF(SECOND, wt.TIME_START_W, IFNULL(wt.TIME_END_W, NOW()))) "
        "FROM WORKER_TIME wt "
        "WHERE wt.TIME_START_W >= %s AND wt.TIME_START_W < %s "
        "GROUP BY wt.RAB, DATE(wt.TIME_START_W)",
        (start_dt, end_dt),
    )

    cells = {}
    for rab, day, sec in cursor.fetchall():
        if not sec or sec <= 0:
            continue
        hours = round(float(sec) / 3600.0, 1)
        if hours > 0:
            cells[(rab, day)] = hours

    return dates_list, workers, cells


def get_problematic_sessions(cursor):
    cursor.execute(
        "SELECT wt.RAB, w.FIO, wt.IP, wp.NAME, wt.TIME_START_W, wt.TIME_END_W, "
        "       TIMESTAMPDIFF(MINUTE, wt.TIME_START_W, wt.TIME_END_W) AS minutes "
        "FROM WORKER_TIME wt "
        "LEFT JOIN WORKER w ON wt.RAB = w.RAB "
        "LEFT JOIN WORKPLACE wp ON wt.IP = wp.IP "
        "WHERE wt.TIME_END_W IS NOT NULL "
        "  AND wt.TIME_END_W > TIMESTAMP(DATE(wt.TIME_START_W), '18:00:00') "
        "ORDER BY wt.TIME_START_W DESC"
    )
    return cursor.fetchall()


def fix_problematic_sessions(cursor, conn, cutoff_date: date):
    cutoff_dt = datetime.combine(cutoff_date, datetime.min.time())
    cursor.execute(
        "UPDATE WORKER_TIME "
        "SET TIME_END_W = TIMESTAMP(DATE(TIME_START_W), '18:00:00') "
        "WHERE TIME_END_W IS NOT NULL "
        "  AND TIME_END_W > TIMESTAMP(DATE(TIME_START_W), '18:00:00') "
        "  AND TIME_START_W < %s",
        (cutoff_dt,),
    )
    affected = cursor.rowcount
    conn.commit()
    return affected


class GridTable(tk.Frame):
    def __init__(
        self,
        parent,
        row_height=28,
        header_height=48,
        on_header_click=None,
        on_cell_double_click=None,
        on_cell_right_click=None,
    ):
        super().__init__(parent)
        self.row_height = row_height
        self.header_height = header_height
        self.on_header_click = on_header_click
        self.on_cell_double_click = on_cell_double_click
        self.on_cell_right_click = on_cell_right_click

        self.headers = []
        self.widths = []
        self.anchors = []
        self.rows = []
        self._col_bounds = []

        self.canvas = tk.Canvas(self, bg="white", highlightthickness=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.hsb = ttk.Scrollbar(self, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=self.vsb.set, xscrollcommand=self.hsb.set)

        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")
        self.hsb.grid(row=1, column=0, sticky="ew")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self.canvas.bind("<Configure>", lambda e: self.redraw())
        self.canvas.bind("<MouseWheel>", self._on_mousewheel)
        self.canvas.bind("<Button-4>", lambda e: self.canvas.yview_scroll(-1, "units"))
        self.canvas.bind("<Button-5>", lambda e: self.canvas.yview_scroll(1, "units"))
        self.canvas.bind("<Button-1>", self._on_click)
        self.canvas.bind("<Double-Button-1>", self._on_double_click)
        self.canvas.bind("<Button-3>", self._on_right_click)

    def _on_mousewheel(self, event):
        if event.delta:
            steps = int(-1 * (event.delta / 120))
            if steps == 0:
                steps = -1 if event.delta > 0 else 1
            self.canvas.yview_scroll(steps, "units")

    def _hit_test(self, event):
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)

        col_idx = None
        for idx, (x0, x1) in enumerate(self._col_bounds):
            if x0 <= cx < x1:
                col_idx = idx
                break

        if col_idx is None:
            return None, None

        if cy < self.header_height:
            return "header", col_idx

        row_idx = int((cy - self.header_height) // self.row_height)
        if 0 <= row_idx < len(self.rows):
            return row_idx, col_idx

        return None, None

    def _on_click(self, event):
        target, col_idx = self._hit_test(event)
        if target == "header" and col_idx is not None and self.on_header_click:
            self.on_header_click(col_idx)

    def _on_double_click(self, event):
        target, col_idx = self._hit_test(event)
        if isinstance(target, int) and col_idx is not None and self.on_cell_double_click:
            self.on_cell_double_click(target, col_idx, self.rows[target])

    def _on_right_click(self, event):
        target, col_idx = self._hit_test(event)
        if isinstance(target, int) and col_idx is not None and self.on_cell_right_click:
            self.on_cell_right_click(target, col_idx, self.rows[target])
            return "break"

    def set_data(self, headers, widths, anchors, rows):
        self.headers = headers
        self.widths = widths
        self.anchors = anchors
        self.rows = rows
        self.redraw()

    def redraw(self):
        c = self.canvas
        c.delete("all")
        self._col_bounds = []
        if not self.headers:
            return

        total_w = sum(self.widths)
        total_h = self.header_height + len(self.rows) * self.row_height
        c.configure(scrollregion=(0, 0, total_w, max(total_h, 1)))

        grid_color = "#bdbdbd"
        header_bg = "#e6ebf2"
        header_hover_bg = "#dce4ef"
        stripe_bg = "#f8fafc"

        x = 0
        for title, w in zip(self.headers, self.widths):
            self._col_bounds.append((x, x + w))
            bg = header_hover_bg if self.on_header_click else header_bg
            c.create_rectangle(
                x, 0, x + w, self.header_height,
                fill=bg, outline=grid_color, width=1,
            )
            c.create_text(
                x + w / 2, self.header_height / 2,
                text=title, font=("Arial", 11, "bold"),
                justify="center", fill="#111111",
            )
            x += w

        y = self.header_height
        for r_idx, row in enumerate(self.rows):
            bg = stripe_bg if r_idx % 2 == 1 else "#ffffff"
            x = 0
            for val, w, anch in zip(row, self.widths, self.anchors):
                c.create_rectangle(
                    x, y, x + w, y + self.row_height,
                    fill=bg, outline=grid_color, width=1,
                )
                if val is not None and str(val) != "":
                    if anch == "w":
                        tx = x + 8
                        tk_anch = "w"
                    elif anch == "e":
                        tx = x + w - 8
                        tk_anch = "e"
                    else:
                        tx = x + w / 2
                        tk_anch = "center"
                    c.create_text(
                        tx, y + self.row_height / 2,
                        text=str(val), font=("Arial", 12),
                        anchor=tk_anch, fill="#111111",
                    )
                x += w
            y += self.row_height


class WorkshopFrame(ttk.Frame):
    """Встраиваемый экран «ЦЕХ» для главного окна ERP."""

    def __init__(self, parent, on_back_to_vybor=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.root = self.winfo_toplevel()

        self.conn = None
        self.cursor = None
        self._initialized_once = False
        self._last_list11_warn = ""
        self._order_preview_popup = None

        self.taxel_date_to = date.today()
        self.taxel_date_from = self.taxel_date_to - timedelta(days=TAXEL_DAYS_DEFAULT - 1)
        self._orders_search_job = None
        self._auto_refresh_job = None

        self.detals_zaknum_filter = None
        self.orders_ship_date_filter = None
        self.orders_machine_filter = None

        self.orders_rows_cache = []
        self.orders_columns_meta = []
        self.orders_sort_idx = None
        self.orders_sort_reverse = False

        self._configure_styles()
        self._build_ui()
        self.bind("<Destroy>", self._on_destroy)

    def _build_ui(self):
        top = tk.Frame(self)
        top.pack(fill=tk.X, padx=10, pady=5)

        if self.on_back_to_vybor:
            tk.Button(top, text="← К Выбору заказов", font=("Arial", 11),
                      command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(top, text="◀ Назад", font=("Arial", 11),
                  command=self.prev_day).pack(side=tk.LEFT, padx=2)

        tk.Label(top, text="Дата:", font=("Arial", 11)).pack(side=tk.LEFT, padx=(10, 3))
        self.date_var = tk.StringVar(value=date.today().strftime("%Y-%m-%d"))
        self.date_entry = tk.Entry(top, textvariable=self.date_var,
                                   font=("Arial", 11), width=12, justify='center')
        self.date_entry.pack(side=tk.LEFT, padx=3)
        self.date_entry.bind("<Return>", lambda e: self.refresh_all())

        tk.Button(top, text="Сегодня", font=("Arial", 11),
                  command=self.today).pack(side=tk.LEFT, padx=2)
        tk.Button(top, text="Вперёд ▶", font=("Arial", 11),
                  command=self.next_day).pack(side=tk.LEFT, padx=2)

        try:
            from tkcalendar import DateEntry
            self.cal = DateEntry(top, width=12, font=("Arial", 11),
                                 date_pattern='yyyy-mm-dd',
                                 background='darkblue', foreground='white',
                                 borderwidth=2)
            self.cal.pack(side=tk.LEFT, padx=(12, 5))
            self.cal.bind("<<DateEntrySelected>>", self.on_calendar_select)
        except ImportError:
            self.cal = None

        tk.Button(top, text="Обновить", font=("Arial", 11),
                  command=self.refresh_all).pack(side=tk.LEFT, padx=8)

        if ENABLE_TEMP_ACCESS_BTN:
            self.btn_refresh_access = tk.Button(
                top, text="📥 Обновить из ACCESS", font=("Arial", 11),
                command=self._on_refresh_from_access,
            )
            self.btn_refresh_access.pack(side=tk.LEFT, padx=4)

        tk.Button(top, text="Экспорт в CSV", font=("Arial", 11),
                  command=self.export_current_tab).pack(side=tk.LEFT, padx=4)

        self.status = tk.Label(top, text="", font=("Arial", 11), fg="blue")
        self.status.pack(side=tk.RIGHT, padx=10)

        self.notebook = ttk.Notebook(self, style="Workshop.TNotebook")
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        self.notebook.bind("<<NotebookTabChanged>>", self.on_tab_changed)

        # Вкладка 1: Работники
        self.tab_workers = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_workers, text="  Работники  ")
        self.grid_workers = GridTable(self.tab_workers, row_height=28, header_height=48)
        self.grid_workers.pack(fill=tk.BOTH, expand=True)

        # Вкладка 2: Детали
        self.tab_detals = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_detals, text="  Детали  ")
        detals_bar = tk.Frame(self.tab_detals)
        detals_bar.pack(fill=tk.X, padx=5, pady=5)
        self.detals_filter_label = tk.Label(
            detals_bar,
            text="Фильтр по заказу: не задан (двойной клик по заказу — фильтровать)",
            font=("Arial", 11),
            fg="#333333",
        )
        self.detals_filter_label.pack(side=tk.LEFT, padx=5)
        self.btn_reset_detals_filter = tk.Button(
            detals_bar,
            text="Сбросить фильтр",
            font=("Arial", 11),
            command=self.clear_detals_filter,
            state=tk.DISABLED,
        )
        self.btn_reset_detals_filter.pack(side=tk.LEFT, padx=10)
        self.grid_detals = GridTable(
            self.tab_detals,
            row_height=28,
            header_height=48,
            on_cell_double_click=self.on_detals_double_click,
        )
        self.grid_detals.pack(fill=tk.BOTH, expand=True)

        # Вкладка 3: Заказы
        self.tab_orders = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_orders, text="  Заказы  ")
        search_frame = tk.Frame(self.tab_orders)
        search_frame.pack(fill=tk.X, padx=5, pady=5)
        tk.Label(search_frame, text="Поиск по номеру заказа:",
                 font=("Arial", 11)).pack(side=tk.LEFT, padx=(5, 3))
        self.orders_search_var = tk.StringVar()
        self.orders_search_entry = tk.Entry(search_frame,
                                            textvariable=self.orders_search_var,
                                            font=("Arial", 11), width=25)
        self.orders_search_entry.pack(side=tk.LEFT, padx=5)
        self.orders_search_entry.bind("<Return>", lambda e: self.refresh_orders())
        self.orders_search_var.trace_add("write", self.on_orders_search_change)
        self.btn_clear_orders_search = tk.Button(
            search_frame,
            text="Очистить",
            font=("Arial", 11),
            command=self.clear_orders_search,
        )
        self.btn_clear_orders_search.pack(side=tk.LEFT, padx=5)

        self.orders_active_filters_label = tk.Label(
            search_frame,
            text="",
            font=("Arial", 10, "bold"),
            fg="#0b4f9c",
        )
        self.orders_active_filters_label.pack(side=tk.LEFT, padx=10)

        tk.Label(
            search_frame,
            text="Клик по заголовку — сортировка | 2×клик: Заказ / Дата отгрузки / МАШИНА — фильтр | ПКМ — эскизы заказа",
            font=("Arial", 10),
            fg="gray",
        ).pack(side=tk.RIGHT, padx=10)
        self.grid_orders = GridTable(
            self.tab_orders,
            row_height=28,
            header_height=48,
            on_header_click=self.sort_orders_by_idx,
            on_cell_double_click=self.on_orders_double_click,
            on_cell_right_click=self.on_orders_right_click,
        )
        self.grid_orders.pack(fill=tk.BOTH, expand=True)

        # Вкладка 4: Табель
        self.tab_taxel = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_taxel, text="  Табель  ")
        taxel_top = tk.Frame(self.tab_taxel)
        taxel_top.pack(fill=tk.X, padx=5, pady=5)
        tk.Label(taxel_top, text="Период:", font=("Arial", 11)).pack(side=tk.LEFT, padx=(5, 3))
        self.taxel_from_var = tk.StringVar(value=self.taxel_date_from.strftime("%Y-%m-%d"))
        self.taxel_to_var = tk.StringVar(value=self.taxel_date_to.strftime("%Y-%m-%d"))
        tk.Entry(taxel_top, textvariable=self.taxel_from_var,
                 font=("Arial", 11), width=12, justify='center').pack(side=tk.LEFT, padx=3)
        tk.Label(taxel_top, text="—", font=("Arial", 11)).pack(side=tk.LEFT)
        tk.Entry(taxel_top, textvariable=self.taxel_to_var,
                 font=("Arial", 11), width=12, justify='center').pack(side=tk.LEFT, padx=3)
        tk.Button(taxel_top, text="30 дней", font=("Arial", 11),
                  command=lambda: self.set_taxel_period(30)).pack(side=tk.LEFT, padx=5)
        tk.Button(taxel_top, text="Месяц", font=("Arial", 11),
                  command=lambda: self.set_taxel_period(31)).pack(side=tk.LEFT, padx=2)
        tk.Button(taxel_top, text="Квартал", font=("Arial", 11),
                  command=lambda: self.set_taxel_period(92)).pack(side=tk.LEFT, padx=2)
        tk.Button(taxel_top, text="60 дней", font=("Arial", 11),
                  command=lambda: self.set_taxel_period(60)).pack(side=tk.LEFT, padx=5)
        tk.Button(taxel_top, text="Обновить табель", font=("Arial", 11),
                  command=self.refresh_timesheet).pack(side=tk.LEFT, padx=10)
        self.grid_taxel = GridTable(self.tab_taxel, row_height=28, header_height=48)
        self.grid_taxel.pack(fill=tk.BOTH, expand=True)

        # Вкладка 5: Проверка
        self.tab_check = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_check, text="  Проверка  ")

        check_top = tk.Frame(self.tab_check)
        check_top.pack(fill=tk.X, padx=5, pady=5)

        tk.Button(check_top, text="🔍 Найти проблемные сессии", font=("Arial", 11),
                  command=self.check_sessions).pack(side=tk.LEFT, padx=5)
        tk.Button(check_top, text="🛠 Исправить все (18:00 дня открытия)", font=("Arial", 11),
                  bg="#f4c842",
                  command=self.fix_sessions).pack(side=tk.LEFT, padx=15)

        tk.Label(check_top,
                 text="Проблема: TIME_END_W позже 18:00 дня открытия сессии.\n"
                      "Исправление не затрагивает сессии, начатые сегодня.",
                 font=("Arial", 10), fg="gray", justify='left').pack(side=tk.LEFT, padx=20)

        self.check_info = tk.Label(self.tab_check, text="", font=("Arial", 11), fg="blue")
        self.check_info.pack(fill=tk.X, padx=10, pady=(0, 5))

        self.grid_check = GridTable(self.tab_check, row_height=28, header_height=48)
        self.grid_check.pack(fill=tk.BOTH, expand=True)

    def ensure_loaded(self):
        if not self._initialized_once:
            self._initialized_once = True
            self.refresh_all()
        self._schedule_auto_refresh()

    def _configure_styles(self):
        style = ttk.Style(self)
        style.configure(
            "Workshop.TNotebook.Tab",
            font=("Arial", 14, "bold"),
            padding=[18, 9],
        )

    def _on_refresh_from_access(self):
        if not messagebox.askyesno(
            "Обновление из ACCESS",
            "Полностью обновить в БД:\n"
            "• «Дата отгрузки» из 2010.mdb (Лист1)\n"
            "• «Заявка» из СПИСАНИЕ 2007.mdb (Лист1)?",
            parent=self.root,
        ):
            return

        self.btn_refresh_access.configure(state=tk.DISABLED, text="⏳ Обновление...")
        self.status.config(text="Чтение 2010.mdb и СПИСАНИЕ 2007.mdb...", fg="blue")

        def _worker():
            try:
                stats = force_update_ship_date_and_zayavka()
                self.root.after(0, lambda: self._on_refresh_from_access_done(stats, None))
            except Exception as exc:
                self.root.after(0, lambda e=exc: self._on_refresh_from_access_done(None, e))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_refresh_from_access_done(self, stats, error):
        if not self.winfo_exists():
            return
        if hasattr(self, "btn_refresh_access"):
            self.btn_refresh_access.configure(state=tk.NORMAL, text="📥 Обновить из ACCESS")
        if error:
            self.status.config(text="Ошибка обновления из ACCESS", fg="red")
            messagebox.showerror("Ошибка обновления из ACCESS", str(error), parent=self.root)
            return

        self.refresh_all()
        messagebox.showinfo(
            "Обновление из ACCESS завершено",
            f"Обработано записей:\n"
            f"• Дата отгрузки (2010.mdb): {stats['ship_date']}\n"
            f"• Заявка (СПИСАНИЕ 2007.mdb): {stats['zayavka']}",
            parent=self.root,
        )

    def _ensure_connection(self, show_error=False):
        try:
            if self.conn is None or not self.conn.open:
                self.conn = connect_workshop_db()
                self.cursor = self.conn.cursor()
            else:
                self.conn.ping(reconnect=True)
                if self.cursor is None:
                    self.cursor = self.conn.cursor()
            return True
        except Exception as e:
            workshop_logger.error("Ошибка подключения к БД workshop: %s", e)
            if show_error:
                messagebox.showerror("Ошибка БД", f"Не удалось подключиться к БД {DB_NAME}:\n{e}")
            return False

    def _safe_rollback(self):
        if self.conn and self.conn.open:
            try:
                self.conn.rollback()
            except Exception:
                pass

    def _parse_target_date(self, show_alert=True):
        try:
            return datetime.strptime(self.date_var.get().strip(), "%Y-%m-%d").date()
        except ValueError:
            if show_alert:
                messagebox.showerror("Ошибка", "Неверный формат даты. Используйте ГГГГ-ММ-ДД.")
            return None

    def _shift_day(self, delta_days: int):
        d = self._parse_target_date(show_alert=False) or date.today()
        d += timedelta(days=delta_days)
        self.date_var.set(d.strftime("%Y-%m-%d"))
        if self.cal is not None:
            self.cal.set_date(d)
        self.refresh_all()

    def prev_day(self):
        self._shift_day(-1)

    def next_day(self):
        self._shift_day(1)

    def today(self):
        d = date.today()
        self.date_var.set(d.strftime("%Y-%m-%d"))
        if self.cal is not None:
            self.cal.set_date(d)
        self.refresh_all()

    def on_calendar_select(self, event):
        if self.cal is None:
            return
        d = self.cal.get_date()
        self.date_var.set(d.strftime("%Y-%m-%d"))
        self.refresh_all()

    def on_tab_changed(self, event):
        current = self.notebook.index(self.notebook.select())
        if current == 4 and not self.grid_check.rows:
            self.check_sessions()

    def refresh_all(self):
        target_date = self._parse_target_date(show_alert=True)
        if target_date is None:
            return
        if not self._ensure_connection(show_error=False):
            self.status.config(text="Нет связи с БД", fg="red")
            return

        try:
            workplaces = get_workplaces(self.cursor)
            self.refresh_workers(target_date, workplaces=workplaces)
            self.refresh_detals(target_date, workplaces=workplaces)
            self.refresh_orders(workplaces=workplaces)
            self.refresh_timesheet()
            if self._last_list11_warn:
                self.status.config(text=self._last_list11_warn, fg="#b45309")
            else:
                self.status.config(
                    text=f"Обновлено: {datetime.now().strftime('%H:%M:%S')} ({target_date})",
                    fg="blue",
                )
        except MySQLError as e:
            self._safe_rollback()
            workshop_logger.error("Ошибка SQL при обновлении: %s", e)
            self.status.config(text=f"Ошибка БД: {e}", fg="red")
        except Exception as e:
            self._safe_rollback()
            workshop_logger.exception("Неожиданная ошибка при обновлении")
            self.status.config(text=f"Ошибка: {e}", fg="red")

    def refresh_workers(self, target_date: date, workplaces=None):
        workplaces, workers, cells = get_workers_data(
            self.cursor, target_date, workplaces=workplaces
        )
        headers = ["ФИО"] + [f"{name}\n({ip})" for ip, name in workplaces]
        widths = [260] + [165 for _ in workplaces]
        anchors = ["w"] + ["center" for _ in workplaces]

        rows = []
        for rab, fio in workers:
            row = [fio]
            has_any = False
            for ip, _ in workplaces:
                t = cells.get((rab, ip))
                if t:
                    row.append(t.strftime("%H:%M"))
                    has_any = True
                else:
                    row.append("")
            if has_any:
                rows.append(row)

        self.grid_workers.set_data(headers, widths, anchors, rows)

    def refresh_detals(self, target_date: date, workplaces=None):
        workplaces, detals, cells = get_detals_data(
            self.cursor,
            target_date,
            workplaces=workplaces,
            zaknum_filter=self.detals_zaknum_filter,
        )
        headers = ["Заказ", "Конструкция", "Изделие"] + [
            f"{name}\n({ip})" for ip, name in workplaces
        ]
        widths = [140, 160, 85] + [165 for _ in workplaces]
        anchors = ["center", "w", "center"] + ["center" for _ in workplaces]

        rows = []
        for zaknum, konname, numizdelie in detals:
            row = [
                str(zaknum or ""),
                str(konname or ""),
                str(numizdelie or ""),
            ]
            for ip, _ in workplaces:
                t = cells.get((zaknum, konname, numizdelie, ip))
                row.append(t.strftime("%H:%M") if t else "0")
            rows.append(row)

        self.grid_detals.set_data(headers, widths, anchors, rows)
        self._update_detals_filter_ui()

    def on_detals_double_click(self, row_idx: int, col_idx: int, row_values):
        if not row_values:
            return
        zaknum = str(row_values[0] or "").strip()
        if not zaknum:
            return
        if self.detals_zaknum_filter == zaknum:
            self.clear_detals_filter()
        else:
            self.detals_zaknum_filter = zaknum
            self._apply_detals_filter()

    def clear_detals_filter(self):
        self.detals_zaknum_filter = None
        self._apply_detals_filter()

    def _apply_detals_filter(self):
        target_date = self._parse_target_date(show_alert=False) or date.today()
        if not self._ensure_connection(show_error=False):
            return
        try:
            self.refresh_detals(target_date)
        except Exception as e:
            self._safe_rollback()
            workshop_logger.error("Ошибка фильтрации деталей: %s", e)
            self.status.config(text=f"Ошибка фильтрации: {e}", fg="red")

    def _update_detals_filter_ui(self):
        if self.detals_zaknum_filter:
            self.detals_filter_label.config(
                text=f"Фильтр по заказу: {self.detals_zaknum_filter}",
                fg="#0b4f9c",
            )
            self.btn_reset_detals_filter.config(state=tk.NORMAL)
        else:
            self.detals_filter_label.config(
                text="Фильтр по заказу: не задан (двойной клик по заказу — фильтровать)",
                fg="#333333",
            )
            self.btn_reset_detals_filter.config(state=tk.DISABLED)

    def refresh_orders(self, workplaces=None):
        if not self._ensure_connection(show_error=False):
            return
        try:
            zaknum_filter = self.orders_search_var.get().strip() or None
            workplaces, orders, cells = get_orders_data(
                self.cursor,
                zaknum_filter=zaknum_filter,
                days_back=ORDERS_DAYS_BACK,
                workplaces=workplaces,
            )
        except Exception as e:
            self._safe_rollback()
            workshop_logger.error("Ошибка загрузки заказов: %s", e)
            self.status.config(text=f"Ошибка заказов: {e}", fg="red")
            return

        zak_list = [str(z or "").strip() for z, _, _ in orders if str(z or "").strip()]
        list11_meta, warn_msg = get_list11_order_meta(self.cursor, zak_list)
        self._last_list11_warn = warn_msg
        if warn_msg:
            self.status.config(text=warn_msg, fg="#b45309")

        base_cols = [
            ("zaknum", "Заказ", 140, "center"),
            ("konname", "Конструкция", 160, "w"),
            ("numizdelie", "Изделие", 85, "center"),
        ]
        wp_cols = [
            (f"ip_{ip}", f"{name}\n({ip})", 165, "center")
            for ip, name in workplaces
        ]
        extra_cols = [
            ("ship_date", "Дата отгрузки", 130, "center"),
            ("machine", "МАШИНА", 155, "w"),
        ]
        self.orders_columns_meta = base_cols + wp_cols + extra_cols

        cache = []
        for zaknum, konname, numizdelie in orders:
            zk_clean = str(zaknum or "").strip()
            ship_dt_obj, ship_str, mach_str = list11_meta.get(zk_clean.upper(), (date.min, "", ""))

            disp_row = [
                zk_clean,
                str(konname or ""),
                str(numizdelie or ""),
            ]
            sort_row = [
                self._natural_key(zk_clean),
                self._natural_key(str(konname or "")),
                self._float_or_str(numizdelie),
            ]
            for ip, _ in workplaces:
                t = cells.get((zaknum, konname, numizdelie, ip))
                disp_row.append(t.strftime("%d.%m %H:%M") if t else "0")
                sort_row.append(t if t is not None else datetime.min)

            disp_row.append(ship_str)
            sort_row.append(ship_dt_obj)

            disp_row.append(mach_str)
            sort_row.append(self._natural_key(mach_str))

            cache.append((disp_row, sort_row))

        self.orders_rows_cache = cache
        self._render_orders_grid()

    def _get_orders_col_idx(self, col_id: str):
        for idx, (cid, _, _, _) in enumerate(self.orders_columns_meta):
            if cid == col_id:
                return idx
        return None

    def _update_orders_filters_label(self):
        parts = []
        if self.orders_ship_date_filter:
            parts.append(f"Дата отгрузки: {self.orders_ship_date_filter}")
        if self.orders_machine_filter:
            parts.append(f"МАШИНА: {self.orders_machine_filter}")
        self.orders_active_filters_label.config(text=" | ".join(parts))

    def on_orders_double_click(self, row_idx: int, col_idx: int, row_values):
        if not row_values or col_idx is None or col_idx >= len(self.orders_columns_meta):
            return

        col_id = self.orders_columns_meta[col_idx][0]

        if col_id == "ship_date":
            val = str(row_values[col_idx] or "").strip()
            if not val:
                return
            self.orders_ship_date_filter = None if self.orders_ship_date_filter == val else val
            self._render_orders_grid()
            return

        if col_id == "machine":
            val = str(row_values[col_idx] or "").strip()
            if not val:
                return
            self.orders_machine_filter = None if self.orders_machine_filter == val else val
            self._render_orders_grid()
            return

        if col_id == "zaknum":
            zaknum = str(row_values[0] or "").strip()
            if not zaknum:
                return
            if self._orders_search_job is not None:
                try:
                    self.root.after_cancel(self._orders_search_job)
                    self._orders_search_job = None
                except Exception:
                    pass

            current_filter = self.orders_search_var.get().strip()
            self.orders_search_var.set("" if current_filter == zaknum else zaknum)
            if self._orders_search_job is not None:
                try:
                    self.root.after_cancel(self._orders_search_job)
                    self._orders_search_job = None
                except Exception:
                    pass
            self.refresh_orders()

    def on_orders_right_click(self, row_idx: int, col_idx: int, row_values):
        """ПКМ по строке на вкладке «Заказы» — открывает плитку эскизов конструкций заказа."""
        if not row_values:
            return
        zaknum = str(row_values[0] or "").strip()
        if not zaknum:
            return
        ship_idx = self._get_orders_col_idx("ship_date")
        ship_str = str(row_values[ship_idx] or "").strip() if (ship_idx is not None and ship_idx < len(row_values)) else ""
        self.open_order_constructions_preview(zaknum, ship_date_str=ship_str)

    def _get_order_info_for_preview(self, zaknum: str, ship_date_str: str = "") -> dict:
        """Собирает шапку заказа для OrderConstructionsPopup (из кэша «Выбор» или из CCALC.BASE1)."""
        cached_map = getattr(self.root, "order_by_zaknum", None)
        if isinstance(cached_map, dict) and zaknum in cached_map:
            return dict(cached_map[zaknum])

        info = {"zaknum": zaknum}
        if ship_date_str:
            info["date_ship"] = ship_date_str

        if self._ensure_connection(show_error=False):
            try:
                self.cursor.execute(
                    f"SELECT MAX(SERIES), MAX(COLORNAME), COUNT(*), MAX(ADRESS) "
                    f"FROM `{SRC_DB}`.`BASE1` WHERE TRIM(ZAKNUM) = %s",
                    (zaknum,),
                )
                row = self.cursor.fetchone()
                if row:
                    seriya, color, kolvo, adress = row
                    if clean_str(seriya):
                        info["seriya"] = clean_str(seriya)
                    if clean_str(color):
                        info["color"] = clean_str(color)
                    if kolvo:
                        info["kolvo"] = str(int(kolvo))
                    if clean_str(adress):
                        info["adress"] = clean_str(adress)
            except Exception as e:
                self._safe_rollback()
                workshop_logger.warning("Не удалось получить шапку заказа %s из BASE1: %s", zaknum, e)

        return info

    def open_order_constructions_preview(self, zaknum: str, ship_date_str: str = ""):
        """Открывает всплывающее окно эскизов конструкций заказа (аналогично окну «Выбор»)."""
        if self._order_preview_popup is not None:
            try:
                if self._order_preview_popup.winfo_exists():
                    self._order_preview_popup.destroy()
            except tk.TclError:
                pass
            self._order_preview_popup = None

        order_info = self._get_order_info_for_preview(zaknum, ship_date_str=ship_date_str)
        self._order_preview_popup = OrderConstructionsPopup(self.root, zaknum, order_info=order_info)

    @staticmethod
    def _natural_key(text: str):
        return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r'(\d+)', text)]

    @staticmethod
    def _float_or_str(val):
        try:
            return (0, float(val))
        except (ValueError, TypeError):
            return (1, str(val or ""))

    def sort_orders_by_idx(self, col_idx: int):
        if col_idx < 0 or col_idx >= len(self.orders_columns_meta):
            return
        if self.orders_sort_idx == col_idx:
            self.orders_sort_reverse = not self.orders_sort_reverse
        else:
            self.orders_sort_idx = col_idx
            self.orders_sort_reverse = col_idx >= 3
        self._render_orders_grid()

    def _render_orders_grid(self):
        headers = []
        widths = []
        anchors = []
        for idx, (_, base_title, width, anchor) in enumerate(self.orders_columns_meta):
            title = base_title
            if idx == self.orders_sort_idx:
                arrow = " ▼" if self.orders_sort_reverse else " ▲"
                title = f"{base_title}{arrow}"
            headers.append(title)
            widths.append(width)
            anchors.append(anchor)

        ship_idx = self._get_orders_col_idx("ship_date")
        mach_idx = self._get_orders_col_idx("machine")

        rows_to_show = []
        for disp_row, sort_row in self.orders_rows_cache:
            if self.orders_ship_date_filter and ship_idx is not None:
                if str(disp_row[ship_idx] or "").strip() != self.orders_ship_date_filter:
                    continue
            if self.orders_machine_filter and mach_idx is not None:
                if str(disp_row[mach_idx] or "").strip() != self.orders_machine_filter:
                    continue
            rows_to_show.append((disp_row, sort_row))

        if self.orders_sort_idx is not None:
            s_idx = self.orders_sort_idx
            rows_to_show.sort(
                key=lambda item: item[1][s_idx],
                reverse=self.orders_sort_reverse,
            )

        disp_rows = [item[0] for item in rows_to_show]
        self.grid_orders.set_data(headers, widths, anchors, disp_rows)
        self._update_orders_filters_label()

    def set_taxel_period(self, days: int):
        self.taxel_date_to = date.today()
        self.taxel_date_from = self.taxel_date_to - timedelta(days=days - 1)
        self.taxel_from_var.set(self.taxel_date_from.strftime("%Y-%m-%d"))
        self.taxel_to_var.set(self.taxel_date_to.strftime("%Y-%m-%d"))
        self.refresh_timesheet()

    def refresh_timesheet(self):
        if not self._ensure_connection(show_error=False):
            return
        try:
            date_from = datetime.strptime(self.taxel_from_var.get().strip(), "%Y-%m-%d").date()
            date_to = datetime.strptime(self.taxel_to_var.get().strip(), "%Y-%m-%d").date()
        except ValueError:
            messagebox.showerror("Ошибка", "Неверный формат даты табеля.")
            return

        if date_from > date_to:
            date_from, date_to = date_to, date_from
            self.taxel_from_var.set(date_from.strftime("%Y-%m-%d"))
            self.taxel_to_var.set(date_to.strftime("%Y-%m-%d"))

        dates_list, workers, cells = get_timesheet_data(self.cursor, date_from, date_to)
        headers = ["ФИО"] + [d.strftime("%d.%m") for d in dates_list] + ["Всего"]
        widths = [250] + [64 for _ in dates_list] + [78]
        anchors = ["w"] + ["center" for _ in dates_list] + ["center"]

        rows = []
        for rab, fio in workers:
            row = [fio]
            total = 0.0
            has_any = False
            for d in dates_list:
                h = cells.get((rab, d))
                if h is not None:
                    row.append(f"{h:.1f}")
                    total += h
                    has_any = True
                else:
                    row.append("")
            row.append(f"{total:.1f}" if total > 0 else "")
            if has_any:
                rows.append(row)

        self.grid_taxel.set_data(headers, widths, anchors, rows)

    def check_sessions(self):
        if not self._ensure_connection(show_error=False):
            messagebox.showerror("Ошибка", "Нет подключения к БД.")
            return
        try:
            rows = get_problematic_sessions(self.cursor)
        except Exception as e:
            self._safe_rollback()
            workshop_logger.error("Ошибка проверки сессий: %s", e)
            messagebox.showerror("Ошибка", f"Не удалось получить список:\n{e}")
            return

        headers = [
            "RAB", "ФИО", "IP", "Рабочее место",
            "Начало", "Конец (неверный)", "Часов",
        ]
        widths = [95, 215, 70, 195, 155, 155, 85]
        anchors = ["center", "w", "center", "w", "center", "center", "center"]

        grid_rows = []
        for rab, fio, ip, place, ts, te, minutes in rows:
            hours = round(float(minutes) / 60.0, 1) if minutes else 0.0
            grid_rows.append([
                rab,
                fio or "",
                ip,
                place or "-",
                ts.strftime("%Y-%m-%d %H:%M") if ts else "",
                te.strftime("%Y-%m-%d %H:%M") if te else "",
                f"{hours:.1f}",
            ])

        self.grid_check.set_data(headers, widths, anchors, grid_rows)
        self.check_info.config(
            text=f"Найдено проблемных сессий: {len(rows)}. "
                 f"(Закрытие позже 18:00 дня открытия, включая дни, которые уже прошли.)"
        )

    def fix_sessions(self):
        if not self._ensure_connection(show_error=False):
            messagebox.showerror("Ошибка", "Нет подключения к БД.")
            return
        try:
            rows = get_problematic_sessions(self.cursor)
        except Exception as e:
            self._safe_rollback()
            messagebox.showerror("Ошибка", f"Не удалось получить список:\n{e}")
            return

        cutoff_day = date.today()
        fixable = [r for r in rows if r[4] and r[4].date() < cutoff_day]
        if not fixable:
            messagebox.showinfo(
                "Нечего исправлять",
                "Нет проблемных сессий, начатых до сегодняшнего дня.",
            )
            return

        if not messagebox.askyesno(
            "Подтверждение",
            f"Будет исправлено {len(fixable)} сессий (до {cutoff_day}).\n"
            f"Время окончания будет установлено в 18:00 дня открытия.\n"
            f"Продолжить?",
        ):
            return

        try:
            affected = fix_problematic_sessions(self.cursor, self.conn, cutoff_day)
            workshop_logger.info("Исправлено проблемных сессий: %s (до %s)", affected, cutoff_day)
        except Exception as e:
            self._safe_rollback()
            workshop_logger.error("Ошибка исправления сессий: %s", e)
            messagebox.showerror("Ошибка", f"Не удалось исправить:\n{e}")
            return

        messagebox.showinfo(
            "Готово",
            f"Исправлено сессий: {affected}.\n"
            f"Список проблемных сессий и табель обновлены.",
        )
        self.check_sessions()
        self.refresh_timesheet()

    def on_orders_search_change(self, *args):
        if self._orders_search_job is not None:
            try:
                self.root.after_cancel(self._orders_search_job)
            except Exception:
                pass
        self._orders_search_job = self.root.after(500, self.refresh_orders)

    def clear_orders_search(self):
        if self._orders_search_job is not None:
            try:
                self.root.after_cancel(self._orders_search_job)
                self._orders_search_job = None
            except Exception:
                pass
        self.orders_ship_date_filter = None
        self.orders_machine_filter = None
        self.orders_search_var.set("")
        if self._orders_search_job is not None:
            try:
                self.root.after_cancel(self._orders_search_job)
                self._orders_search_job = None
            except Exception:
                pass
        self.refresh_orders()

    def export_current_tab(self):
        current = self.notebook.index(self.notebook.select())
        tab_map = {
            0: ("workers", self.grid_workers),
            1: ("detals", self.grid_detals),
            2: ("orders", self.grid_orders),
            3: ("taxel", self.grid_taxel),
            4: ("check", self.grid_check),
        }
        name, grid = tab_map.get(current, ("workers", self.grid_workers))

        filepath = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv")],
            initialfile=f"analysis_{name}_{self.date_var.get()}.csv",
        )
        if not filepath:
            return
        try:
            with open(filepath, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=";")
                headers = [h.replace("\n", " ") for h in grid.headers]
                writer.writerow(headers)
                for row in grid.rows:
                    writer.writerow(row)
            messagebox.showinfo("Готово", f"Данные сохранены в:\n{filepath}")
        except Exception as e:
            workshop_logger.error("Ошибка экспорта CSV: %s", e)
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{e}")

    def _schedule_auto_refresh(self):
        self._cancel_timers()
        if self.winfo_exists():
            self._auto_refresh_job = self.root.after(AUTO_REFRESH_MS, self.auto_refresh)

    def auto_refresh(self):
        try:
            if self.winfo_exists() and self.winfo_ismapped():
                if self.notebook.index(self.notebook.select()) != 4:
                    self.refresh_all()
        except Exception as e:
            workshop_logger.error("Ошибка автообновления: %s", e)
            self.status.config(text=f"Ошибка: {e}", fg="red")
        finally:
            self._schedule_auto_refresh()

    def _cancel_timers(self):
        for job_attr in ("_auto_refresh_job", "_orders_search_job"):
            job = getattr(self, job_attr, None)
            if job is not None:
                try:
                    self.root.after_cancel(job)
                except Exception:
                    pass
                setattr(self, job_attr, None)

    def _on_destroy(self, event=None):
        if event is not None and event.widget is not self:
            return
        self._cancel_timers()
        if self._order_preview_popup is not None:
            try:
                if self._order_preview_popup.winfo_exists():
                    self._order_preview_popup.destroy()
            except tk.TclError:
                pass
            self._order_preview_popup = None
        try:
            if self.cursor:
                self.cursor.close()
        except Exception:
            pass
        try:
            if self.conn and self.conn.open:
                self.conn.close()
        except Exception:
            pass