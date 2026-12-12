# -*- coding: utf-8 -*-
"""
Модуль 22: screen_svodnaya.py (v1.1 — многопользовательский режим)
Экран раздела «Сводная»:
  - Вкладка «Очередь (999)»: нераспределённые заказы (заявка=999), фильтры (проверенные, дата отгрузки,
    машина, поиск), мультивыделение, кнопка «Сформировать сводную №...», перевод в 0 (просчёт/снят),
    просмотр эскизов по ПКМ.
  - Обработка конфликтов (SvodConflictError): если другой ПК уже забрал часть заказов из очереди 999,
    выводится подробный список конфликтов с предложением оформить сводную по оставшимся свободным заказам.
  - Автоматическое тихое обновление (`refresh_if_idle`) при изменениях с других компьютеров.
  - 6 вкладок ведомостей: «Длинномер», «Штучка», «Пакетики», «Москитные сетки»,
    «Дверные петли», «Штапик» с печатью A4 (ч/б PDF), сохранением PDF и экспортом в Excel.
"""

import tempfile
import threading
import uuid
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from config_db import clean_str
from construction_preview import OrderConstructionsPopup
import migration_engine
from svod_engine import (
    UNASSIGNED_ZAYAVKA,
    CANCELLED_ZAYAVKA,
    SvodConflictError,
    ensure_svod_schema,
    get_next_svod_num,
    fetch_saved_svods_summary,
    fetch_orders_by_zayavka,
    create_svodnaya,
    recalculate_svodnaya,
    set_orders_zayavka,
    fetch_svod_bundle,
    fetch_nom_for_pacet_editor,
    set_nom_pacet_flag,
    build_svod_form_pdf,
    print_pdf_file_a4,
    export_svod_to_excel,
    _fmt_num,
    _fmt_dim,
    _to_float,
)


# ================= ДИАЛОГ НАСТРОЙКИ СПРАВОЧНИКА ПАКЕТИКОВ (NOM.PACET) =================
class PacetNomEditorDialog(tk.Toplevel):
    def __init__(self, parent, on_changed=None):
        super().__init__(parent)
        self.on_changed = on_changed
        self.title("Настройка пакетиков — справочник CCALC.NOM (столбец PACET)")
        self.geometry("920x620")
        self.minsize(720, 460)
        self.transient(parent)
        self.grab_set()

        self.rows_by_art = {}
        self.changed = False

        self._build_ui()
        self.bind("<Escape>", lambda _e: self._on_close())
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._reload()

    def _build_ui(self):
        top = ttk.Frame(self, padding=(10, 8))
        top.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(top, text="Поиск (артикул / наименование):").pack(side=tk.LEFT)
        self.var_search = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.var_search, width=32)
        ent.pack(side=tk.LEFT, padx=(6, 8))
        ent.bind("<Return>", lambda _e: self._reload())

        self.var_only_on = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            top, text="Только отмеченные (PACET = Да)",
            variable=self.var_only_on, command=self._reload
        ).pack(side=tk.LEFT, padx=6)

        ttk.Button(top, text="🔍 Найти", command=self._reload).pack(side=tk.LEFT, padx=4)
        ttk.Button(top, text="✕ Сброс", command=self._reset_search).pack(side=tk.LEFT, padx=2)

        hint = ttk.Label(
            self,
            foreground="#334155",
            text="💡 Двойной клик по строке или клавиша Пробел — переключить «Пакетик (Да/Нет)». Изменения сохраняются в CCALC.NOM.PACET.",
            font=("Segoe UI", 8, "italic"), padding=(10, 2)
        )
        hint.pack(side=tk.TOP, fill=tk.X)

        body = ttk.Frame(self, padding=(10, 4))
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols = ("pacet", "matart", "matname", "edizm", "color", "art1c")
        self.tree = ttk.Treeview(body, columns=cols, show="headings", selectmode="browse")
        self.tree.heading("pacet",   text="Пакетик")
        self.tree.heading("matart",  text="MATART")
        self.tree.heading("matname", text="Наименование (MATNAME)")
        self.tree.heading("edizm",   text="Ед.")
        self.tree.heading("color",   text="Цвет")
        self.tree.heading("art1c",   text="Артикул 1С")

        self.tree.column("pacet",   width=76,  anchor=tk.CENTER, stretch=False)
        self.tree.column("matart",  width=130, anchor=tk.W,      stretch=False)
        self.tree.column("matname", width=360, anchor=tk.W,      stretch=True)
        self.tree.column("edizm",   width=55,  anchor=tk.CENTER, stretch=False)
        self.tree.column("color",   width=110, anchor=tk.W,      stretch=False)
        self.tree.column("art1c",   width=130, anchor=tk.W,      stretch=False)

        sb_y = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb_y.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.tag_configure("on",  background="#dcfce7", foreground="#14532d")
        self.tree.tag_configure("off", background="#ffffff", foreground="#0f172a")
        self.tree.bind("<Double-1>", lambda _e: self._toggle_selected())
        self.tree.bind("<space>",    lambda _e: self._toggle_selected())

        bot = ttk.Frame(self, padding=(10, 6))
        bot.pack(side=tk.BOTTOM, fill=tk.X)
        self.lbl_info = ttk.Label(bot, text="", font=("Segoe UI", 9, "bold"), foreground="#475569")
        self.lbl_info.pack(side=tk.LEFT)
        ttk.Button(bot, text="Закрыть", command=self._on_close).pack(side=tk.RIGHT)
        ttk.Button(bot, text="✓ Переключить выбранный", command=self._toggle_selected).pack(side=tk.RIGHT, padx=6)

    def _reset_search(self):
        self.var_search.set("")
        self.var_only_on.set(False)
        self._reload()

    def _reload(self):
        try:
            rows = fetch_nom_for_pacet_editor(
                search_text=self.var_search.get().strip(),
                only_checked=self.var_only_on.get(),
                limit=1500,
            )
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить CCALC.NOM:\n{e}", parent=self)
            return

        self.rows_by_art.clear()
        self.tree.delete(*self.tree.get_children())
        on_cnt = 0
        for r in rows:
            art = clean_str(r.get("MATART"))
            if not art:
                continue
            is_on = bool(int(r.get("PACET") or 0))
            if is_on:
                on_cnt += 1
            self.rows_by_art[art] = is_on
            self.tree.insert(
                "", tk.END, iid=art,
                values=(
                    "✓ Да" if is_on else "— Нет",
                    art,
                    clean_str(r.get("MATNAME")),
                    clean_str(r.get("EDIZM")),
                    clean_str(r.get("COLOR")),
                    clean_str(r.get("ART_1C")),
                ),
                tags=("on" if is_on else "off",),
            )
        self.lbl_info.configure(text=f"Показано позиций: {len(self.rows_by_art)}  |  Отмечено для пакетиков: {on_cnt}")

    def _toggle_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        art = sel[0]
        new_state = not self.rows_by_art.get(art, False)
        try:
            set_nom_pacet_flag(art, new_state)
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось сохранить PACET для {art}:\n{e}", parent=self)
            return
        self.rows_by_art[art] = new_state
        self.changed = True
        vals = list(self.tree.item(art, "values"))
        vals[0] = "✓ Да" if new_state else "— Нет"
        self.tree.item(art, values=vals, tags=("on" if new_state else "off",))
        on_cnt = sum(1 for v in self.rows_by_art.values() if v)
        self.lbl_info.configure(text=f"Показано позиций: {len(self.rows_by_art)}  |  Отмечено для пакетиков: {on_cnt}")

    def _on_close(self):
        if self.changed and self.on_changed:
            try:
                self.on_changed()
            except Exception:
                pass
        self.destroy()


# ================= ГЛАВНЫЙ ЭКРАН «СВОДНАЯ» =================
class SvodnayaFrame(ttk.Frame):
    TAB_TO_FORM_KEY = {
        2: "dlinnomer",
        3: "shtuchka",
        4: "packets",
        5: "moskitki",
        6: "petli",
        7: "shtapik",
    }

    def __init__(self, parent, on_back_to_vybor=None, on_svod_changed=None, on_open_raskroy=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.on_svod_changed = on_svod_changed
        self.on_open_raskroy = on_open_raskroy

        self.queue_orders = []
        self.queue_by_zak = {}
        self.saved_svods = []
        self.svod_label_to_num = {}
        self.current_svod_num = None
        self.current_bundle = None
        self._preview_popup = None
        self._pacet_dlg = None
        self._busy_sync = False

        self._build_ui()

    def _build_ui(self):
        # --- ВЕРХНЯЯ ПАНЕЛЬ ---
        top1 = ttk.Frame(self, padding=(10, 6))
        top1.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            ttk.Button(top1, text="← К Заказам", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(top1, text="Сводная №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_svod_choice = tk.StringVar()
        self.cmb_svod = ttk.Combobox(top1, textvariable=self.var_svod_choice, state="readonly", width=34)
        self.cmb_svod.pack(side=tk.LEFT, padx=(4, 6))
        self.cmb_svod.bind("<<ComboboxSelected>>", lambda _e: self._on_svod_selected())

        ttk.Button(top1, text="🔄 Обновить", command=self.refresh_all).pack(side=tk.LEFT, padx=2)
        ttk.Button(top1, text="⚙ Пересчитать сводную", command=self._on_recalc_current_svod).pack(side=tk.LEFT, padx=2)

        self.btn_sync_l11 = ttk.Button(
            top1, text="📥 Обновить LIST11 (2010.mdb)", command=self._on_sync_list11
        )
        self.btn_sync_l11.pack(side=tk.LEFT, padx=(10, 2))

        ttk.Button(
            top1, text="🛍 Пакетики (NOM.PACET)", command=self._open_pacet_editor
        ).pack(side=tk.LEFT, padx=4)

        self.btn_to_raskroy = ttk.Button(
            top1, text="✂ В Раскрой по сводной →", command=self._on_go_raskroy
        )
        self.btn_to_raskroy.pack(side=tk.RIGHT, padx=4)

        # --- ПАНЕЛЬ ДЕЙСТВИЙ И ПЕЧАТИ ---
        top2 = ttk.Frame(self, padding=(10, 2))
        top2.pack(side=tk.TOP, fill=tk.X)

        self.btn_create_svod = tk.Button(
            top2,
            text="➕ Сформировать сводную № ...",
            bg="#16a34a", fg="#ffffff",
            activebackground="#15803d", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=4, cursor="hand2",
            command=self._on_create_svod_from_queue,
        )
        self.btn_create_svod.pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(top2, text="⊘ В 0 (просчёт/снят)", command=self._on_mark_zero).pack(side=tk.LEFT, padx=2)
        ttk.Button(top2, text="↩ Вернуть в 999", command=self._on_return_to_999).pack(side=tk.LEFT, padx=2)

        ttk.Separator(top2, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)

        ttk.Button(top2, text="🖨 Печать текущей вкладки", command=self._on_print_current_tab).pack(side=tk.LEFT, padx=2)
        ttk.Button(top2, text="📄 Сохранить PDF вкладки", command=self._on_save_pdf_current_tab).pack(side=tk.LEFT, padx=2)
        ttk.Button(top2, text="📊 Выгрузить всю сводную в Excel", command=self._on_export_excel).pack(side=tk.LEFT, padx=4)

        # --- ВКЛАДКИ ---
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=(6, 4))

        self._build_tab_queue()
        self._build_tab_svod_orders()
        self._build_tab_dlinnomer()
        self._build_tab_shtuchka()
        self._build_tab_packets()
        self._build_tab_moskitki()
        self._build_tab_petli()
        self._build_tab_shtapik()

        self.lbl_status = ttk.Label(
            self, text="Готов к работе", font=("Segoe UI", 9, "bold"), foreground="#334155", padding=(10, 4)
        )
        self.lbl_status.pack(side=tk.BOTTOM, fill=tk.X)

    @staticmethod
    def _make_tree(parent, cols_spec, selectmode="extended"):
        frame = ttk.Frame(parent)
        frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        col_ids = [c[0] for c in cols_spec]
        tree = ttk.Treeview(frame, columns=col_ids, show="headings", selectmode=selectmode)
        for cid, title, w, anchor, stretch in cols_spec:
            tree.heading(cid, text=title)
            tree.column(cid, width=w, minwidth=min(w, 40), anchor=anchor, stretch=stretch)
        sb_y = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=tree.yview)
        sb_x = ttk.Scrollbar(frame, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree.tag_configure("even", background="#ffffff")
        tree.tag_configure("odd",  background="#f8fafc")
        tree.tag_configure("warn", background="#fef3c7")
        return tree

    def _build_tab_queue(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 📋 Очередь (999) ")

        flt = ttk.Frame(tab)
        flt.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        self.var_q_only_checked = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            flt, text="Только проверенные ([1] зелёный)",
            variable=self.var_q_only_checked, command=self._refresh_queue_tree
        ).pack(side=tk.LEFT)

        ttk.Label(flt, text="Отгрузка:").pack(side=tk.LEFT, padx=(12, 4))
        self.var_q_ship = tk.StringVar(value="Все")
        self.cmb_q_ship = ttk.Combobox(flt, textvariable=self.var_q_ship, state="readonly", width=13)
        self.cmb_q_ship.pack(side=tk.LEFT)
        self.cmb_q_ship.bind("<<ComboboxSelected>>", lambda _e: self._refresh_queue_tree())

        ttk.Label(flt, text="Машина:").pack(side=tk.LEFT, padx=(10, 4))
        self.var_q_car = tk.StringVar(value="Все")
        self.cmb_q_car = ttk.Combobox(flt, textvariable=self.var_q_car, state="readonly", width=10)
        self.cmb_q_car.pack(side=tk.LEFT)
        self.cmb_q_car.bind("<<ComboboxSelected>>", lambda _e: self._refresh_queue_tree())

        ttk.Label(flt, text="Поиск:").pack(side=tk.LEFT, padx=(10, 4))
        self.var_q_search = tk.StringVar()
        self.var_q_search.trace_add("write", lambda *_: self._refresh_queue_tree())
        ttk.Entry(flt, textvariable=self.var_q_search, width=18).pack(side=tk.LEFT)

        ttk.Button(flt, text="Выделить все видимые", command=self._select_all_queue).pack(side=tk.RIGHT, padx=2)
        ttk.Button(flt, text="✕ Сброс", width=8, command=self._reset_queue_filters).pack(side=tk.RIGHT, padx=4)

        cols = [
            ("checked",   "Пров.",        52, tk.CENTER, False),
            ("zaknum",    "№ Заказа",    120, tk.W,      False),
            ("date_ship", "Отгрузка",     88, tk.CENTER, False),
            ("machine",   "Машина",       65, tk.CENTER, False),
            ("date_zay",  "Дата заявки",  88, tk.CENTER, False),
            ("konstr",    "Констр",       60, tk.CENTER, False),
            ("plosh",     "Площадь м²",   82, tk.E,      False),
            ("ves",       "Вес кг",       72, tk.E,      False),
            ("proizvod",  "Профиль",      95, tk.W,      False),
            ("seriya",    "Серия",       105, tk.W,      False),
            ("color",     "Цвет",        120, tk.W,      False),
            ("prim",      "Примечание",  200, tk.W,      True),
        ]
        self.tree_queue = self._make_tree(tab, cols, selectmode="extended")
        self.tree_queue.bind("<Button-3>", self._on_queue_right_click)
        self.tree_queue.bind("<<TreeviewSelect>>", lambda _e: self._update_queue_footer())

        self.lbl_queue_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_queue_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _build_tab_svod_orders(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 📦 Состав сводной ")

        cols = [
            ("zaknum",      "№ Заказа",    125, tk.W,      False),
            ("date_ship",   "Отгрузка",     90, tk.CENTER, False),
            ("machine",     "Машина",       70, tk.CENTER, False),
            ("raskroi_num", "№ Раскроя",    80, tk.CENTER, False),
            ("konstr",      "Констр",       62, tk.CENTER, False),
            ("plosh",       "Площадь м²",   82, tk.E,      False),
            ("ves",         "Вес кг",       72, tk.E,      False),
            ("proizvod",    "Профиль",      95, tk.W,      False),
            ("seriya",      "Серия",       105, tk.W,      False),
            ("color",       "Цвет",        130, tk.W,      False),
            ("prim",        "Примечание",  200, tk.W,      True),
        ]
        self.tree_svod_orders = self._make_tree(tab, cols, selectmode="extended")
        self.tree_svod_orders.bind("<Button-3>", self._on_svod_order_right_click)

        self.lbl_svod_orders_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_svod_orders_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _build_tab_dlinnomer(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 📏 Длинномер ")
        cols = [
            ("matart",   "Артикул (MATART)", 140, tk.W,      False),
            ("matname",  "Наименование",     380, tk.W,      True),
            ("kolvo",    "Кол-во",            95, tk.E,      False),
            ("edizm",    "Ед. изм.",          65, tk.CENTER, False),
            ("matcolor", "Цвет",             150, tk.W,      False),
            ("ostatok",  "Остаток 1С",        95, tk.E,      False),
        ]
        self.tree_dlin = self._make_tree(tab, cols, selectmode="browse")
        self.lbl_dlin_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_dlin_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _build_tab_shtuchka(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 🔩 Штучка ")
        cols = [
            ("svod_num", "Св. №",             65, tk.CENTER, False),
            ("matart",   "Артикул (MATART)", 135, tk.W,      False),
            ("matname",  "Наименование",     360, tk.W,      True),
            ("kolvo",    "Кол-во",            90, tk.E,      False),
            ("edizm",    "Ед. изм.",          65, tk.CENTER, False),
            ("art_1c",   "Артикул 1С",       145, tk.W,      False),
            ("ostatok",  "Остаток 1С",        95, tk.E,      False),
        ]
        self.tree_sht = self._make_tree(tab, cols, selectmode="browse")
        self.lbl_sht_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_sht_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _build_tab_packets(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 🛍 Пакетики ")
        cols = [
            ("zaknum",   "Заказ",            125, tk.W,      False),
            ("ship_car", "Отгр / Маш",       100, tk.CENTER, False),
            ("matart",   "Артикул",          125, tk.W,      False),
            ("matname",  "Наименование",     340, tk.W,      True),
            ("edizm",    "Ед. изм.",          65, tk.CENTER, False),
            ("kolvo",    "Кол-во",            80, tk.E,      False),
            ("matcolor", "Цвет",             140, tk.W,      False),
        ]
        self.tree_packets = self._make_tree(tab, cols, selectmode="browse")
        self.lbl_packets_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_packets_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _build_tab_moskitki(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 🦟 Москитные сетки ")
        cols = [
            ("ship_car",  "Отгр / Маш",  95, tk.CENTER, False),
            ("zaknum",    "Заказ",      120, tk.W,      False),
            ("konid",     "К",           46, tk.CENTER, False),
            ("matname",   "Тип М/С",    260, tk.W,      True),
            ("l",         "L",           70, tk.E,      False),
            ("h",         "H",           70, tk.E,      False),
            ("kolvo",     "Шт",          50, tk.CENTER, False),
            ("l_cut",     "L пил",       72, tk.E,      False),
            ("h_cut",     "H пил",       72, tk.E,      False),
            ("deduct",    "-мм",         50, tk.CENTER, False),
            ("colorname", "Цвет",       140, tk.W,      False),
        ]
        self.tree_ms = self._make_tree(tab, cols, selectmode="browse")
        self.lbl_ms_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_ms_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _build_tab_petli(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 🚪 Дверные петли ")
        cols = [
            ("ship_car", "Отгр / Маш",  100, tk.CENTER, False),
            ("zaknum",   "Заказ",       125, tk.W,      False),
            ("matart",   "Артикул",     130, tk.W,      False),
            ("matname",  "Наименование", 340, tk.W,     True),
            ("matcolor", "Цвет",        150, tk.W,      False),
            ("kolvo",    "Кол-во шт.",   85, tk.E,      False),
        ]
        self.tree_petli = self._make_tree(tab, cols, selectmode="browse")
        self.lbl_petli_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_petli_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _build_tab_shtapik(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 📐 Штапик ")
        cols = [
            ("ship_car", "Отгр / Маш",  100, tk.CENTER, False),
            ("zaknum",   "Заказ",       125, tk.W,      False),
            ("matart",   "Артикул",     135, tk.W,      False),
            ("matname",  "Наименование", 310, tk.W,     True),
            ("matcolor", "Цвет",        180, tk.W,      False),
            ("kolvo",    "Метраж м/п",   95, tk.E,      False),
        ]
        self.tree_shtapik = self._make_tree(tab, cols, selectmode="browse")
        self.lbl_shtapik_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_shtapik_footer.pack(side=tk.BOTTOM, fill=tk.X)

    # ================= АКТИВАЦИЯ И ЗАГРУЗКА ДАННЫХ =================
    def on_activate(self, select_svod_num=None, preselect_zaknums=None):
        try:
            ensure_svod_schema()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось инициализировать схему Сводной:\n{e}", parent=self)
            return

        self.refresh_all(select_svod_num=select_svod_num)

        if preselect_zaknums:
            target_set = {clean_str(z) for z in preselect_zaknums if clean_str(z)}
            iids = [iid for iid in self.tree_queue.get_children() if iid in target_set]
            if iids:
                self.notebook.select(0)
                self.tree_queue.selection_set(iids)
                self.tree_queue.see(iids[0])
                self._update_queue_footer()

    def refresh_if_idle(self, remote_notice: str = ""):
        """Тихое обновление от шины sync_bus с сохранением выделения в очереди."""
        if self._busy_sync:
            return
        if self._pacet_dlg is not None:
            try:
                if self._pacet_dlg.winfo_exists():
                    return
            except tk.TclError:
                pass
        prev_sel = list(self.tree_queue.selection())
        prev_y = self.tree_queue.yview()[0]
        self.refresh_all(select_svod_num=self.current_svod_num, silent_errors=True)
        still_here = [z for z in prev_sel if self.tree_queue.exists(z)]
        if still_here:
            self.tree_queue.selection_set(still_here)
        try:
            self.tree_queue.yview_moveto(prev_y)
        except Exception:
            pass
        if remote_notice:
            self.lbl_status.configure(text=remote_notice)

    def refresh_all(self, select_svod_num=None, silent_errors=False):
        target_num = select_svod_num if select_svod_num is not None else self.current_svod_num
        try:
            next_num = get_next_svod_num()
            self.btn_create_svod.configure(text=f"➕ Сформировать сводную № {next_num}")

            self.queue_orders = fetch_orders_by_zayavka(UNASSIGNED_ZAYAVKA, include_empty_as_999=True)
            self.queue_by_zak = {o["zaknum"]: o for o in self.queue_orders}
            self._populate_queue_filter_lists()
            self._refresh_queue_tree()

            self.saved_svods = fetch_saved_svods_summary()
            self.svod_label_to_num.clear()
            labels = []
            for s in self.saved_svods:
                tag = "" if s["in_svod_table"] else " [треб. пересчёт]"
                lbl = f"№ {s['svod_num']}  ({s['orders_cnt']} зак. | {s['items_cnt']} поз.){tag}"
                self.svod_label_to_num[lbl] = s["svod_num"]
                labels.append(lbl)
            self.cmb_svod["values"] = labels

            if labels:
                picked_lbl = None
                if target_num is not None:
                    for lbl, num in self.svod_label_to_num.items():
                        if num == int(target_num):
                            picked_lbl = lbl
                            break
                if picked_lbl is None:
                    picked_lbl = labels[0]
                self.var_svod_choice.set(picked_lbl)
                self._load_svod_bundle(self.svod_label_to_num[picked_lbl])
            else:
                self.var_svod_choice.set("")
                self.current_svod_num = None
                self.current_bundle = None
                self._clear_svod_tabs()

            self.lbl_status.configure(
                text=f"Очередь (999): {len(self.queue_orders)} зак.  |  Всего сводных: {len(self.saved_svods)}"
            )
        except Exception as e:
            if not silent_errors:
                messagebox.showerror("Ошибка загрузки Сводной", str(e), parent=self)

    def _populate_queue_filter_lists(self):
        ships = sorted({o["date_ship"] for o in self.queue_orders if o.get("date_ship")})
        cars = sorted({o["machine"] for o in self.queue_orders if o.get("machine")})
        ship_vals = ["Все", "(Пусто)"] + ships
        car_vals = ["Все", "(Пусто)"] + cars
        self.cmb_q_ship["values"] = ship_vals
        self.cmb_q_car["values"] = car_vals
        if self.var_q_ship.get() not in ship_vals:
            self.var_q_ship.set("Все")
        if self.var_q_car.get() not in car_vals:
            self.var_q_car.set("Все")

    def _reset_queue_filters(self):
        self.var_q_only_checked.set(False)
        self.var_q_ship.set("Все")
        self.var_q_car.set("Все")
        self.var_q_search.set("")
        self._refresh_queue_tree()

    def _select_all_queue(self):
        children = self.tree_queue.get_children()
        if children:
            self.tree_queue.selection_set(children)
            self._update_queue_footer()

    def _refresh_queue_tree(self):
        only_chk = self.var_q_only_checked.get()
        f_ship = self.var_q_ship.get()
        f_car = self.var_q_car.get()
        q = self.var_q_search.get().strip().lower()

        self.tree_queue.delete(*self.tree_queue.get_children())
        shown = 0
        for o in self.queue_orders:
            if only_chk and not o.get("checked"):
                continue
            if f_ship == "(Пусто)" and o.get("date_ship"):
                continue
            elif f_ship not in ("Все", "(Пусто)") and o.get("date_ship") != f_ship:
                continue
            if f_car == "(Пусто)" and o.get("machine"):
                continue
            elif f_car not in ("Все", "(Пусто)") and o.get("machine") != f_car:
                continue
            if q and not any(
                q in str(o.get(k) or "").lower()
                for k in ("zaknum", "date_ship", "machine", "proizvod", "seriya", "color", "prim")
            ):
                continue

            tag = "even" if shown % 2 == 0 else "odd"
            if not o.get("checked"):
                tag = "warn"
            self.tree_queue.insert(
                "", tk.END, iid=o["zaknum"],
                values=(
                    "✓" if o.get("checked") else "—",
                    o["zaknum"],
                    o.get("date_ship", ""),
                    o.get("machine", ""),
                    o.get("date_zay", ""),
                    o.get("konstr") or "",
                    _fmt_num(o.get("plosh"), 2) if o.get("plosh") else "",
                    _fmt_num(o.get("ves"), 1) if o.get("ves") else "",
                    o.get("proizvod", ""),
                    o.get("seriya", ""),
                    o.get("color", ""),
                    o.get("prim", ""),
                ),
                tags=(tag,),
            )
            shown += 1
        self._update_queue_footer()

    def _update_queue_footer(self):
        vis = self.tree_queue.get_children()
        sel = self.tree_queue.selection()
        sel_k = sum(self.queue_by_zak[z]["konstr"] for z in sel if z in self.queue_by_zak)
        sel_p = sum(self.queue_by_zak[z]["plosh"] for z in sel if z in self.queue_by_zak)
        self.lbl_queue_footer.configure(
            text=f"В очереди (999) показано: {len(vis)} из {len(self.queue_orders)}  |  "
                 f"Выделено: {len(sel)} зак., {sel_k} констр., {_fmt_num(sel_p, 2)} м²"
        )

    def _on_svod_selected(self):
        lbl = self.var_svod_choice.get()
        num = self.svod_label_to_num.get(lbl)
        if num is not None:
            self._load_svod_bundle(num)

    def _clear_svod_tabs(self):
        for tr in (
            self.tree_svod_orders, self.tree_dlin, self.tree_sht,
            self.tree_packets, self.tree_ms, self.tree_petli, self.tree_shtapik
        ):
            tr.delete(*tr.get_children())
        for lb in (
            self.lbl_svod_orders_footer, self.lbl_dlin_footer, self.lbl_sht_footer,
            self.lbl_packets_footer, self.lbl_ms_footer, self.lbl_petli_footer, self.lbl_shtapik_footer
        ):
            lb.configure(text="")

    def _load_svod_bundle(self, svod_num):
        self.current_svod_num = int(svod_num)
        try:
            bundle = fetch_svod_bundle(self.current_svod_num)
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить сводную № {svod_num}:\n{e}", parent=self)
            return

        self.current_bundle = bundle
        self._clear_svod_tabs()

        orders = bundle.get("orders") or []
        for idx, o in enumerate(orders):
            self.tree_svod_orders.insert(
                "", tk.END, iid=o["zaknum"],
                values=(
                    o["zaknum"], o.get("date_ship", ""), o.get("machine", ""),
                    o.get("raskroi_num", ""), o.get("konstr") or "",
                    _fmt_num(o.get("plosh"), 2) if o.get("plosh") else "",
                    _fmt_num(o.get("ves"), 1) if o.get("ves") else "",
                    o.get("proizvod", ""), o.get("seriya", ""), o.get("color", ""), o.get("prim", ""),
                ),
                tags=("even" if idx % 2 == 0 else "odd",),
            )
        tot_k = sum(o.get("konstr") or 0 for o in orders)
        tot_p = sum(_to_float(o.get("plosh")) for o in orders)
        self.lbl_svod_orders_footer.configure(
            text=f"Сводная № {svod_num}: заказов {len(orders)}, конструкций {tot_k}, площадь {_fmt_num(tot_p, 2)} м²"
        )

        dlin = bundle.get("dlinnomer") or []
        for idx, r in enumerate(dlin):
            self.tree_dlin.insert(
                "", tk.END,
                values=(
                    clean_str(r.get("MATART")),
                    clean_str(r.get("MATNAME")),
                    _fmt_num(r.get("KOLVO"), 2),
                    clean_str(r.get("EDIZM")),
                    clean_str(r.get("MATCOLOR")),
                    _fmt_num(r.get("OSTATOK_1C"), 0) if r.get("OSTATOK_1C") is not None else "",
                ),
                tags=("even" if idx % 2 == 0 else "odd",),
            )
        self.lbl_dlin_footer.configure(text=f"Длинномер (м/п., м.кв.): {len(dlin)} поз.")

        sht = bundle.get("shtuchka") or []
        for idx, r in enumerate(sht):
            self.tree_sht.insert(
                "", tk.END,
                values=(
                    str(svod_num),
                    clean_str(r.get("MATART")),
                    clean_str(r.get("MATNAME")),
                    _fmt_num(r.get("KOLVO"), 2),
                    clean_str(r.get("EDIZM")),
                    clean_str(r.get("ART_1C")),
                    _fmt_num(r.get("OSTATOK_1C"), 0) if r.get("OSTATOK_1C") is not None else "",
                ),
                tags=("even" if idx % 2 == 0 else "odd",),
            )
        self.lbl_sht_footer.configure(text=f"Штучка (склад штучных материалов): {len(sht)} поз.")

        pkts = bundle.get("packets") or []
        p_idx = 0
        for pkt in pkts:
            for it in pkt["items"]:
                kol = _to_float(it.get("KOLVO"), 0.0)
                k_str = _fmt_num(kol, 0 if abs(kol - round(kol)) < 1e-4 else 2)
                self.tree_packets.insert(
                    "", tk.END,
                    values=(
                        pkt["zaknum"], pkt.get("ship_car", ""),
                        it["MATART"], it["MATNAME"], it["EDIZM"], k_str, it["MATCOLOR"],
                    ),
                    tags=("even" if p_idx % 2 == 0 else "odd",),
                )
                p_idx += 1
        self.lbl_packets_footer.configure(
            text=f"Пакетики (NOM.PACET = Да): заказов {len(pkts)}, позиций {p_idx}"
        )

        ms_list = bundle.get("moskitki") or []
        for idx, r in enumerate(ms_list):
            self.tree_ms.insert(
                "", tk.END,
                values=(
                    r.get("SHIP_CAR", ""), r.get("ZAKNUM", ""), r.get("KONID", ""),
                    r.get("MATNAME", ""), _fmt_dim(r.get("L")), _fmt_dim(r.get("H")),
                    str(r.get("KOLVO", 1)), _fmt_dim(r.get("L_CUT")), _fmt_dim(r.get("H_CUT")),
                    str(r.get("DEDUCT", 64)), r.get("COLORNAME", ""),
                ),
                tags=("even" if idx % 2 == 0 else "odd",),
            )
        tot_ms = sum(int(r.get("KOLVO") or 0) for r in ms_list)
        self.lbl_ms_footer.configure(text=f"Москитные сетки (BASE10): {len(ms_list)} строк, всего {tot_ms} шт.")

        petli = bundle.get("petli") or []
        for idx, r in enumerate(petli):
            self.tree_petli.insert(
                "", tk.END,
                values=(
                    r.get("SHIP_CAR", ""), r.get("ZAKNUM", ""),
                    r.get("MATART", ""), r.get("MATNAME", ""),
                    r.get("MATCOLOR", ""), _fmt_num(r.get("KOLVO"), 0),
                ),
                tags=("even" if idx % 2 == 0 else "odd",),
            )
        tot_pet = sum(_to_float(r.get("KOLVO"), 0.0) for r in petli)
        self.lbl_petli_footer.configure(text=f"Дверные петли (правило ЗП): {len(petli)} строк, всего {_fmt_num(tot_pet, 0)} шт.")

        shtap = bundle.get("shtapik") or []
        for idx, r in enumerate(shtap):
            self.tree_shtapik.insert(
                "", tk.END,
                values=(
                    r.get("SHIP_CAR", ""), r.get("ZAKNUM", ""),
                    r.get("MATART", ""), r.get("MATNAME", ""),
                    r.get("MATCOLOR", ""), _fmt_num(r.get("KOLVO"), 2),
                ),
                tags=("even" if idx % 2 == 0 else "odd",),
            )
        tot_sh = sum(_to_float(r.get("KOLVO"), 0.0) for r in shtap)
        self.lbl_shtapik_footer.configure(text=f"Штапик: {len(shtap)} строк, всего {_fmt_num(tot_sh, 2)} м/п.")

        self.lbl_status.configure(
            text=f"Открыта сводная № {svod_num}  |  Заказов: {len(orders)}  |  "
                 f"Длинномер: {len(dlin)}  |  Штучка: {len(sht)}  |  Пакетики: {len(pkts)} зак."
        )

    # ================= ДЕЙСТВИЯ ПОЛЬЗОВАТЕЛЯ =================
    def _on_create_svod_from_queue(self):
        sel = list(self.tree_queue.selection())
        if not sel:
            messagebox.showwarning("Выбор заказов", "Выделите заказы на вкладке «Очередь (999)».", parent=self)
            self.notebook.select(0)
            return

        unchecked = [z for z in sel if not self.queue_by_zak.get(z, {}).get("checked")]
        next_num = get_next_svod_num()
        warn_txt = f"\n\n⚠ Среди выбранных есть непроверенные заказы: {len(unchecked)} шт." if unchecked else ""
        if not messagebox.askyesno(
            "Формирование сводной",
            f"Сформировать Сводную № {next_num} для {len(sel)} заказов?\n"
            f"• Заявка изменится с 999 на {next_num}, установится этап [2] Сводная.\n"
            f"• Материалы из BASE3 просуммируются по MATART в CCALC.SVOD.{warn_txt}",
            parent=self,
        ):
            return

        res = None
        try:
            res = create_svodnaya(sel, require_unassigned=True)
        except SvodConflictError as cerr:
            self.refresh_all(select_svod_num=self.current_svod_num)
            if self.on_svod_changed:
                try:
                    self.on_svod_changed()
                except Exception:
                    pass
            if cerr.free_zaknums:
                cont = messagebox.askyesno(
                    "Конфликт: заказы уже изменены",
                    f"{cerr}\n\n"
                    f"Сформировать сводную только для оставшихся свободных заказов ({len(cerr.free_zaknums)} шт.)?",
                    parent=self,
                )
                if not cont:
                    return
                try:
                    res = create_svodnaya(cerr.free_zaknums, require_unassigned=True)
                except Exception as e2:
                    messagebox.showerror("Ошибка формирования сводной", str(e2), parent=self)
                    return
            else:
                messagebox.showwarning(
                    "Конфликт: заказы уже распределены",
                    f"{cerr}\n\nСписок очереди обновлён.",
                    parent=self,
                )
                return
        except Exception as e:
            messagebox.showerror("Ошибка формирования сводной", str(e), parent=self)
            return

        self.refresh_all(select_svod_num=res["svod_num"])
        self.notebook.select(2)
        if self.on_svod_changed:
            try:
                self.on_svod_changed()
            except Exception:
                pass
        messagebox.showinfo(
            "Сводная сформирована",
            f"Сводная № {res['svod_num']} успешно создана.\n"
            f"Заказов: {res['orders_cnt']}\n"
            f"Позиций в CCALC.SVOD: {res['items_cnt']}",
            parent=self,
        )

    def _on_recalc_current_svod(self):
        if self.current_svod_num is None:
            messagebox.showinfo("Сводная", "Сначала выберите сводную в списке.", parent=self)
            return
        try:
            res = recalculate_svodnaya(self.current_svod_num)
        except Exception as e:
            messagebox.showerror("Ошибка пересчёта", str(e), parent=self)
            return
        self.refresh_all(select_svod_num=self.current_svod_num)
        if self.on_svod_changed:
            try:
                self.on_svod_changed()
            except Exception:
                pass
        self.lbl_status.configure(
            text=f"✅ Сводная № {res['svod_num']} пересчитана: {res['orders_cnt']} зак., {res['items_cnt']} поз."
        )

    def _get_selected_orders_in_active_tab(self):
        tab_idx = self.notebook.index(self.notebook.select())
        if tab_idx == 0:
            return list(self.tree_queue.selection())
        if tab_idx == 1:
            return list(self.tree_svod_orders.selection())
        return []

    def _on_mark_zero(self):
        zaks = self._get_selected_orders_in_active_tab()
        if not zaks:
            messagebox.showwarning("Выбор заказов", "Выделите заказы на вкладке «Очередь (999)» или «Состав сводной».", parent=self)
            return
        if not messagebox.askyesno(
            "Перевод в 0 (просчёт / снят)",
            f"Перевести {len(zaks)} заказ(ов) в сводную = 0 (просчёт/снят с работы)?",
            parent=self,
        ):
            return
        try:
            set_orders_zayavka(zaks, CANCELLED_ZAYAVKA, rebuild_affected_svods=True)
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e), parent=self)
            return
        self.refresh_all(select_svod_num=self.current_svod_num)
        if self.on_svod_changed:
            try:
                self.on_svod_changed()
            except Exception:
                pass

    def _on_return_to_999(self):
        zaks = self._get_selected_orders_in_active_tab()
        if not zaks:
            messagebox.showwarning("Выбор заказов", "Выделите заказы на вкладке «Состав сводной».", parent=self)
            return
        if not messagebox.askyesno(
            "Возврат в очередь 999",
            f"Вернуть {len(zaks)} заказ(ов) в очередь нераспределённых (999) и пересчитать сводную?",
            parent=self,
        ):
            return
        try:
            set_orders_zayavka(zaks, UNASSIGNED_ZAYAVKA, rebuild_affected_svods=True)
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e), parent=self)
            return
        self.refresh_all(select_svod_num=self.current_svod_num)
        if self.on_svod_changed:
            try:
                self.on_svod_changed()
            except Exception:
                pass

    def _on_sync_list11(self):
        if self._busy_sync:
            return
        sync_fn = (
            getattr(migration_engine, "sync_list11_from_2010", None)
            or getattr(migration_engine, "sync_list11_from_2010_mdb", None)
            or getattr(migration_engine, "force_update_ship_date_and_zayavka", None)
        )
        if sync_fn is None:
            messagebox.showerror("Ошибка", "В migration_engine.py не найдена функция обновления LIST11.", parent=self)
            return

        self._busy_sync = True
        self.btn_sync_l11.configure(state=tk.DISABLED, text="⏳ Обновление LIST11...")
        self.lbl_status.configure(text="Чтение 2010.mdb [Лист1] → CCALC.LIST11...")

        def _worker():
            try:
                res = sync_fn()
                self.after(0, lambda r=res: self._on_sync_list11_done(r, None))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_sync_list11_done(None, e))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_sync_list11_done(self, res, err):
        self._busy_sync = False
        if not self.winfo_exists():
            return
        self.btn_sync_l11.configure(state=tk.NORMAL, text="📥 Обновить LIST11 (2010.mdb)")
        if err:
            self.lbl_status.configure(text=f"❌ Ошибка обновления LIST11: {err}")
            messagebox.showerror("Ошибка обновления LIST11", str(err), parent=self)
            return
        self.refresh_all(select_svod_num=self.current_svod_num)
        if self.on_svod_changed:
            try:
                self.on_svod_changed()
            except Exception:
                pass
        rows_cnt = res.get("list11_rows", res.get("ship_date", "")) if isinstance(res, dict) else res
        self.lbl_status.configure(text=f"✅ LIST11 обновлён из 2010.mdb (строк: {rows_cnt})")

    def _open_pacet_editor(self):
        self._pacet_dlg = PacetNomEditorDialog(
            self,
            on_changed=lambda: self._load_svod_bundle(self.current_svod_num) if self.current_svod_num else None,
        )

    def _on_go_raskroy(self):
        if not self.current_bundle or not self.current_bundle.get("orders"):
            messagebox.showwarning("Раскрой", "Выберите сводную с заказами.", parent=self)
            return
        if self.on_open_raskroy:
            zaks = [o["zaknum"] for o in self.current_bundle["orders"]]
            self.on_open_raskroy(self.current_svod_num, zaks)

    def _open_preview(self, zaknum, order_info):
        if self._preview_popup is not None:
            try:
                if self._preview_popup.winfo_exists():
                    self._preview_popup.destroy()
            except tk.TclError:
                pass
        self._preview_popup = OrderConstructionsPopup(self, zaknum, order_info=order_info)

    def _on_queue_right_click(self, event):
        iid = self.tree_queue.identify_row(event.y)
        if iid and iid in self.queue_by_zak:
            self._open_preview(iid, self.queue_by_zak[iid])
            return "break"

    def _on_svod_order_right_click(self, event):
        iid = self.tree_svod_orders.identify_row(event.y)
        if iid and self.current_bundle:
            info = next((o for o in self.current_bundle.get("orders", []) if o["zaknum"] == iid), {})
            self._open_preview(iid, info)
            return "break"

    def _get_active_form_key(self):
        tab_idx = self.notebook.index(self.notebook.select())
        return self.TAB_TO_FORM_KEY.get(tab_idx)

    def _on_print_current_tab(self):
        form_key = self._get_active_form_key()
        if not form_key:
            messagebox.showinfo(
                "Печать",
                "Перейдите на одну из 6 вкладок ведомостей (Длинномер, Штучка, Пакетики, М/С, Петли, Штапик).",
                parent=self,
            )
            return
        if not self.current_bundle:
            messagebox.showwarning("Печать", "Сводная не выбрана.", parent=self)
            return
        tmp_pdf = Path(tempfile.gettempdir()) / f"svod_{self.current_svod_num}_{form_key}_{uuid.uuid4().hex[:6]}.pdf"
        try:
            build_svod_form_pdf(self.current_bundle, form_key, str(tmp_pdf))
            ok = print_pdf_file_a4(str(tmp_pdf))
            if ok:
                self.lbl_status.configure(text=f"🖨 Отправлено на печать: Сводная № {self.current_svod_num} ({form_key})")
            else:
                messagebox.showwarning("Печать", f"Не удалось отправить на принтер. PDF сохранён:\n{tmp_pdf}", parent=self)
        except Exception as e:
            messagebox.showerror("Ошибка печати", str(e), parent=self)

    def _on_save_pdf_current_tab(self):
        form_key = self._get_active_form_key()
        if not form_key:
            messagebox.showinfo(
                "Сохранение PDF",
                "Перейдите на одну из 6 вкладок ведомостей (Длинномер, Штучка, Пакетики, М/С, Петли, Штапик).",
                parent=self,
            )
            return
        if not self.current_bundle:
            messagebox.showwarning("Сохранение PDF", "Сводная не выбрана.", parent=self)
            return
        filepath = filedialog.asksaveasfilename(
            parent=self,
            title="Сохранить ведомость в PDF",
            defaultextension=".pdf",
            initialfile=f"Сводная_{self.current_svod_num}_{form_key}.pdf",
            filetypes=[("PDF документы", "*.pdf")],
        )
        if not filepath:
            return
        try:
            build_svod_form_pdf(self.current_bundle, form_key, filepath)
            self.lbl_status.configure(text=f"📄 PDF сохранён: {filepath}")
            messagebox.showinfo("Готово", f"Файл сохранён:\n{filepath}", parent=self)
        except Exception as e:
            messagebox.showerror("Ошибка сохранения PDF", str(e), parent=self)

    def _on_export_excel(self):
        if not self.current_bundle:
            messagebox.showwarning("Экспорт в Excel", "Сводная не выбрана.", parent=self)
            return
        filepath = filedialog.asksaveasfilename(
            parent=self,
            title="Выгрузить сводную в Excel",
            defaultextension=".xlsx",
            initialfile=f"Сводная_{self.current_svod_num}.xlsx",
            filetypes=[("Excel файлы", "*.xlsx")],
        )
        if not filepath:
            return
        try:
            export_svod_to_excel(self.current_bundle, filepath)
            self.lbl_status.configure(text=f"📊 Excel сохранён: {filepath}")
            messagebox.showinfo("Готово", f"Сводная № {self.current_svod_num} выгружена:\n{filepath}", parent=self)
        except Exception as e:
            messagebox.showerror("Ошибка экспорта", str(e), parent=self)
