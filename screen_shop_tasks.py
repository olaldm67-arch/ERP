# -*- coding: utf-8 -*-
"""
Модуль 13: screen_shop_tasks.py (Версия 7.0 — в «Этикетки раскрой» по умолчанию выбран режим «По группам»)
Экран раздела «Задания в цех» (ShopTasksFrame).
Подключены 4 печатные формы в едином левом реестре:
  1. Этикетки раскрой       — термоэтикетки 100×35 (по умолчанию) или бумага A4 (205×36, 8/лист, принтер ПК по умолчанию)
  2. Дистанция (Список)     — книжная A4 (SHPROSS -> Ш, солар->S, энерго->i, L/H Bold, Арфа, сортировка)
  3. Наклейки на СП (12/А4) — 1 столбец × 12 шт/А4 (23.5 мм, Заказ и L/H +30%, сортировка)
  4. Раскрой стекла (А4)    — карты раскроя на A4 + кнопка «📤 На стол ЧПУ» (Optima/Bottero HEX)
"""

import re
import uuid
import tempfile
from pathlib import Path

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from config_db import SRC_DB, DST_DB, ToolTip
import nakl_raskroy as nr
import glass_print_forms as gpf
from glass_db import load_materials, load_saved_glass_raskroi
from glass_cnc_export import GlassCNCExportDialog


PRINT_FORMS = [
    {"id": "hdr_pvh",        "num": "",  "title": "===== Профиль ПВХ ==================", "is_header": True},
    {"id": "labels_raskroy", "num": "1", "title": "Этикетки раскрой",                     "is_header": False},
    {"id": "hdr_sp",         "num": "",  "title": "===== Стеклопакеты ==================", "is_header": True},
    {"id": "sp_distance",    "num": "2", "title": "Дистанция (Список)",                   "is_header": False},
    {"id": "sp_labels",      "num": "3", "title": "Наклейки на СП (12/А4)",               "is_header": False},
    {"id": "sp_cutting",     "num": "4", "title": "Раскрой стекла (А4)",                  "is_header": False},
]

A4_FORMS = {"sp_distance", "sp_labels", "sp_cutting"}


class ShopTasksFrame(ttk.Frame):
    def __init__(self, parent, on_back_to_vybor=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor

        nr.load_layout()

        self.active_form_id = "labels_raskroy"
        self.raskroi_rows_meta = []
        self.raskroi_label_to_num = {}

        self.current_raskroi_num = None
        self.current_zaknums = []

        self.recs = []
        self.geom_cache = {}
        self.current_title_tag = "DEMO"
        self.is_raskroi_source = False

        self._printers_list = nr.list_printers()
        self._system_default_printer = nr.get_default_printer()
        if self._system_default_printer and self._system_default_printer not in self._printers_list:
            self._printers_list = [self._system_default_printer] + self._printers_list

        self._thermo_printer = next(
            (p for p in self._printers_list if nr.DEFAULT_PRINTER.lower() in p.lower()),
            self._printers_list[0] if self._printers_list else "",
        )
        # Для формата A4 по умолчанию используется принтер по умолчанию компьютера
        if self._system_default_printer:
            self._a4_printer = self._system_default_printer
        else:
            self._a4_printer = next(
                (p for p in self._printers_list if nr.DEFAULT_PRINTER.lower() not in p.lower() and "hprt" not in p.lower()),
                self._printers_list[0] if self._printers_list else "",
            )

        self.pdf_doc = None
        self.pdf_path = None
        self._preview_temp_files = []
        self.cur_page = 0
        self._resize_job = None
        self.preview_img = None
        self._init_error = None

        if nr.MISSING_DEPS:
            self._init_error = (
                "Для работы печатных форм не установлены пакеты:\n"
                + ", ".join(nr.MISSING_DEPS)
                + "\n\nУстановите командой:\n"
                + f"pip install {' '.join(nr.MISSING_DEPS)}"
            )
        else:
            try:
                nr.register_fonts()
            except Exception as e:
                self._init_error = f"Ошибка регистрации шрифтов PDF:\n{e}"

        self._build_ui()
        self._sync_toolbar_for_form()
        self.bind("<Destroy>", self._on_destroy)

    def _build_ui(self):
        # 1. Верхняя панель выбора раскроя / заказа
        src_bar = ttk.Frame(self, padding=(8, 6))
        src_bar.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            ttk.Button(src_bar, text="← К Заказам", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(src_bar, text="Заявка №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_raskroi = tk.StringVar(value="Нет")
        self.cmb_raskroi = ttk.Combobox(
            src_bar, textvariable=self.var_raskroi, state="readonly", width=36, font=("Segoe UI", 9)
        )
        self.cmb_raskroi.pack(side=tk.LEFT, padx=(4, 2))
        self.cmb_raskroi.bind("<<ComboboxSelected>>", self.on_raskroi_combo_selected)

        ttk.Button(
            src_bar, text="🔄", width=3,
            command=lambda: self.load_saved_raskrois_list(select_raskroi_num=self.current_raskroi_num, auto_select=False)
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Separator(src_bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=4)

        ttk.Label(src_bar, text="Заказ(ы):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(4, 2))
        self.zak_entry = ttk.Entry(src_bar, width=22, font=("Segoe UI", 9, "bold"))
        self.zak_entry.pack(side=tk.LEFT, padx=2)
        self.zak_entry.bind("<Return>", lambda _e: self.load_from_entry())
        self.zak_entry.bind("<Control-KeyPress>", self._on_entry_ctrl_key)

        self.entry_menu = tk.Menu(self, tearoff=0)
        self.entry_menu.add_command(label="Копировать", command=self.copy_to_clipboard)
        self.entry_menu.add_command(label="Вставить и загрузить", command=self.paste_from_clipboard)
        self.zak_entry.bind("<Button-3>", lambda e: self.entry_menu.tk_popup(e.x_root, e.y_root))

        ttk.Button(src_bar, text="🔍", width=3, command=self.load_from_entry).pack(side=tk.LEFT, padx=1)
        ttk.Button(src_bar, text="📋 Вставить", command=self.paste_from_clipboard).pack(side=tk.LEFT, padx=2)
        ttk.Button(
            src_bar, text="📂 Заказы БД",
            command=lambda: nr.OrderPickerWindow(self, self.select_zak)
        ).pack(side=tk.LEFT, padx=2)

        ttk.Separator(src_bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        self.pvh_order_frame = ttk.Frame(src_bar)
        self.pvh_order_frame.pack(side=tk.LEFT)
        self.var_order_mode = tk.StringVar(value="GROUPS")
        ttk.Radiobutton(
            self.pvh_order_frame, text="По раскрою", variable=self.var_order_mode,
            value="RASKROI", command=lambda: self.rebuild_preview(reset_page=True)
        ).pack(side=tk.LEFT, padx=2)
        ttk.Radiobutton(
            self.pvh_order_frame, text="По группам", variable=self.var_order_mode,
            value="GROUPS", command=lambda: self.rebuild_preview(reset_page=True)
        ).pack(side=tk.LEFT, padx=2)

        # 2. Основная двухпанельная область
        main_pane = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        main_pane.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=6, pady=(2, 4))

        left_frame = ttk.Frame(main_pane, relief=tk.SUNKEN, borderwidth=1)
        main_pane.add(left_frame, weight=1)

        self.tree_forms = ttk.Treeview(left_frame, columns=("num", "title"), show="headings", selectmode="browse")
        self.tree_forms.heading("num", text="№")
        self.tree_forms.heading("title", text="Печатная форма")
        self.tree_forms.column("num", width=38, minwidth=34, anchor=tk.CENTER, stretch=False)
        self.tree_forms.column("title", width=270, minwidth=180, anchor=tk.W, stretch=True)

        sb_forms = ttk.Scrollbar(left_frame, orient=tk.VERTICAL, command=self.tree_forms.yview)
        self.tree_forms.configure(yscrollcommand=sb_forms.set)
        self.tree_forms.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_forms.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree_forms.tag_configure("hdr", background="#f1f5f9", foreground="#334155", font=("Segoe UI", 9, "bold"))
        self.tree_forms.tag_configure("item", background="#ffffff", foreground="#0f172a", font=("Segoe UI", 9))

        for item in PRINT_FORMS:
            tag = "hdr" if item["is_header"] else "item"
            self.tree_forms.insert("", tk.END, iid=item["id"], values=(item["num"], item["title"]), tags=(tag,))

        self.tree_forms.selection_set("labels_raskroy")
        self.tree_forms.bind("<<TreeviewSelect>>", self.on_form_selected)

        self.right_frame = ttk.Frame(main_pane)
        main_pane.add(self.right_frame, weight=4)

        # Панель инструментов печати и навигации
        toolbar = tk.Frame(self.right_frame, bg="#f1f5f9", relief=tk.GROOVE, borderwidth=1, padx=6, pady=4)
        toolbar.pack(side=tk.TOP, fill=tk.X)

        self.var_cur_page = tk.StringVar(value="0")
        self.ent_cur_page = tk.Entry(
            toolbar, textvariable=self.var_cur_page, width=4, justify=tk.CENTER,
            font=("Segoe UI", 11, "bold"), bg="#ffffff", fg="#0f172a", relief=tk.SOLID, borderwidth=1
        )
        self.ent_cur_page.pack(side=tk.LEFT, padx=(2, 4), ipady=3)
        self.ent_cur_page.bind("<Return>", self._on_jump_page)

        self.lbl_total_pages = tk.Label(
            toolbar, text="0", width=4, anchor=tk.CENTER,
            font=("Segoe UI", 11, "bold"), bg="#ffffff", fg="#475569", relief=tk.SOLID, borderwidth=1
        )
        self.lbl_total_pages.pack(side=tk.LEFT, padx=(0, 8), ipady=3)

        self.btn_prev = tk.Button(
            toolbar, text="⬅", width=3, bg="#16a34a", fg="#ffffff",
            activebackground="#15803d", activeforeground="#ffffff",
            font=("Segoe UI", 11, "bold"), relief=tk.RAISED, bd=1, cursor="hand2",
            command=lambda: self.show_page(self.cur_page - 1)
        )
        self.btn_prev.pack(side=tk.LEFT, padx=2)

        self.btn_next = tk.Button(
            toolbar, text="➡", width=3, bg="#16a34a", fg="#ffffff",
            activebackground="#15803d", activeforeground="#ffffff",
            font=("Segoe UI", 11, "bold"), relief=tk.RAISED, bd=1, cursor="hand2",
            command=lambda: self.show_page(self.cur_page + 1)
        )
        self.btn_next.pack(side=tk.LEFT, padx=(2, 8))

        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=4)

        self.btn_layout = tk.Button(
            toolbar, text="⚙ Макет", bg="#ffffff", fg="#0f172a",
            font=("Segoe UI", 9, "bold"), relief=tk.RAISED, bd=1, padx=8, pady=3, cursor="hand2",
            command=self.open_layout_editor
        )
        self.btn_layout.pack(side=tk.LEFT, padx=3)

        self.btn_print_rev = tk.Button(
            toolbar, text="🖨 Печать (обр.)", bg="#2563eb", fg="#ffffff",
            activebackground="#1d4ed8", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.RAISED, bd=1, padx=9, pady=3, cursor="hand2",
            command=lambda: self.print_pages(reverse=True)
        )
        self.btn_print_rev.pack(side=tk.LEFT, padx=3)

        self.btn_print_cur = tk.Button(
            toolbar, text="🖨 Тек. стр.", bg="#ffffff", fg="#0f172a",
            font=("Segoe UI", 9), relief=tk.RAISED, bd=1, padx=7, pady=3, cursor="hand2",
            command=lambda: self.print_pages(single=True)
        )
        self.btn_print_cur.pack(side=tk.LEFT, padx=2)

        self.btn_print_fwd = tk.Button(
            toolbar, text="🖨 Прямой", bg="#ffffff", fg="#0f172a",
            font=("Segoe UI", 9), relief=tk.RAISED, bd=1, padx=7, pady=3, cursor="hand2",
            command=lambda: self.print_pages(reverse=False)
        )
        self.btn_print_fwd.pack(side=tk.LEFT, padx=2)

        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=5)

        self.btn_save_pdf = tk.Button(
            toolbar, text="💾 PDF", bg="#ffffff", fg="#0f172a",
            font=("Segoe UI", 9, "bold"), relief=tk.RAISED, bd=1, padx=8, pady=3, cursor="hand2",
            command=self.save_pdf
        )
        self.btn_save_pdf.pack(side=tk.LEFT, padx=2)

        self.btn_word = tk.Button(
            toolbar, text="W", width=3, state=tk.DISABLED,
            bg="#e2e8f0", fg="#64748b", font=("Segoe UI", 9, "bold"), relief=tk.RAISED, bd=1, pady=3
        )
        self.btn_word.pack(side=tk.LEFT, padx=2)

        self.btn_excel = tk.Button(
            toolbar, text="X", width=3, state=tk.DISABLED,
            bg="#e2e8f0", fg="#64748b", font=("Segoe UI", 9, "bold"), relief=tk.RAISED, bd=1, pady=3
        )
        self.btn_excel.pack(side=tk.LEFT, padx=2)

        self.printer_var = tk.StringVar(value=self._thermo_printer)
        self.cmb_printer = ttk.Combobox(
            toolbar, textvariable=self.printer_var, values=self._printers_list, width=22, state="readonly"
        )
        self.cmb_printer.pack(side=tk.RIGHT, padx=(4, 2))
        self.cmb_printer.bind("<<ComboboxSelected>>", self._on_printer_changed)
        tk.Label(toolbar, text="Принтер:", bg="#f1f5f9", fg="#334155", font=("Segoe UI", 9)).pack(side=tk.RIGHT)

        self._bind_tooltip(self.btn_prev, "Предыдущая страница")
        self._bind_tooltip(self.btn_next, "Следующая страница")
        self._bind_tooltip(self.btn_layout, "Редактор макета этикетки ПВХ (label_layout.json)")
        self._bind_tooltip(self.btn_print_rev, "Печать всех страниц в обратном порядке")
        self._bind_tooltip(self.btn_print_cur, "Печать только текущей отображаемой страницы")
        self._bind_tooltip(self.btn_print_fwd, "Печать всех страниц в прямом порядке")
        self._bind_tooltip(self.btn_save_pdf, "Сохранить печатную форму в файл PDF")

        # --- Контекстная полоса опций для формы 1 («Этикетки раскрой»: Термо 100×35 / Бумага A4) ---
        self.pvh_labels_bar = ttk.Frame(self.right_frame, padding=(6, 4))
        ttk.Label(self.pvh_labels_bar, text="Формат этикеток:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 6))
        self.var_label_format = tk.StringVar(value="THERMO")
        ttk.Radiobutton(
            self.pvh_labels_bar,
            text="Термопринтер (100×35 мм)",
            variable=self.var_label_format,
            value="THERMO",
            command=self._on_label_format_changed,
        ).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(
            self.pvh_labels_bar,
            text="Бумага A4 (205×36 мм, 8 шт/лист)",
            variable=self.var_label_format,
            value="A4",
            command=self._on_label_format_changed,
        ).pack(side=tk.LEFT, padx=6)

        self.lbl_pvh_fmt_hint = ttk.Label(
            self.pvh_labels_bar, text="", font=("Segoe UI", 8, "italic"), foreground="#475569"
        )
        self.lbl_pvh_fmt_hint.pack(side=tk.RIGHT, padx=4)

        # --- Контекстная полоса опций для формы 2 («Дистанция») ---
        self.sp_dist_bar = ttk.Frame(self.right_frame, padding=(6, 4))
        ttk.Label(self.sp_dist_bar, text="Сортировка:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.var_dist_sort = tk.StringVar(value="По заказу")
        cmb_ds = ttk.Combobox(
            self.sp_dist_bar, textvariable=self.var_dist_sort, state="readonly", width=16,
            values=("По заказу", "По Арфе"),
        )
        cmb_ds.pack(side=tk.LEFT, padx=3)
        cmb_ds.bind("<<ComboboxSelected>>", lambda _e: self.rebuild_preview(reset_page=True))

        # --- Контекстная полоса опций для формы 3 («Наклейки на СП») ---
        self.sp_labels_bar = ttk.Frame(self.right_frame, padding=(6, 4))
        ttk.Label(
            self.sp_labels_bar, text="1 столбец × 12 шт/А4 (23.5 мм)",
            font=("Segoe UI", 9, "bold"), foreground="#334155",
        ).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(self.sp_labels_bar, text="Сортировка:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(2, 3))
        self.var_lbl_sort = tk.StringVar(value="По заказу")
        cmb_ls = ttk.Combobox(
            self.sp_labels_bar, textvariable=self.var_lbl_sort, state="readonly", width=13,
            values=("По заказу", "По Арфе"),
        )
        cmb_ls.pack(side=tk.LEFT, padx=3)
        cmb_ls.bind("<<ComboboxSelected>>", lambda _e: self.rebuild_preview(reset_page=True))

        ttk.Label(self.sp_labels_bar, text="Справа:").pack(side=tk.LEFT, padx=(8, 3))
        self.var_sp_badge = tk.StringVar(value="Кол-во (KOLVO)")
        cmb_spb = ttk.Combobox(
            self.sp_labels_bar, textvariable=self.var_sp_badge, state="readonly", width=16,
            values=("Кол-во (KOLVO)", "МАШИНА (Отливы)", "Арфа"),
        )
        cmb_spb.pack(side=tk.LEFT, padx=3)
        cmb_spb.bind("<<ComboboxSelected>>", lambda _e: self.rebuild_preview(reset_page=True))

        self.var_sp_expand = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            self.sp_labels_bar, text="Размножить по кол-ву (1 наклейка = 1 СП)",
            variable=self.var_sp_expand, command=lambda: self.rebuild_preview(reset_page=True),
        ).pack(side=tk.LEFT, padx=8)

        # --- Контекстная полоса опций для формы 4 («Раскрой стекла» + кнопка «На стол ЧПУ») ---
        self.sp_cut_bar = ttk.Frame(self.right_frame, padding=(6, 4))
        ttk.Label(self.sp_cut_bar, text="Фильтр материала:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.var_cut_mat = tk.StringVar(value="Все материалы")
        self.cmb_cut_mat = ttk.Combobox(
            self.sp_cut_bar, textvariable=self.var_cut_mat, state="readonly", width=26,
            values=("Все материалы",),
        )
        self.cmb_cut_mat.pack(side=tk.LEFT, padx=3)
        self.cmb_cut_mat.bind("<<ComboboxSelected>>", lambda _e: self.rebuild_preview(reset_page=True))

        self.btn_cnc_export = tk.Button(
            self.sp_cut_bar, text="📤 На стол ЧПУ", bg="#0f766e", fg="#ffffff",
            activebackground="#115e59", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.RAISED, bd=1, padx=10, pady=2, cursor="hand2",
            command=self.open_glass_cnc_export,
        )
        self.btn_cnc_export.pack(side=tk.RIGHT, padx=4)
        self._bind_tooltip(self.btn_cnc_export, "Выгрузить сохраненный раскрой стекла в формате стола ЧПУ (Optima/Bottero HEX)")

        # Область предпросмотра PDF
        self.preview_wrap = tk.Frame(self.right_frame, bg="#e2e8f0", relief=tk.SUNKEN, borderwidth=1)
        self.preview_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(4, 0))

        self.image_label = tk.Label(
            self.preview_wrap, bg="#e2e8f0", fg="#334155", font=("Segoe UI", 10, "bold"),
            text=self._init_error or "Выберите Заявку № или заказ для предпросмотра печатной формы",
            justify=tk.CENTER,
        )
        self.image_label.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)
        self.image_label.bind("<Configure>", self._on_resize)
        self.image_label.bind("<MouseWheel>", self._on_mousewheel)
        self.image_label.bind("<Button-4>", lambda _e: self.show_page(self.cur_page - 1))
        self.image_label.bind("<Button-5>", lambda _e: self.show_page(self.cur_page + 1))

        self.lbl_status = ttk.Label(
            self, text=f"Форма: Этикетки раскрой ({nr.VERSION})",
            font=("Segoe UI", 9, "bold"), foreground="#1d4ed8", padding=(8, 4),
        )
        self.lbl_status.pack(side=tk.BOTTOM, fill=tk.X)

    def _bind_tooltip(self, widget, text):
        tip = ToolTip(widget)
        widget.bind("<Enter>", lambda e: tip.show_at(text, e.x_root, e.y_root))
        widget.bind("<Leave>", lambda _e: tip.hide())

    def _is_a4_active(self) -> bool:
        if self.active_form_id in A4_FORMS:
            return True
        return self.active_form_id == "labels_raskroy" and self.var_label_format.get() == "A4"

    def _on_label_format_changed(self):
        # При выборе A4 всегда подставляем принтер по умолчанию компьютера (если пользователь не сменил его позже вручную)
        if self.var_label_format.get() == "A4":
            sys_def = nr.get_default_printer()
            if sys_def:
                self._system_default_printer = sys_def
                if sys_def not in self._printers_list:
                    self._printers_list = [sys_def] + self._printers_list
                    self.cmb_printer.configure(values=self._printers_list)
                self._a4_printer = sys_def
        self._sync_toolbar_for_form()
        self.rebuild_preview(reset_page=True)

    def _on_printer_changed(self, _event=None):
        chosen = self.printer_var.get().strip()
        if self._is_a4_active():
            self._a4_printer = chosen
        else:
            self._thermo_printer = chosen

    def _sync_toolbar_for_form(self):
        self.pvh_labels_bar.pack_forget()
        self.sp_dist_bar.pack_forget()
        self.sp_labels_bar.pack_forget()
        self.sp_cut_bar.pack_forget()

        is_pvh_labels = (self.active_form_id == "labels_raskroy")
        is_a4 = self._is_a4_active()

        if is_pvh_labels:
            self.pvh_order_frame.pack(side=tk.LEFT)
            self.pvh_labels_bar.pack(side=tk.TOP, fill=tk.X, before=self.preview_wrap)
            if is_a4:
                def_lbl = self._a4_printer or "принтер по умолчанию ПК"
                self.lbl_pvh_fmt_hint.configure(text=f"Печать A4 → {def_lbl}")
            else:
                self.lbl_pvh_fmt_hint.configure(text=f"Термопечать 100×35 → {self._thermo_printer or nr.DEFAULT_PRINTER}")
        else:
            self.pvh_order_frame.pack_forget()

        if is_a4:
            self.btn_layout.configure(state=tk.DISABLED)
            self.btn_print_fwd.configure(
                text="🖨 Печать A4", bg="#2563eb", fg="#ffffff",
                activebackground="#1d4ed8", activeforeground="#ffffff", font=("Segoe UI", 9, "bold"),
            )
            self.btn_print_rev.configure(
                text="🖨 Обратный", bg="#ffffff", fg="#0f172a",
                activebackground="#e2e8f0", activeforeground="#0f172a", font=("Segoe UI", 9),
            )
            if self._a4_printer:
                self.printer_var.set(self._a4_printer)

            if self.active_form_id == "sp_distance":
                self.sp_dist_bar.pack(side=tk.TOP, fill=tk.X, before=self.preview_wrap)
            elif self.active_form_id == "sp_labels":
                self.sp_labels_bar.pack(side=tk.TOP, fill=tk.X, before=self.preview_wrap)
            elif self.active_form_id == "sp_cutting":
                self._refresh_cut_materials_combo()
                self.sp_cut_bar.pack(side=tk.TOP, fill=tk.X, before=self.preview_wrap)
        else:
            self.btn_layout.configure(state=tk.NORMAL)
            self.btn_print_rev.configure(
                text="🖨 Печать (обр.)", bg="#2563eb", fg="#ffffff",
                activebackground="#1d4ed8", activeforeground="#ffffff", font=("Segoe UI", 9, "bold"),
            )
            self.btn_print_fwd.configure(
                text="🖨 Прямой", bg="#ffffff", fg="#0f172a",
                activebackground="#e2e8f0", activeforeground="#0f172a", font=("Segoe UI", 9),
            )
            if self._thermo_printer:
                self.printer_var.set(self._thermo_printer)

    def _refresh_cut_materials_combo(self):
        mats = ["Все материалы"]
        if self.current_raskroi_num is not None:
            try:
                mats += gpf.fetch_saved_glass_materials_for_raskroi(self.current_raskroi_num)
            except Exception:
                pass
        self.cmb_cut_mat.configure(values=mats)
        if self.var_cut_mat.get() not in mats:
            self.var_cut_mat.set("Все материалы")

    def open_glass_cnc_export(self):
        """Открывает окно выгрузки раскроя стекла на стол ЧПУ (перенесено в Задания в цех -> Раскрой стекла)."""
        if self.current_raskroi_num is None:
            messagebox.showwarning(
                "Нет раскроя",
                "Выберите Заявку № в верхнем списке.",
                parent=self,
            )
            return
        try:
            loaded = load_saved_glass_raskroi(str(self.current_raskroi_num))
            materials = load_materials()
        except Exception as exc:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить раскрой стекла:\n{exc}", parent=self)
            return

        if loaded is None or not loaded.active_result_by_batch:
            messagebox.showwarning(
                "Нет сохраненного раскроя стекла",
                f"Для Заявки № {self.current_raskroi_num} раскрой стекла еще не сохранен.\n"
                "Выполните и нажмите «💾 Сохранить раскрой» в разделе «Раскрой стекла».",
                parent=self,
            )
            return

        sandwich_codes = {code for code, mp in materials.items() if mp.is_sandwich}
        dlg = GlassCNCExportDialog(
            parent=self,
            raskroi_num=str(self.current_raskroi_num),
            active_result_by_batch=loaded.active_result_by_batch,
            base_code_by_batch=loaded.base_code_by_batch,
            sandwich_codes=sandwich_codes,
        )
        self.wait_window(dlg)

    # ================== СОБЫТИЯ И ЗАГРУЗКА ДАННЫХ ==================
    def on_activate(self, selected_zaknums=None, select_raskroi_num=None):
        if self._init_error:
            self.lbl_status.configure(text="⚠ Модуль печатных форм не готов (проверьте зависимости)", foreground="#b91c1c")
            return
        self.load_saved_raskrois_list(
            select_raskroi_num=select_raskroi_num,
            auto_select=False,
        )
        if select_raskroi_num is None and selected_zaknums:
            self.var_raskroi.set("Нет")
            self.current_raskroi_num = None
            self.zak_entry.delete(0, tk.END)
            self.zak_entry.insert(0, ", ".join(selected_zaknums))
            self.load_orders(selected_zaknums)

    def on_form_selected(self, _event=None):
        sel = self.tree_forms.selection()
        if not sel:
            return
        form_id = sel[0]
        form_cfg = next((f for f in PRINT_FORMS if f["id"] == form_id), None)
        if not form_cfg or form_cfg["is_header"]:
            if self.tree_forms.exists(self.active_form_id):
                self.tree_forms.selection_set(self.active_form_id)
            return
        self.active_form_id = form_id
        self._sync_toolbar_for_form()
        self.rebuild_preview(reset_page=True)

    def load_saved_raskrois_list(self, select_raskroi_num=None, auto_select=False):
        self.raskroi_rows_meta, self.raskroi_label_to_num = [], {"Нет": None}
        try:
            self.raskroi_rows_meta = nr.fetch_zayavki_summary()
        except Exception as e:
            self.lbl_status.configure(text=f"Ошибка чтения заявок из {SRC_DB}: {e}", foreground="#b91c1c")
            return

        labels = ["Нет"]
        target_label = "Нет"
        sel_str = str(select_raskroi_num).strip() if select_raskroi_num is not None else ""
        for r in self.raskroi_rows_meta:
            znum = int(r["zayavka_num"])
            zaks = str(r.get("zaks") or "")
            if len(zaks) > 22:
                zaks = zaks[:21] + "…"
            marks = ("✓П " if r.get("has_raskroi") else "") + ("✓С " if r.get("has_glass") else "")
            lbl = f"№ {znum} | {marks}{r.get('orders_cnt', 0)} зак. | {zaks}"
            labels.append(lbl)
            self.raskroi_label_to_num[lbl] = znum
            if sel_str and sel_str == str(znum):
                target_label = lbl

        self.cmb_raskroi.configure(values=labels)
        if target_label == "Нет" and auto_select and len(labels) > 1:
            target_label = labels[1]
        self.var_raskroi.set(target_label)
        self.on_raskroi_combo_selected()

    def on_raskroi_combo_selected(self, _event=None):
        znum = self.raskroi_label_to_num.get(self.var_raskroi.get())
        if znum is None:
            self.current_raskroi_num = None
            self.current_zaknums = []
            self.recs = []
            self.geom_cache = {}
            self.is_raskroi_source = False
            self.current_title_tag = "DEMO"
            self.zak_entry.delete(0, tk.END)
            if self.active_form_id == "sp_cutting":
                self._refresh_cut_materials_combo()
            self._clear_preview("Выберите Заявку № в списке выше или введите номер заказа.")
            self.lbl_status.configure(text="Заявка №: Нет — выберите заявку или заказ", foreground="#475569")
            return

        meta = next((r for r in self.raskroi_rows_meta if int(r["zayavka_num"]) == znum), {})
        zaks_list = list(meta.get("zaknums") or [])
        zaks_str = ", ".join(zaks_list)
        self.zak_entry.delete(0, tk.END)
        self.zak_entry.insert(0, zaks_str)
        self.current_raskroi_num = znum
        self.current_zaknums = zaks_list
        if self.active_form_id == "sp_cutting":
            self._refresh_cut_materials_combo()
        self.load_raskroi(znum)

    def _on_entry_ctrl_key(self, event):
        ks, kc = event.keysym.lower(), event.keycode
        if ks in ("v", "cyrillic_em") or (ks == "??" and kc == 86):
            self.paste_from_clipboard()
            return "break"
        if ks in ("c", "cyrillic_es") or (ks == "??" and kc == 67):
            self.copy_to_clipboard()
            return "break"

    def paste_from_clipboard(self):
        try:
            text = self.clipboard_get().strip()
        except tk.TclError:
            return
        if text:
            self.select_zak(text.splitlines()[0].strip())

    def copy_to_clipboard(self):
        zak = self.zak_entry.get().strip()
        if zak:
            self.clipboard_clear()
            self.clipboard_append(zak)
            self.lbl_status.configure(text=f"Скопировано в буфер: {zak}", foreground="#15803d")

    def select_zak(self, zak):
        self.var_raskroi.set("Нет")
        self.current_raskroi_num = None
        self.zak_entry.delete(0, tk.END)
        self.zak_entry.insert(0, zak)
        self.zak_entry.focus_set()
        self.load_from_entry()

    def load_from_entry(self):
        raw = self.zak_entry.get().strip()
        if not raw:
            return
        self.var_raskroi.set("Нет")
        self.current_raskroi_num = None
        z_list = [z.strip() for z in re.split(r"[,;\s]+", raw) if z.strip()]
        self.current_zaknums = z_list
        self.load_orders(z_list)

    def load_raskroi(self, raskroi_num):
        if self._init_error:
            return
        self.current_raskroi_num = int(raskroi_num)
        self.is_raskroi_source = True
        self.current_title_tag = f"ZAYAVKA_{int(raskroi_num):04d}"

        if self.active_form_id == "labels_raskroy":
            try:
                self.recs = nr.fetch_parts_by_raskroi(raskroi_num)
                if not self.recs and self.current_zaknums:
                    self.is_raskroi_source = False
                    self.recs = nr.fetch_parts(self.current_zaknums)
            except Exception as e:
                messagebox.showerror("Ошибка БД", f"Не удалось загрузить заявку № {raskroi_num}:\n{e}")
                return
            if not self.recs:
                self.geom_cache = {}
                self.lbl_status.configure(text=f"По заявке № {raskroi_num} нет деталей для этикеток", foreground="#b45309")
                self._clear_preview("Нет деталей по выбранной заявке")
                return
            self.geom_cache = nr.fetch_geometries_for_parts(self.recs)
        else:
            self.recs = []
            self.geom_cache = {}

        self.rebuild_preview(reset_page=True)

    def load_orders(self, zaknums):
        if self._init_error:
            return
        self.current_zaknums = list(zaknums)
        self.is_raskroi_source = False
        self.current_title_tag = zaknums[0] if len(zaknums) == 1 else f"ORDERS_{len(zaknums)}"

        if self.active_form_id == "labels_raskroy":
            try:
                self.recs = nr.fetch_parts(zaknums)
            except Exception as e:
                messagebox.showerror("Ошибка БД", f"Не удалось загрузить детали из {DST_DB}.CCALC:\n{e}")
                return
            if not self.recs:
                self.geom_cache = {}
                messagebox.showinfo("Нет данных", f"Деталей по заказу(ам) {', '.join(zaknums)} в {DST_DB}.CCALC не найдено.")
                self._clear_preview("По выбранному заказу деталей не найдено")
                return
            self.geom_cache = nr.fetch_geometries_for_parts(self.recs)
        else:
            self.recs = []
            self.geom_cache = {}

        self.rebuild_preview(reset_page=True)

    # ================== ПРЕДПРОСМОТР, НАВИГАЦИЯ И ПЕЧАТЬ ==================
    def open_layout_editor(self):
        if self._init_error:
            messagebox.showerror("Ошибка", self._init_error)
            return
        nr.LayoutEditorWindow(self, lambda: self.rebuild_preview(reset_page=False))

    def _clear_preview(self, message):
        if self.pdf_doc:
            try:
                self.pdf_doc.close()
            except Exception:
                pass
            self.pdf_doc = None
        self.pdf_path = None
        self.preview_img = None
        self.cur_page = 0
        self.var_cur_page.set("0")
        self.lbl_total_pages.configure(text="0")
        self.image_label.configure(image="", text=message)

    def _open_generated_pdf(self, tmp_path: Path, reset_page: bool):
        self._cleanup_old_previews()
        self.pdf_path = tmp_path
        self._preview_temp_files.append(tmp_path)
        if self.pdf_doc:
            try:
                self.pdf_doc.close()
            except Exception:
                pass
        self.pdf_doc = nr.pdfium.PdfDocument(str(tmp_path))
        self.show_page(0 if reset_page else self.cur_page)

    def rebuild_preview(self, reset_page=False):
        if self._init_error:
            return

        if self.active_form_id in A4_FORMS:
            self._rebuild_glass_form_preview(reset_page=reset_page)
            return

        if not self.recs:
            if self.current_raskroi_num is not None:
                try:
                    self.recs = nr.fetch_parts_by_raskroi(self.current_raskroi_num)
                    if not self.recs and self.current_zaknums:
                        self.is_raskroi_source = False
                        self.recs = nr.fetch_parts(self.current_zaknums)
                    if self.recs:
                        self.geom_cache = nr.fetch_geometries_for_parts(self.recs)
                except Exception as e:
                    self._clear_preview(f"Ошибка загрузки заявки № {self.current_raskroi_num}:\n{e}")
                    return
            elif self.current_zaknums:
                try:
                    self.recs = nr.fetch_parts(self.current_zaknums)
                    if self.recs:
                        self.geom_cache = nr.fetch_geometries_for_parts(self.recs)
                except Exception as e:
                    self._clear_preview(f"Ошибка загрузки заказов:\n{e}")
                    return

        if self.recs:
            recs, g_cache = self.recs, self.geom_cache
        else:
            recs = [{
                'ZAKNUM': 'DEMO-123', 'KONID': 1, 'OBJID': 3, 'GRI': 's', 'ORIENT': 'Л',
                'RUCHKA': 1, 'DETAL': '1234567890', 'MATNAME': 'Створка ДЕЛАЙТ',
                'MATCOLOR': '#Белый (в массе)', 'LENGTH': 1378, 'ANGLE_L': 45, 'ANGLE_R': 45,
                'FRN_NAME': 'Поворотно-откидной запор Roto NT', 'FRN_TYPENAME': 'ПО',
                'FRN_NAPRNAME': 'Пр', 'SEAL_COLOR': 'Черный (EPDM)', 'STAP_NAME': '* Штапик 40мм ГРАЦИО',
                'PRIMPROIZV': 'Демо-образец для настройки макета', 'SHIP_CAR': '15.12 М:3'
            }]
            g_cache = {('DEMO-123', 1): nr._get_demo_geometry()}

        keep_raskroi_order = self.is_raskroi_source and (self.var_order_mode.get() == "RASKROI")
        label_fmt = self.var_label_format.get()
        safe_tag = re.sub(r"[^A-Za-zА-Яа-я0-9_-]", "_", self.current_title_tag)[:30]

        pdf_bytes = nr.build_pdf_bytes(
            self.current_title_tag,
            recs,
            keep_raskroi_order=keep_raskroi_order,
            geom_cache=g_cache,
            page_format=label_fmt,
        ).getvalue()

        fmt_tag = "A4" if label_fmt == "A4" else "thermo"
        tmp = Path(tempfile.gettempdir()) / f"labels_{fmt_tag}_{safe_tag}_{uuid.uuid4().hex[:6]}.pdf"
        tmp.write_bytes(pdf_bytes)
        self._open_generated_pdf(tmp, reset_page=reset_page)

        mode_lbl = "по раскрою" if keep_raskroi_order else "по группам"
        fmt_lbl = "A4 (205×36, 8/лист)" if label_fmt == "A4" else "Термо 100×35"
        demo_note = " [ДЕМО]" if not self.recs else ""
        self.lbl_status.configure(
            text=f"Этикетки раскрой [{fmt_lbl}] — {self.current_title_tag}{demo_note} | "
                 f"Деталей: {len(recs)} | Стр.: {len(self.pdf_doc)} ({mode_lbl})",
            foreground="#15803d" if self.recs else "#b45309",
        )

    def _rebuild_glass_form_preview(self, reset_page=True):
        rnum = self.current_raskroi_num
        zaks = self.current_zaknums

        if self.active_form_id == "sp_cutting" and rnum is None:
            self._clear_preview(
                "Для печати карт раскроя стекла выберите Заявку № в верхнем списке."
            )
            self.lbl_status.configure(text="Раскрой стекла: выберите Заявку №", foreground="#b45309")
            return

        if rnum is None and not zaks:
            self._clear_preview("Выберите Заявку № в списке выше или введите номер заказа.")
            self.lbl_status.configure(text="Заявка №: Нет — выберите заявку или заказ", foreground="#475569")
            return

        safe_tag = re.sub(r"[^A-Za-zА-Яа-я0-9_-]", "_", self.current_title_tag)[:30]
        tmp = Path(tempfile.gettempdir()) / f"{self.active_form_id}_{safe_tag}_{uuid.uuid4().hex[:6]}.pdf"

        try:
            if self.active_form_id == "sp_distance":
                s_key = "harp" if "Арфе" in self.var_dist_sort.get() else "order"
                pages, rows_cnt, tot_qty, tot_area = gpf.generate_distance_pdf(
                    tmp, raskroi_num=rnum, zaknums=zaks if zaks else None, sort_by=s_key
                )
                status_txt = (
                    f"Дистанция — Заявка №{rnum or '—'} ({self.var_dist_sort.get()}) | "
                    f"Строк СП: {rows_cnt} | Всего СП: {tot_qty} шт. ({tot_area:.2f} м²) | Стр. A4: {pages}"
                )
            elif self.active_form_id == "sp_labels":
                s_key = "harp" if "Арфе" in self.var_lbl_sort.get() else "order"
                b_raw = self.var_sp_badge.get()
                b_key = "machine" if "МАШИНА" in b_raw else ("harp" if "Арфа" in b_raw else "kolvo")
                pages, lbl_cnt = gpf.generate_sp_labels_pdf(
                    tmp,
                    raskroi_num=rnum,
                    zaknums=zaks if zaks else None,
                    right_badge=b_key,
                    expand_by_kolvo=self.var_sp_expand.get(),
                    sort_by=s_key,
                )
                status_txt = (
                    f"Наклейки на СП (12/А4, 23.5 мм) — Заявка №{rnum or '—'} ({self.var_lbl_sort.get()}) | "
                    f"Наклеек: {lbl_cnt} шт. | Стр. A4: {pages}"
                )
            else:  # sp_cutting
                mat_f = self.var_cut_mat.get().strip()
                pages, panes_cnt = gpf.generate_glass_cutting_pdf(
                    tmp, raskroi_num=rnum, material_filter=mat_f
                )
                status_txt = (
                    f"Раскрой стекла (А4) — Заявка №{rnum} | "
                    f"Листов A4: {pages} | Стекол: {panes_cnt} шт. ({mat_f})"
                )
        except Exception as e:
            self._clear_preview(str(e))
            self.lbl_status.configure(text=f"⚠ {e}", foreground="#b45309")
            return

        self._open_generated_pdf(tmp, reset_page=reset_page)
        self.lbl_status.configure(text=status_txt, foreground="#15803d")

    def show_page(self, idx):
        if not self.pdf_doc or len(self.pdf_doc) == 0:
            self.var_cur_page.set("0")
            self.lbl_total_pages.configure(text="0")
            return

        total = len(self.pdf_doc)
        self.cur_page = max(0, min(int(idx), total - 1))
        self.var_cur_page.set(str(self.cur_page + 1))
        self.lbl_total_pages.configure(text=str(total))

        render_scale = 2.0 if self._is_a4_active() else 3.0
        pil = self.pdf_doc[self.cur_page].render(scale=render_scale).to_pil()
        w, h = self.image_label.winfo_width(), self.image_label.winfo_height()
        if w > 120 and h > 120:
            pil.thumbnail((w - 16, h - 16), nr.Image.LANCZOS)
        self.preview_img = nr.ImageTk.PhotoImage(pil)
        self.image_label.configure(image=self.preview_img, text="")

    def _on_jump_page(self, _event=None):
        if not self.pdf_doc:
            return
        try:
            p_num = int(self.var_cur_page.get().strip())
        except ValueError:
            self.var_cur_page.set(str(self.cur_page + 1))
            return
        self.show_page(p_num - 1)

    def _on_mousewheel(self, event):
        if not self.pdf_doc:
            return
        if event.delta > 0:
            self.show_page(self.cur_page - 1)
        elif event.delta < 0:
            self.show_page(self.cur_page + 1)

    def _on_resize(self, _event):
        if not self.pdf_doc:
            return
        if self._resize_job:
            try:
                self.after_cancel(self._resize_job)
            except Exception:
                pass
        self._resize_job = self.after(150, lambda: self.show_page(self.cur_page))

    def print_pages(self, single=False, reverse=False):
        if self._init_error:
            messagebox.showerror("Ошибка", self._init_error)
            return
        if self.active_form_id == "labels_raskroy" and not self.recs:
            messagebox.showwarning("Печать этикеток", "Сначала выберите раскрой или заказ (демо-образец на печать не отправляется).")
            return
        if not self.pdf_path or not self.pdf_path.exists() or not self.pdf_doc:
            messagebox.showwarning("Печать", "Сначала сформируйте предпросмотр печатной формы.")
            return

        total = len(self.pdf_doc)
        if total == 0:
            return
        indices = [self.cur_page] if single else (list(range(total - 1, -1, -1)) if reverse else list(range(total)))
        printer = self.printer_var.get().strip() or None

        if self._is_a4_active():
            if printer and (nr.DEFAULT_PRINTER.lower() in printer.lower() or "hprt" in printer.lower()):
                if not messagebox.askyesno(
                    "Внимание: выбран термопринтер",
                    f"Текущая форма имеет формат A4, а выбран принтер «{printer}».\n"
                    "Вы уверены, что хотите печатать A4 на этот принтер?",
                ):
                    return
            ok = gpf.print_a4_pdf(self.pdf_path, printer_name=printer, page_indices=indices)
            mode_tag = "A4"
        else:
            ok = nr.print_to_printer(self.pdf_path, printer, page_indices=indices)
            mode_tag = "GDI"

        if ok:
            self.lbl_status.configure(
                text=f"✅ Отправлено на печать ({len(indices)} стр., {mode_tag}) → {printer or 'принтер по умолчанию'}",
                foreground="#15803d",
            )
        else:
            messagebox.showerror("Ошибка печати", "Не удалось отправить задание на принтер.")

    def save_pdf(self):
        if not self.pdf_path or not self.pdf_path.exists():
            messagebox.showwarning("Сохранение PDF", "Сначала загрузите раскрой или заказ.")
            return
        prefix_map = {
            "labels_raskroy": "labels",
            "sp_distance":    "distanciya",
            "sp_labels":      "nakleyki_sp",
            "sp_cutting":     "raskroy_stekla",
        }
        pref = "labels_A4" if (self.active_form_id == "labels_raskroy" and self.var_label_format.get() == "A4") else prefix_map.get(self.active_form_id, "form")
        dst = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            initialfile=f"{pref}_{self.current_title_tag}.pdf",
            filetypes=[("PDF", "*.pdf")],
        )
        if dst:
            Path(dst).write_bytes(self.pdf_path.read_bytes())
            self.lbl_status.configure(text=f"✅ PDF сохранён: {dst}", foreground="#15803d")

    def _cleanup_old_previews(self):
        still_alive = []
        for p in self._preview_temp_files:
            try:
                if p.exists():
                    p.unlink()
            except Exception:
                still_alive.append(p)
        self._preview_temp_files = still_alive

    def _on_destroy(self, event=None):
        if event is not None and event.widget is not self:
            return
        if self._resize_job:
            try:
                self.after_cancel(self._resize_job)
            except Exception:
                pass
        if self.pdf_doc:
            try:
                self.pdf_doc.close()
            except Exception:
                pass
            self.pdf_doc = None
        self._cleanup_old_previews()