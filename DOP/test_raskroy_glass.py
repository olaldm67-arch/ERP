# -*- coding: utf-8 -*-
"""
Тестовый модуль раскроя стекла и сэндвича (Tkinter + MySQL CCALC):
- Раскрой по заказам из раскроя профиля (CCALC.RASKROI)
- Раздельный раскрой мультифункционального стекла (4S, 6S) по цветам COLORNAME
- 4 способа 2D гильотинного раскроя + живая таблица «Вид раскроя | % чистых отходов | % с дел. ост.»
- Переключение способа раскроя кликом прямо по таблице сравнения
- Печать / сохранение отчета по отходам (чистые и с деловыми остатками)
"""

from __future__ import annotations

from collections import defaultdict
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import webbrowser

from glass_db import (
    FormulaRule,
    MaterialParam,
    ProfileBatch,
    SkippedEntry,
    decompose_base6_rows,
    ensure_glass_tables,
    fetch_base6_rows,
    get_profile_raskroi_batches,
    import_formulas_from_excel,
    load_formulas,
    load_materials,
    save_formula_rules,
    save_materials,
    suggest_formula_breakdown,
)
from glass_engine import (
    CUTTING_METHODS,
    CutItem,
    MethodResult,
    PlacedItem,
    SheetPlan,
    run_methods_for_material,
)

PANE_PALETTE = [
    "#dbeafe", "#dcfce7", "#fef9c3", "#ffedd5", "#f3e8ff",
    "#cffafe", "#fce7f3", "#e0e7ff", "#ecfccb", "#fde68a",
]


class FormulaBreakdownDialog(tk.Toplevel):
    """Модальное окно разбивки новых формул SPNAME."""

    def __init__(self, parent: tk.Misc, unknown_counts: dict[str, int], material_codes: list[str]) -> None:
        super().__init__(parent)
        self.title("Новые формулы SPNAME — требуется разбивка")
        self.geometry("1060x520")
        self.transient(parent)
        self.grab_set()

        self.result_rules: list[FormulaRule] | None = None
        self._rows_vars = []
        choices = ["0"] + sorted(material_codes)

        top = ttk.Frame(self, padding=8)
        top.pack(fill=tk.X)
        ttk.Label(
            top,
            text=f"Обнаружено новых формул: {len(unknown_counts)}. Укажите разбивку на стекла (0 = не кроим) или отметьте «Не кроить».",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor=tk.W)

        container = ttk.Frame(self, padding=(8, 0, 8, 8))
        container.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(container, highlightthickness=0)
        sb_y = ttk.Scrollbar(container, orient=tk.VERTICAL, command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb_y.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)

        headers = ["SPNAME из BASE6", "Кол-во", "Не кроить", "Слой 1", "Средний (С)", "Слой 2", "Слой 4", "Комментарий"]
        for c, h in enumerate(headers):
            ttk.Label(inner, text=h, font=("Segoe UI", 9, "bold")).grid(row=0, column=c, padx=4, pady=4, sticky="w")

        for r_idx, (spname, qty) in enumerate(sorted(unknown_counts.items(), key=lambda kv: -kv[1]), start=1):
            sugg = suggest_formula_breakdown(spname)
            v_skip = tk.BooleanVar(value=sugg.skip_cut)
            v1 = tk.StringVar(value=sugg.g1 if sugg.g1 in choices else "0")
            v2 = tk.StringVar(value=sugg.g2 if sugg.g2 in choices else "0")
            v3 = tk.StringVar(value=sugg.g3 if sugg.g3 in choices else "0")
            v4 = tk.StringVar(value=sugg.g4 if sugg.g4 in choices else "0")
            v_comm = tk.StringVar(value=sugg.comment)

            ttk.Label(inner, text=spname, width=42, anchor="w").grid(row=r_idx, column=0, padx=4, pady=2, sticky="w")
            ttk.Label(inner, text=str(qty), width=7, anchor="center").grid(row=r_idx, column=1, padx=4, pady=2)
            ttk.Checkbutton(inner, variable=v_skip).grid(row=r_idx, column=2, padx=4, pady=2)
            for c_off, var in enumerate((v1, v2, v3, v4), start=3):
                ttk.Combobox(inner, textvariable=var, values=choices, width=7, state="readonly").grid(row=r_idx, column=c_off, padx=3, pady=2)
            ttk.Entry(inner, textvariable=v_comm, width=22).grid(row=r_idx, column=7, padx=4, pady=2)
            self._rows_vars.append((spname, v_skip, v1, v2, v3, v4, v_comm))

        btns = ttk.Frame(self, padding=8)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Сохранить в БД и продолжить раскрой", command=self._on_save).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side=tk.RIGHT, padx=4)

    def _on_save(self) -> None:
        self.result_rules = [
            FormulaRule(spname, v_skip.get(), v1.get(), v2.get(), v3.get(), v4.get(), v_comm.get().strip())
            for spname, v_skip, v1, v2, v3, v4, v_comm in self._rows_vars
        ]
        self.destroy()


class MaterialParamsDialog(tk.Toplevel):
    """Редактор параметров стандартных стекол и сэндвича (включая 'По цветам')."""

    def __init__(self, parent: tk.Misc, materials: dict[str, MaterialParam]) -> None:
        super().__init__(parent)
        self.title("Параметры стекол и сэндвича (CCALC.GLASS_MATERIALS)")
        self.geometry("1010x520")
        self.transient(parent)
        self.grab_set()
        self.saved = False

        frm = ttk.Frame(self, padding=8)
        frm.pack(fill=tk.BOTH, expand=True)

        headers = [
            "Код", "Наименование", "Ширина (мм)", "Высота (мм)",
            "Торц. (мм)", "Мин.отлом", "Дел.ост.", "Вращать", "По цветам",
        ]
        for c, h in enumerate(headers):
            ttk.Label(frm, text=h, font=("Segoe UI", 9, "bold")).grid(row=0, column=c, padx=4, pady=4, sticky="w")

        self._vars = []
        for r_idx, mat in enumerate(materials.values(), start=1):
            v_name = tk.StringVar(value=mat.name)
            v_w = tk.StringVar(value=str(mat.sheet_w))
            v_h = tk.StringVar(value=str(mat.sheet_h))
            v_tr = tk.StringVar(value=str(mat.trim_mm))
            v_mw = tk.StringVar(value=str(mat.min_waste_mm))
            v_rm = tk.StringVar(value=str(mat.remnant_min_mm))
            v_rot = tk.BooleanVar(value=mat.allow_rotate)
            v_col = tk.BooleanVar(value=mat.split_by_color)

            ttk.Label(frm, text=mat.code, font=("Segoe UI", 9, "bold"), width=6).grid(row=r_idx, column=0, padx=4, pady=2, sticky="w")
            ttk.Entry(frm, textvariable=v_name, width=30).grid(row=r_idx, column=1, padx=4, pady=2)
            ttk.Entry(frm, textvariable=v_w, width=9).grid(row=r_idx, column=2, padx=4, pady=2)
            ttk.Entry(frm, textvariable=v_h, width=9).grid(row=r_idx, column=3, padx=4, pady=2)
            ttk.Entry(frm, textvariable=v_tr, width=8).grid(row=r_idx, column=4, padx=4, pady=2)
            ttk.Entry(frm, textvariable=v_mw, width=8).grid(row=r_idx, column=5, padx=4, pady=2)
            ttk.Entry(frm, textvariable=v_rm, width=8).grid(row=r_idx, column=6, padx=4, pady=2)
            ttk.Checkbutton(frm, variable=v_rot).grid(row=r_idx, column=7, padx=4, pady=2)
            ttk.Checkbutton(frm, variable=v_col).grid(row=r_idx, column=8, padx=4, pady=2)
            self._vars.append((mat, v_name, v_w, v_h, v_tr, v_mw, v_rm, v_rot, v_col))

        btns = ttk.Frame(self, padding=8)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Сохранить параметры", command=self._save).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btns, text="Закрыть", command=self.destroy).pack(side=tk.RIGHT, padx=4)

    def _save(self) -> None:
        updated: list[MaterialParam] = []
        try:
            for mat, v_name, v_w, v_h, v_tr, v_mw, v_rm, v_rot, v_col in self._vars:
                updated.append(
                    MaterialParam(
                        code=mat.code,
                        name=v_name.get().strip() or mat.name,
                        sheet_w=int(v_w.get().strip()),
                        sheet_h=int(v_h.get().strip()),
                        trim_mm=int(v_tr.get().strip()),
                        min_waste_mm=int(v_mw.get().strip()),
                        allow_rotate=v_rot.get(),
                        remnant_min_mm=int(v_rm.get().strip()),
                        is_sandwich=mat.is_sandwich,
                        split_by_color=v_col.get(),
                    )
                )
        except ValueError:
            messagebox.showerror("Ошибка ввода", "Размеры, торцевание, отлом и остаток должны быть целыми числами.", parent=self)
            return

        save_materials(updated)
        self.saved = True
        self.destroy()


class GlassCuttingTestApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Тестовый модуль: Раскрой стекла и сэндвича (авторезка + ручная ломка)")
        self.geometry("1440x860")

        self.materials: dict[str, MaterialParam] = {}
        self.formulas: dict[str, FormulaRule] = {}
        self.batches: list[ProfileBatch] = []

        # Результаты раскроя:
        # active_result_by_batch[batch_code] = выбранный MethodResult
        # all_results_by_batch[batch_code]   = list[MethodResult] (все 4 способа)
        # base_code_by_batch[batch_code]     = базовый код из GLASS_MATERIALS ('4S' для '4S [Бронза]')
        self.active_result_by_batch: dict[str, MethodResult] = {}
        self.all_results_by_batch: dict[str, list[MethodResult]] = {}
        self.base_code_by_batch: dict[str, str] = {}
        self.skipped_list: list[SkippedEntry] = []
        self.last_zaknums: list[str] = []

        self.current_batch: str | None = None
        self.current_sheet_idx: int = 0
        self._canvas_item_map: dict[int, PlacedItem] = {}

        self._method_options = [("auto", "Авто (сравнить все 4 способа)")] + [
            (k, name) for k, name, _ in CUTTING_METHODS
        ]

        self._build_ui()
        self._init_db_and_load()

    def _build_ui(self) -> None:
        # === ВЕРХНЯЯ ПАНЕЛЬ ===
        bar = ttk.Frame(self, padding=6)
        bar.pack(fill=tk.X)

        ttk.Label(bar, text="Раскрой профиля:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.v_batch = tk.StringVar()
        self.cb_batch = ttk.Combobox(bar, textvariable=self.v_batch, width=32, state="readonly")
        self.cb_batch.pack(side=tk.LEFT, padx=3)
        self.cb_batch.bind("<<ComboboxSelected>>", self._on_batch_selected)
        ttk.Button(bar, text="↻", width=3, command=self._reload_batches).pack(side=tk.LEFT, padx=2)

        ttk.Label(bar, text="Заказы:").pack(side=tk.LEFT, padx=(8, 3))
        self.v_manual_zaks = tk.StringVar()
        ttk.Entry(bar, textvariable=self.v_manual_zaks, width=20).pack(side=tk.LEFT, padx=3)

        ttk.Label(bar, text="Способ:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(8, 3))
        self.v_method = tk.StringVar(value=self._method_options[0][1])
        self.cb_method = ttk.Combobox(
            bar, textvariable=self.v_method,
            values=[label for _, label in self._method_options],
            width=30, state="readonly",
        )
        self.cb_method.pack(side=tk.LEFT, padx=3)

        ttk.Button(bar, text="▶ Раскроить", command=self._run_cutting).pack(side=tk.LEFT, padx=6)

        ttk.Button(bar, text="Печать отчета", command=self._print_report).pack(side=tk.RIGHT, padx=3)
        ttk.Button(bar, text="Импорт SP.xlsx", command=self._import_excel).pack(side=tk.RIGHT, padx=3)
        ttk.Button(bar, text="Параметры", command=self._open_params).pack(side=tk.RIGHT, padx=3)

        # Строка статуса
        self.lbl_status = ttk.Label(self, text="Готово к работе.", padding=(8, 2), foreground="#1e3a8a", font=("Segoe UI", 9, "bold"))
        self.lbl_status.pack(fill=tk.X)

        # === ОСНОВНОЙ СПЛИТ ===
        paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=6, pady=(2, 6))

        # --- Левая панель: Партии материалов (с учетом цвета Solar) ---
        left_frm = ttk.Frame(paned, width=440)
        paned.add(left_frm, weight=0)

        ttk.Label(left_frm, text="Материалы / Цвета в раскрое:", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 4))
        m_cols = ("batch", "qty", "sheets", "w_clean", "w_rem", "method")
        self.tv_mats = ttk.Treeview(left_frm, columns=m_cols, show="headings", height=18)
        for cid, title, w, anc in (
            ("batch",   "Материал / Цвет", 135, "w"),
            ("qty",     "Шт",               38, "center"),
            ("sheets",  "Лист.",            42, "center"),
            ("w_clean", "Отх.чист%",        66, "center"),
            ("w_rem",   "С дел.ост%",       70, "center"),
            ("method",  "Способ",           85, "w"),
        ):
            self.tv_mats.heading(cid, text=title)
            self.tv_mats.column(cid, width=w, anchor=anc)
        self.tv_mats.pack(fill=tk.BOTH, expand=True)
        self.tv_mats.bind("<<TreeviewSelect>>", self._on_mat_select)

        self.lbl_detail = ttk.Label(
            left_frm,
            text="Кликните на стекло на карте раскроя,\nчтобы увидеть заказ, конструкцию, цвет и формулу.",
            relief=tk.GROOVE,
            padding=8,
            justify=tk.LEFT,
            background="#f8fafc",
        )
        self.lbl_detail.pack(fill=tk.X, pady=(6, 0))

        # --- Правая панель: Вкладки ---
        self.right_nb = ttk.Notebook(paned)
        paned.add(self.right_nb, weight=1)

        # Вкладка 1: Карта раскроя + таблица сравнения 4 способов для активного материала
        self.tab_map = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(self.tab_map, text="Карта раскроя")

        # Компактная таблица сравнения способов для выбранного материала (клик переключает карту!)
        cmp_box = ttk.LabelFrame(self.tab_map, text="Сравнение способов для выбранного материала (клик — показать карту)", padding=4)
        cmp_box.pack(fill=tk.X, pady=(0, 4))
        c_cols = ("method", "sheets", "w_clean", "w_rem", "rem_m2", "cuts", "ms", "mark")
        self.tv_cmp_cur = ttk.Treeview(cmp_box, columns=c_cols, show="headings", height=4)
        for cid, title, w, anc in (
            ("method",  "Вид раскроя",          240, "w"),
            ("sheets",  "Листов",                55, "center"),
            ("w_clean", "Отходы чистые %",      105, "center"),
            ("w_rem",   "Отходы с дел. ост. %", 125, "center"),
            ("rem_m2",  "Дел. ост. (м²)",        90, "center"),
            ("cuts",    "Резов",                 55, "center"),
            ("ms",      "Время (мс)",            72, "center"),
            ("mark",    "Статус",                85, "center"),
        ):
            self.tv_cmp_cur.heading(cid, text=title)
            self.tv_cmp_cur.column(cid, width=w, anchor=anc)
        self.tv_cmp_cur.tag_configure("best", background="#dcfce7")
        self.tv_cmp_cur.pack(fill=tk.X)
        self.tv_cmp_cur.bind("<<TreeviewSelect>>", self._on_cmp_cur_select)

        nav = ttk.Frame(self.tab_map)
        nav.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(nav, text="◀ Пред. лист", command=self._prev_sheet).pack(side=tk.LEFT, padx=2)
        self.lbl_sheet = ttk.Label(nav, text="Лист 0 / 0", font=("Segoe UI", 10, "bold"), width=14, anchor="center")
        self.lbl_sheet.pack(side=tk.LEFT, padx=6)
        ttk.Button(nav, text="След. лист ▶", command=self._next_sheet).pack(side=tk.LEFT, padx=2)

        self.v_show_cuts = tk.BooleanVar(value=True)
        self.v_show_rems = tk.BooleanVar(value=True)
        ttk.Checkbutton(nav, text="Линии реза (X/Y/Z)", variable=self.v_show_cuts, command=self._redraw_canvas).pack(side=tk.LEFT, padx=10)
        ttk.Checkbutton(nav, text="Деловые остатки", variable=self.v_show_rems, command=self._redraw_canvas).pack(side=tk.LEFT, padx=4)

        self.lbl_sheet_stats = ttk.Label(nav, text="", foreground="#0f172a", font=("Segoe UI", 9, "bold"))
        self.lbl_sheet_stats.pack(side=tk.RIGHT, padx=6)

        self.canvas = tk.Canvas(self.tab_map, bg="#f1f5f9", highlightthickness=1, highlightbackground="#cbd5e1")
        self.canvas.pack(fill=tk.BOTH, expand=True)
        self.canvas.bind("<Configure>", lambda e: self._redraw_canvas())
        self.canvas.bind("<Button-1>", self._on_canvas_click)

        # Вкладка 2: Живая таблица процесса раскроя (Вид раскроя | % отходов по всем материалам)
        self.tab_live = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(self.tab_live, text="Ход раскроя (таблица отходов)")

        l_cols = ("batch", "method", "pcs", "sheets", "w_clean", "w_rem", "rem_m2", "cuts", "ms", "mark")
        self.tv_live = ttk.Treeview(self.tab_live, columns=l_cols, show="headings")
        for cid, title, w, anc in (
            ("batch",   "Материал / Цвет",      145, "w"),
            ("method",  "Вид раскроя",          235, "w"),
            ("pcs",     "Шт",                    45, "center"),
            ("sheets",  "Листов",                55, "center"),
            ("w_clean", "Отходы чистые %",      105, "center"),
            ("w_rem",   "Отходы с дел. ост. %", 125, "center"),
            ("rem_m2",  "Дел. ост. (м²)",        90, "center"),
            ("cuts",    "Резов",                 55, "center"),
            ("ms",      "Время (мс)",            72, "center"),
            ("mark",    "Итог",                  85, "center"),
        ):
            self.tv_live.heading(cid, text=title)
            self.tv_live.column(cid, width=w, anchor=anc)
        self.tv_live.tag_configure("best", background="#dcfce7")
        sb_l = ttk.Scrollbar(self.tab_live, orient=tk.VERTICAL, command=self.tv_live.yview)
        self.tv_live.configure(yscrollcommand=sb_l.set)
        self.tv_live.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_l.pack(side=tk.RIGHT, fill=tk.Y)

        # Вкладка 3: Список заготовок
        tab_items = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(tab_items, text="Список заготовок")
        self.tv_items = ttk.Treeview(
            tab_items,
            columns=("batch", "sheet", "zak", "kon", "layer", "size", "rot", "sp"),
            show="headings",
        )
        for cid, title, w in (
            ("batch", "Материал / Цвет", 125),
            ("sheet", "Лист", 45),
            ("zak",   "Заказ", 85),
            ("kon",   "Констр.", 60),
            ("layer", "Слой", 45),
            ("size",  "Размер (L×H)", 95),
            ("rot",   "Пов.", 40),
            ("sp",    "Формула SPNAME", 300),
        ):
            self.tv_items.heading(cid, text=title)
            self.tv_items.column(cid, width=w, anchor="w" if cid in ("batch", "sp") else "center")
        sb_i = ttk.Scrollbar(tab_items, orient=tk.VERTICAL, command=self.tv_items.yview)
        self.tv_items.configure(yscrollcommand=sb_i.set)
        self.tv_items.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_i.pack(side=tk.RIGHT, fill=tk.Y)

        # Вкладка 4: Деловые остатки
        tab_rems = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(tab_rems, text="Деловые остатки")
        self.tv_rems = ttk.Treeview(tab_rems, columns=("batch", "sheet", "size", "area"), show="headings")
        for cid, title, w in (
            ("batch", "Материал / Цвет", 180),
            ("sheet", "Лист №", 75),
            ("size",  "Размер остатка (мм)", 160),
            ("area",  "Площадь (м²)", 110),
        ):
            self.tv_rems.heading(cid, text=title)
            self.tv_rems.column(cid, width=w, anchor="center" if cid != "batch" else "w")
        self.tv_rems.pack(fill=tk.BOTH, expand=True)

        # Вкладка 5: Пропущенные
        tab_skip = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(tab_skip, text="Пропущенные (-z- / факт)")
        self.tv_skip = ttk.Treeview(tab_skip, columns=("zak", "kon", "sp", "size", "qty", "reason"), show="headings")
        for cid, title, w in (
            ("zak",    "Заказ", 85),
            ("kon",    "Констр.", 60),
            ("sp",     "SPNAME", 250),
            ("size",   "Размер", 90),
            ("qty",    "Кол-во", 55),
            ("reason", "Причина пропуска", 260),
        ):
            self.tv_skip.heading(cid, text=title)
            self.tv_skip.column(cid, width=w, anchor="w" if cid in ("sp", "reason") else "center")
        self.tv_skip.pack(fill=tk.BOTH, expand=True)

    def _init_db_and_load(self) -> None:
        try:
            ensure_glass_tables()
            self.materials = load_materials()
            self.formulas = load_formulas()
            local_xlsx = Path(__file__).resolve().parent / "формулы SP.xlsx"
            if len(self.formulas) <= 25 and local_xlsx.exists():
                cnt, fixed = import_formulas_from_excel(local_xlsx)
                self.formulas = load_formulas()
                self.lbl_status.config(text=f"Авто-импорт 'формулы SP.xlsx': {cnt} формул (исправлено: {fixed}).")
            self._reload_batches()
        except Exception as exc:
            messagebox.showerror("Ошибка подключения к БД", str(exc))

    def _reload_batches(self) -> None:
        try:
            self.batches = get_profile_raskroi_batches(limit=80)
            labels = [
                f"№ {b.raskroi_num} ({b.order_count} зак.: {', '.join(b.zaknums[:4])}{'...' if b.order_count > 4 else ''})"
                for b in self.batches
            ]
            self.cb_batch["values"] = labels
            if labels:
                self.cb_batch.current(0)
                self._on_batch_selected()
            self.lbl_status.config(
                text=f"Раскроев профиля: {len(self.batches)} | Формул в БД: {len(self.formulas)} | Материалов: {len(self.materials)}"
            )
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки RASKROI", str(exc))

    def _on_batch_selected(self, _evt=None) -> None:
        idx = self.cb_batch.current()
        if 0 <= idx < len(self.batches):
            self.v_manual_zaks.set(", ".join(self.batches[idx].zaknums))

    def _selected_method_key(self) -> str:
        sel_label = self.v_method.get()
        for k, lbl in self._method_options:
            if lbl == sel_label:
                return k
        return "auto"

    def _import_excel(self) -> None:
        path = filedialog.askopenfilename(title="Выберите 'формулы SP.xlsx'", filetypes=[("Excel", "*.xlsx"), ("Все", "*.*")])
        if not path:
            return
        try:
            cnt, fixed = import_formulas_from_excel(path)
            self.formulas = load_formulas()
            messagebox.showinfo("Импорт завершен", f"Загружено: {cnt}\nИсправлено опечаток: {fixed}\nВсего в БД: {len(self.formulas)}")
        except Exception as exc:
            messagebox.showerror("Ошибка импорта", str(exc))

    def _open_params(self) -> None:
        dlg = MaterialParamsDialog(self, self.materials)
        self.wait_window(dlg)
        if dlg.saved:
            self.materials = load_materials()
            self.lbl_status.config(text="Параметры стекол и сэндвича сохранены в БД.")

    def _run_cutting(self) -> None:
        raw_z = self.v_manual_zaks.get().strip()
        zaknums = [z.strip() for z in raw_z.replace(";", ",").split(",") if z.strip()]
        if not zaknums:
            messagebox.showwarning("Нет заказов", "Выберите раскрой профиля или введите заказы вручную.")
            return

        try:
            rows = fetch_base6_rows(zaknums)
        except Exception as exc:
            messagebox.showerror("Ошибка чтения BASE6", str(exc))
            return

        if not rows:
            messagebox.showinfo("Пусто", f"В BASE6 нет данных по заказам: {', '.join(zaknums)}")
            return

        self.materials = load_materials()
        self.formulas = load_formulas()
        pieces, skipped, unknown = decompose_base6_rows(rows, self.formulas, self.materials)

        if unknown:
            dlg = FormulaBreakdownDialog(self, unknown, list(self.materials.keys()))
            self.wait_window(dlg)
            if dlg.result_rules is None:
                self.lbl_status.config(text="Раскрой отменен: новые формулы не разбиты.")
                return
            save_formula_rules(dlg.result_rules)
            self.formulas = load_formulas()
            pieces, skipped, unknown = decompose_base6_rows(rows, self.formulas, self.materials)

        by_batch: dict[str, list[CutItem]] = defaultdict(list)
        self.base_code_by_batch.clear()
        for uid, p in enumerate(pieces, start=1):
            self.base_code_by_batch[p.batch_code] = p.base_code
            by_batch[p.batch_code].append(
                CutItem(
                    uid=uid, w=p.w, h=p.h, code=p.batch_code,
                    zaknum=p.zaknum, konnum=p.konnum, spname=p.spname,
                    layer=p.layer, color_name=p.color_name,
                )
            )

        self.active_result_by_batch.clear()
        self.all_results_by_batch.clear()
        self.skipped_list = skipped
        self.last_zaknums = zaknums
        self.tv_live.delete(*self.tv_live.get_children())

        # Переключаем на вкладку «Ход раскроя», чтобы оператор в реальном времени видел таблицу
        self.right_nb.select(self.tab_live)
        self.update_idletasks()

        method_key = self._selected_method_key()
        errors: list[str] = []

        print("\n" + "=" * 108)
        print(f"РАСКРОЙ СТЕКЛА И СЭНДВИЧА | Заказы: {', '.join(zaknums)}")
        print(f"{'Материал / Цвет':<22} | {'Вид раскроя':<32} | {'Лист.':>5} | {'Отх.чист%':>9} | {'С дел.ост%':>10} | {'Ост.м2':>6} | {'Резов':>5}")
        print("-" * 108)

        sorted_batches = sorted(
            by_batch.keys(),
            key=lambda b: (self.materials[self.base_code_by_batch[b]].is_sandwich, b),
        )

        for batch_code in sorted_batches:
            items = by_batch[batch_code]
            base_code = self.base_code_by_batch[batch_code]
            mp = self.materials[base_code]
            self.lbl_status.config(text=f"Идет раскрой: {batch_code} ({len(items)} шт.)...")
            self.update()

            live_row_ids: dict[str, str] = {}

            def _on_done(res: MethodResult) -> None:
                iid = self.tv_live.insert(
                    "", tk.END,
                    values=(
                        batch_code, res.method_name, res.pieces_count, res.sheets_count,
                        f"{res.waste_clean_pct:.2f}%", f"{res.waste_with_rem_pct:.2f}%",
                        f"{res.remnants_area_m2:.2f}", res.cuts_count, f"{res.elapsed_ms:.0f}", "",
                    ),
                )
                live_row_ids[res.method_key] = iid
                self.tv_live.see(iid)
                self.update()

            try:
                best, all_res = run_methods_for_material(
                    items=items,
                    material_code=batch_code,
                    sheet_w=mp.sheet_w,
                    sheet_h=mp.sheet_h,
                    trim_mm=mp.trim_mm,
                    min_waste_mm=mp.min_waste_mm,
                    allow_rotate=mp.allow_rotate,
                    remnant_min_mm=mp.remnant_min_mm,
                    selected_method_key=method_key,
                    on_method_done=_on_done,
                )
                self.active_result_by_batch[batch_code] = best
                self.all_results_by_batch[batch_code] = all_res

                # Подсвечиваем лучший способ в живой таблице
                best_iid = live_row_ids.get(best.method_key)
                if best_iid:
                    self.tv_live.set(best_iid, "mark", "★ Лучший")
                    self.tv_live.item(best_iid, tags=("best",))
                self.update()

                # Печать таблицы сравнения в консоль
                for r in all_res:
                    star = " ★" if r.is_best else ""
                    print(
                        f"{batch_code:<22} | {r.method_name:<32} | {r.sheets_count:5d} | "
                        f"{r.waste_clean_pct:8.2f}% | {r.waste_with_rem_pct:9.2f}% | "
                        f"{r.remnants_area_m2:6.2f} | {r.cuts_count:5d}{star}"
                    )
            except Exception as exc:
                errors.append(f"{batch_code}: {exc}")

        print("=" * 108)
        self._populate_all_views()

        # После завершения переключаем на карту раскроя (а вся таблица остаётся на вкладке «Ход раскроя»)
        self.right_nb.select(self.tab_map)
        if errors:
            messagebox.showwarning("Предупреждения раскроя", "\n".join(errors))

    def _populate_all_views(self) -> None:
        self.tv_mats.delete(*self.tv_mats.get_children())
        self.tv_skip.delete(*self.tv_skip.get_children())

        tot_area = 0
        tot_used = 0
        tot_rem = 0
        tot_sheets = 0
        tot_pcs = 0

        for batch_code in sorted(
            self.active_result_by_batch.keys(),
            key=lambda b: (self.materials[self.base_code_by_batch[b]].is_sandwich, b),
        ):
            res = self.active_result_by_batch[batch_code]
            short_m = res.method_name.split(".")[0] + "." + res.method_name.split(" ")[1]
            self.tv_mats.insert(
                "", tk.END, iid=batch_code,
                values=(
                    batch_code, res.pieces_count, res.sheets_count,
                    f"{res.waste_clean_pct:.1f}%", f"{res.waste_with_rem_pct:.1f}%", short_m,
                ),
            )
            tot_sheets += res.sheets_count
            tot_pcs += res.pieces_count
            tot_area += sum(p.total_area for p in res.plans)
            tot_used += sum(p.used_area for p in res.plans)
            tot_rem += sum(p.remnant_area for p in res.plans)

        for sk in self.skipped_list:
            self.tv_skip.insert("", tk.END, values=(sk.zaknum, sk.konnum, sk.spname, f"{sk.l_mm}×{sk.h_mm}", sk.kolvo, sk.reason))

        tot_w_rem = ((tot_area - tot_used) / tot_area * 100.0) if tot_area else 0.0
        tot_w_clean = (max(0, tot_area - tot_used - tot_rem) / tot_area * 100.0) if tot_area else 0.0
        self.lbl_status.config(
            text=(
                f"ИТОГО ({len(self.last_zaknums)} зак.): Заготовок {tot_pcs} шт. | Листов {tot_sheets} | "
                f"Отходы чистые: {tot_w_clean:.2f}% | С дел. остатками: {tot_w_rem:.2f}% | "
                f"Дел. остатков: {tot_rem / 1_000_000:.2f} м²"
            )
        )
        print(f"ИТОГО ПО ПАРТИИ: Листов={tot_sheets}, Заготовок={tot_pcs}, Отходы чистые={tot_w_clean:.2f}%, С дел.ост={tot_w_rem:.2f}%, Остатки={tot_rem/1e6:.2f} м2\n")

        self._rebuild_items_and_remnants_tabs()

        children = self.tv_mats.get_children()
        if children:
            self.tv_mats.selection_set(children[0])
            self._on_mat_select()
        else:
            self.current_batch = None
            self.current_sheet_idx = 0
            self._redraw_canvas()

    def _rebuild_items_and_remnants_tabs(self) -> None:
        self.tv_items.delete(*self.tv_items.get_children())
        self.tv_rems.delete(*self.tv_rems.get_children())
        for batch_code, res in self.active_result_by_batch.items():
            for pl in res.plans:
                for p in pl.placements:
                    it = p.item
                    self.tv_items.insert(
                        "", tk.END,
                        values=(batch_code, pl.sheet_idx, it.zaknum, it.konnum, it.layer, f"{it.w}×{it.h}", "↻" if p.rotated else "", it.spname),
                    )
                for r in pl.remnants:
                    self.tv_rems.insert(
                        "", tk.END,
                        values=(batch_code, pl.sheet_idx, f"{r.w} × {r.h}", f"{r.w * r.h / 1_000_000:.2f}"),
                    )

    def _on_mat_select(self, _evt=None) -> None:
        sel = self.tv_mats.selection()
        if not sel:
            return
        self.current_batch = sel[0]
        self.current_sheet_idx = 0
        self._refresh_current_comparison_table()
        self._redraw_canvas()

    def _refresh_current_comparison_table(self) -> None:
        self.tv_cmp_cur.delete(*self.tv_cmp_cur.get_children())
        if not self.current_batch or self.current_batch not in self.all_results_by_batch:
            return
        active = self.active_result_by_batch[self.current_batch]
        for r in self.all_results_by_batch[self.current_batch]:
            mark = "★ Лучший" if r.is_best else ""
            if r.method_key == active.method_key:
                mark = (mark + " [акт.]").strip()
            tags = ("best",) if r.is_best else ()
            self.tv_cmp_cur.insert(
                "", tk.END, iid=r.method_key,
                values=(
                    r.method_name, r.sheets_count,
                    f"{r.waste_clean_pct:.2f}%", f"{r.waste_with_rem_pct:.2f}%",
                    f"{r.remnants_area_m2:.2f}", r.cuts_count, f"{r.elapsed_ms:.0f}", mark,
                ),
                tags=tags,
            )

    def _on_cmp_cur_select(self, _evt=None) -> None:
        """Клик по любому из 4 способов мгновенно переключает карту раскроя на этот способ."""
        if not self.current_batch:
            return
        sel = self.tv_cmp_cur.selection()
        if not sel:
            return
        m_key = sel[0]
        for r in self.all_results_by_batch.get(self.current_batch, []):
            if r.method_key == m_key:
                self.active_result_by_batch[self.current_batch] = r
                self.current_sheet_idx = 0
                short_m = r.method_name.split(".")[0] + "." + r.method_name.split(" ")[1]
                self.tv_mats.item(
                    self.current_batch,
                    values=(
                        self.current_batch, r.pieces_count, r.sheets_count,
                        f"{r.waste_clean_pct:.1f}%", f"{r.waste_with_rem_pct:.1f}%", short_m,
                    ),
                )
                self._rebuild_items_and_remnants_tabs()
                self._redraw_canvas()
                break

    def _prev_sheet(self) -> None:
        if self.current_batch and self.current_sheet_idx > 0:
            self.current_sheet_idx -= 1
            self._redraw_canvas()

    def _next_sheet(self) -> None:
        if self.current_batch and self.current_batch in self.active_result_by_batch:
            plans = self.active_result_by_batch[self.current_batch].plans
            if self.current_sheet_idx < len(plans) - 1:
                self.current_sheet_idx += 1
                self._redraw_canvas()

    def _redraw_canvas(self) -> None:
        self.canvas.delete("all")
        self._canvas_item_map.clear()

        if not self.current_batch or self.current_batch not in self.active_result_by_batch:
            self.lbl_sheet.config(text="Лист 0 / 0")
            self.lbl_sheet_stats.config(text="")
            return

        res = self.active_result_by_batch[self.current_batch]
        plans = res.plans
        if not plans:
            return
        plan: SheetPlan = plans[self.current_sheet_idx]
        self.lbl_sheet.config(text=f"Лист {plan.sheet_idx} / {len(plans)}")
        self.lbl_sheet_stats.config(
            text=(
                f"[{plan.material_code}] {plan.sheet_w}×{plan.sheet_h} | "
                f"Деталей: {len(plan.placements)} | "
                f"Отходы чистые: {plan.waste_clean_pct:.1f}% | С дел. ост.: {plan.waste_with_rem_pct:.1f}%"
            )
        )

        cw = max(200, self.canvas.winfo_width())
        ch = max(200, self.canvas.winfo_height())
        pad = 36

        scale = min((cw - 2 * pad) / plan.sheet_w, (ch - 2 * pad) / plan.sheet_h)
        ox = (cw - plan.sheet_w * scale) / 2.0
        oy = (ch - plan.sheet_h * scale) / 2.0

        def tx(x_mm: float) -> float:
            return ox + x_mm * scale

        def ty(y_mm: float) -> float:
            return oy + (plan.sheet_h - y_mm) * scale

        # 1. Лист + зона торцевания
        self.canvas.create_rectangle(tx(0), ty(plan.sheet_h), tx(plan.sheet_w), ty(0), fill="#e2e8f0", outline="#334155", width=2)
        self.canvas.create_text(tx(plan.sheet_w / 2), ty(plan.sheet_h) - 14, text=f"{plan.sheet_w} мм", font=("Segoe UI", 9, "bold"), fill="#334155")
        self.canvas.create_text(tx(0) - 18, ty(plan.sheet_h / 2), text=f"{plan.sheet_h}", font=("Segoe UI", 9, "bold"), fill="#334155", angle=90)

        tr = plan.trim_mm
        self.canvas.create_rectangle(tx(tr), ty(plan.sheet_h - tr), tx(plan.sheet_w - tr), ty(tr), fill="#ffffff", outline="#94a3b8", dash=(4, 2))

        # 2. Деловые остатки
        if self.v_show_rems.get():
            for r in plan.remnants:
                self.canvas.create_rectangle(
                    tx(r.x), ty(r.y + r.h), tx(r.x + r.w), ty(r.y),
                    fill="#dcfce7", outline="#16a34a", width=1.5, dash=(5, 3),
                )
                if r.w * scale > 48 and r.h * scale > 24:
                    self.canvas.create_text(
                        tx(r.x + r.w / 2), ty(r.y + r.h / 2),
                        text=f"ОСТАТОК\n{r.w}×{r.h}", font=("Segoe UI", 8, "bold"), fill="#15803d", justify=tk.CENTER,
                    )

        # 3. Заготовки
        zak_colors: dict[str, str] = {}
        for p in plan.placements:
            z = p.item.zaknum
            if z not in zak_colors:
                zak_colors[z] = PANE_PALETTE[len(zak_colors) % len(PANE_PALETTE)]

            x1, y1 = tx(p.x), ty(p.y + p.h)
            x2, y2 = tx(p.x + p.w), ty(p.y)
            rid = self.canvas.create_rectangle(x1, y1, x2, y2, fill=zak_colors[z], outline="#1e293b", width=1.2)
            self._canvas_item_map[rid] = p

            pw_px, ph_px = abs(x2 - x1), abs(y2 - y1)
            rot_mark = " ↻" if p.rotated else ""
            if pw_px > 54 and ph_px > 34:
                txt = f"{p.w}×{p.h}{rot_mark}\n№{p.item.zaknum}/{p.item.konnum}"
                tid = self.canvas.create_text((x1 + x2) / 2, (y1 + y2) / 2, text=txt, font=("Segoe UI", 8, "bold"), fill="#0f172a", justify=tk.CENTER)
                self._canvas_item_map[tid] = p
            elif pw_px > 36 and ph_px > 18:
                tid = self.canvas.create_text((x1 + x2) / 2, (y1 + y2) / 2, text=f"{p.w}×{p.h}", font=("Segoe UI", 7), fill="#0f172a")
                self._canvas_item_map[tid] = p

        # 4. Линии гильотинных резов (1=X красный, 2=Y синий, 3=Z серый, 4=W пунктир)
        if self.v_show_cuts.get():
            stage_styles = {
                1: ("#dc2626", 2.0, (6, 3)),
                2: ("#2563eb", 1.5, (4, 2)),
                3: ("#475569", 1.0, (2, 2)),
                4: ("#94a3b8", 1.0, (2, 2)),
            }
            for c in plan.cuts:
                col, wd, dsh = stage_styles.get(c.stage, ("#475569", 1.0, (2, 2)))
                self.canvas.create_line(tx(c.x1), ty(c.y1), tx(c.x2), ty(c.y2), fill=col, width=wd, dash=dsh)

    def _on_canvas_click(self, event: tk.Event) -> None:
        item_ids = self.canvas.find_closest(event.x, event.y)
        if not item_ids:
            return
        placed = self._canvas_item_map.get(item_ids[0])
        if not placed:
            return
        it = placed.item
        col_str = f" | Цвет: {it.color_name}" if it.color_name else ""
        self.lbl_detail.config(
            text=(
                f"Заказ: {it.zaknum} | Конструкция: {it.konnum}\n"
                f"Партия: {it.code} (слой {it.layer}){col_str}\n"
                f"Размер L×H: {it.w} × {it.h} мм | Поворот: {'Да (90°)' if placed.rotated else 'Нет'}\n"
                f"Координаты на листе: X={placed.x}, Y={placed.y} ({placed.w}×{placed.h})\n"
                f"SPNAME: {it.spname}"
            )
        )

    def _print_report(self) -> None:
        """Формирует и открывает в браузере готовый к печати HTML-отчет по отходам и способам раскроя."""
        if not self.active_result_by_batch:
            messagebox.showinfo("Нет данных", "Сначала выполните раскрой.")
            return

        now_str = datetime.now().strftime("%d.%m.%Y %H:%M")
        summary_rows = []
        tot_area = tot_used = tot_rem = tot_sh = tot_pcs = 0

        for b_code, res in sorted(self.active_result_by_batch.items()):
            tot_sh += res.sheets_count
            tot_pcs += res.pieces_count
            tot_area += sum(p.total_area for p in res.plans)
            tot_used += sum(p.used_area for p in res.plans)
            tot_rem += sum(p.remnant_area for p in res.plans)
            summary_rows.append(
                f"<tr><td><b>{b_code}</b></td><td>{res.method_name}</td>"
                f"<td align='center'>{res.pieces_count}</td><td align='center'>{res.sheets_count}</td>"
                f"<td align='center'><b>{res.waste_clean_pct:.2f}%</b></td>"
                f"<td align='center'>{res.waste_with_rem_pct:.2f}%</td>"
                f"<td align='center'>{res.remnants_area_m2:.2f} м²</td>"
                f"<td align='center'>{res.cuts_count}</td></tr>"
            )

        tot_w_rem = ((tot_area - tot_used) / tot_area * 100.0) if tot_area else 0.0
        tot_w_clean = (max(0, tot_area - tot_used - tot_rem) / tot_area * 100.0) if tot_area else 0.0

        cmp_rows = []
        for b_code in sorted(self.all_results_by_batch.keys()):
            for r in self.all_results_by_batch[b_code]:
                bg = " style='background:#dcfce7;font-weight:bold;'" if r.is_best else ""
                cmp_rows.append(
                    f"<tr{bg}><td>{b_code}</td><td>{r.method_name}</td>"
                    f"<td align='center'>{r.sheets_count}</td>"
                    f"<td align='center'>{r.waste_clean_pct:.2f}%</td>"
                    f"<td align='center'>{r.waste_with_rem_pct:.2f}%</td>"
                    f"<td align='center'>{r.remnants_area_m2:.2f}</td>"
                    f"<td align='center'>{r.cuts_count}</td>"
                    f"<td align='center'>{r.elapsed_ms:.0f} мс</td></tr>"
                )

        html = f"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8">
<title>Отчет по раскрою стекла — {now_str}</title>
<style>
body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 20px; color: #0f172a; }}
h2, h3 {{ margin-bottom: 6px; }}
table {{ border-collapse: collapse; width: 100%; margin-bottom: 18px; font-size: 13px; }}
th, td {{ border: 1px solid #94a3b8; padding: 5px 8px; }}
th {{ background: #e2e8f0; }}
.tot {{ background: #f1f5f9; font-weight: bold; }}
@media print {{ .no-print {{ display: none; }} }}
</style></head><body>
<button class="no-print" onclick="window.print()" style="padding:6px 14px;font-size:14px;cursor:pointer;">🖨 Печать</button>
<h2>Отчет по раскрою стекла и сэндвича ({now_str})</h2>
<p><b>Заказы ({len(self.last_zaknums)}):</b> {', '.join(self.last_zaknums)}</p>
<h3>1. Итоговая сводка (выбранные способы)</h3>
<table>
<tr><th>Материал / Цвет</th><th>Выбранный способ</th><th>Заготовок</th><th>Листов</th>
<th>Отходы чистые %<br>(без дел. ост.)</th><th>Отходы с дел. ост. %<br>(общие)</th><th>Дел. ост.</th><th>Резов</th></tr>
{''.join(summary_rows)}
<tr class="tot"><td colspan="2">ИТОГО ПО ПАРТИИ</td><td align="center">{tot_pcs}</td><td align="center">{tot_sh}</td>
<td align="center">{tot_w_clean:.2f}%</td><td align="center">{tot_w_rem:.2f}%</td>
<td align="center">{tot_rem/1_000_000:.2f} м²</td><td></td></tr>
</table>
<h3>2. Сравнение всех способов раскроя</h3>
<table>
<tr><th>Материал / Цвет</th><th>Вид раскроя</th><th>Листов</th>
<th>Отходы чистые %</th><th>Отходы с дел. ост. %</th><th>Дел. ост. (м²)</th><th>Резов</th><th>Время</th></tr>
{''.join(cmp_rows)}
</table></body></html>"""

        out_path = Path(__file__).resolve().parent / "glass_cutting_report.html"
        out_path.write_text(html, encoding="utf-8")
        webbrowser.open(out_path.as_uri())
        self.lbl_status.config(text=f"Отчет сохранен и открыт для печати: {out_path.name}")


if __name__ == "__main__":
    app = GlassCuttingTestApp()
    app.mainloop()