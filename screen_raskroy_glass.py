# -*- coding: utf-8 -*-
"""
Модуль 17: screen_raskroy_glass.py (Версия 6.5 — выбор Заявка № по умолчанию «Нет» и отдельного заказа)
Экран ERP «Раскрой стекла»:
  - Привязка 1-к-1 к раскрою профиля (CCALC.RASKROI);
  - 2 арфы × 60 мест хранения стекла (адреса А1-01..А2-60 на картах, в таблице и БД);
  - Строка ИТОГО с количеством СП и их квадратурой (м²);
  - Кнопка «💾 Сохранить раскрой» с фиксацией способов раскроя в CCALC.RASKROI и полной
    выгрузкой карт, заготовок и дистанционных рамок для раздела «Задания в цех»;
  - Кнопка «Редактирование формул» — табличный редактор CCALC.GLASS_FORMULAS.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import webbrowser

from glass_cnc_export import GlassCNCExportDialog
from glass_db import (
    DEFAULT_HARP_COUNT,
    DEFAULT_HARP_SLOTS,
    FormulaRule,
    MaterialParam,
    ProfileBatch,
    SkippedEntry,
    SpacerPiece,
    decompose_base6_rows,
    delete_formula_rule,
    ensure_glass_tables,
    extract_spacers_from_spname,
    fetch_base6_rows,
    get_profile_raskroi_batches,
    import_formulas_from_excel,
    load_formulas,
    load_materials,
    load_saved_glass_raskroi,
    resolve_raskroi_num_for_orders,
    save_formula_rules,
    save_glass_raskroi_to_db,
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
    """Модальное окно разбивки новых (неизвестных) формул SPNAME при запуске раскроя."""

    def __init__(self, parent: tk.Misc, unknown_counts: dict[str, int], material_codes: list[str]) -> None:
        super().__init__(parent)
        self.title("Новые формулы SPNAME — требуется разбивка")
        self.geometry("1060x520")
        self.transient(parent.winfo_toplevel())
        self.grab_set()

        self.result_rules: list[FormulaRule] | None = None
        self._rows_vars = []
        choices = ["0"] + sorted(material_codes)

        top = ttk.Frame(self, padding=8)
        top.pack(fill=tk.X)
        ttk.Label(
            top,
            text=(
                f"Обнаружено новых формул: {len(unknown_counts)}. "
                "Укажите разбивку на стекла (0 = слой не кроим) или отметьте «Не кроить»."
            ),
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
                ttk.Combobox(inner, textvariable=var, values=choices, width=7, state="readonly").grid(
                    row=r_idx, column=c_off, padx=3, pady=2
                )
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


class FormulaEditorDialog(tk.Toplevel):
    """Полноценный визуальный редактор справочника формул CCALC.GLASS_FORMULAS."""

    def __init__(self, parent: tk.Misc, material_codes: list[str]) -> None:
        super().__init__(parent)
        self.title("Редактирование формул СП (CCALC.GLASS_FORMULAS)")
        self.geometry("1180x680")
        self.minsize(980, 540)
        self.transient(parent.winfo_toplevel())
        self.grab_set()

        self.changed = False
        self.choices = ["0"] + sorted(material_codes)
        self.formulas: dict[str, FormulaRule] = {}
        self._editing_orig_spname: str | None = None

        self._build_ui()
        self._reload_table()

    def _build_ui(self) -> None:
        # Верхняя панель поиска и фильтрации
        top = ttk.Frame(self, padding=8)
        top.pack(fill=tk.X)

        ttk.Label(top, text="Поиск по формуле / комментарию:").pack(side=tk.LEFT, padx=(0, 4))
        self.v_search = tk.StringVar()
        self.v_search.trace_add("write", lambda *_: self._refresh_tree())
        ttk.Entry(top, textvariable=self.v_search, width=32).pack(side=tk.LEFT, padx=4)

        self.v_filter_mode = tk.StringVar(value="Все")
        cb_f = ttk.Combobox(
            top, textvariable=self.v_filter_mode,
            values=("Все", "Только активные", "Только «Не кроить»"),
            width=18, state="readonly",
        )
        cb_f.pack(side=tk.LEFT, padx=6)
        cb_f.bind("<<ComboboxSelected>>", lambda _e: self._refresh_tree())

        self.lbl_count = ttk.Label(top, text="", foreground="#334155", font=("Segoe UI", 9, "bold"))
        self.lbl_count.pack(side=tk.LEFT, padx=10)

        ttk.Button(top, text="📥 Импорт из SP.xlsx", command=self._import_excel).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="Закрыть", command=self.destroy).pack(side=tk.RIGHT, padx=4)

        # Таблица формул
        tbl_frm = ttk.Frame(self, padding=(8, 0, 8, 6))
        tbl_frm.pack(fill=tk.BOTH, expand=True)

        cols = ("spname", "active", "g1", "g2", "g3", "g4", "spacers", "comment")
        self.tv = ttk.Treeview(tbl_frm, columns=cols, show="headings", selectmode="browse")
        for cid, title, w, anc in (
            ("spname",  "Формула SPNAME (из BASE6)", 340, "w"),
            ("active",  "Кроить",                     65, "center"),
            ("g1",      "Слой 1",                     60, "center"),
            ("g2",      "Средн.(С)",                  68, "center"),
            ("g3",      "Слой 2",                     60, "center"),
            ("g4",      "Слой 4",                     60, "center"),
            ("spacers", "Дистанции",                 115, "center"),
            ("comment", "Комментарий",               240, "w"),
        ):
            self.tv.heading(cid, text=title)
            self.tv.column(cid, width=w, anchor=anc)

        self.tv.tag_configure("skip", foreground="#94a3b8", background="#f8fafc")
        sb_y = ttk.Scrollbar(tbl_frm, orient=tk.VERTICAL, command=self.tv.yview)
        sb_x = ttk.Scrollbar(tbl_frm, orient=tk.HORIZONTAL, command=self.tv.xview)
        self.tv.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.tv.bind("<<TreeviewSelect>>", self._on_select)

        # Нижняя панель редактирования выбранной/новой формулы
        edit_box = ttk.LabelFrame(self, text="Редактирование выбранной формулы / добавление новой", padding=8)
        edit_box.pack(fill=tk.X, padx=8, pady=(0, 8))

        r1 = ttk.Frame(edit_box)
        r1.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(r1, text="SPNAME:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.v_sp = tk.StringVar()
        self.ent_sp = ttk.Entry(r1, textvariable=self.v_sp, width=48)
        self.ent_sp.pack(side=tk.LEFT, padx=4)

        self.v_skip = tk.BooleanVar(value=False)
        ttk.Checkbutton(r1, text="Не кроить (пропуск)", variable=self.v_skip).pack(side=tk.LEFT, padx=12)

        ttk.Button(r1, text="✨ Автоподбор", command=self._auto_suggest).pack(side=tk.LEFT, padx=6)

        r2 = ttk.Frame(edit_box)
        r2.pack(fill=tk.X)
        self.v_g1 = tk.StringVar(value="0")
        self.v_g2 = tk.StringVar(value="0")
        self.v_g3 = tk.StringVar(value="0")
        self.v_g4 = tk.StringVar(value="0")
        for lbl, var in (("Слой 1:", self.v_g1), ("Средний (С):", self.v_g2), ("Слой 2:", self.v_g3), ("Слой 4:", self.v_g4)):
            ttk.Label(r2, text=lbl).pack(side=tk.LEFT, padx=(4, 2))
            ttk.Combobox(r2, textvariable=var, values=self.choices, width=7, state="readonly").pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(r2, text="Комментарий:").pack(side=tk.LEFT, padx=(6, 2))
        self.v_comm = tk.StringVar()
        ttk.Entry(r2, textvariable=self.v_comm, width=26).pack(side=tk.LEFT, padx=4)

        ttk.Button(r2, text="💾 Сохранить", command=self._save_current).pack(side=tk.RIGHT, padx=3)
        ttk.Button(r2, text="🗑 Удалить", command=self._delete_current).pack(side=tk.RIGHT, padx=3)
        ttk.Button(r2, text="➕ Новая", command=self._new_entry).pack(side=tk.RIGHT, padx=3)

    def _reload_table(self, select_sp: str | None = None) -> None:
        self.formulas = load_formulas()
        self._refresh_tree(select_sp=select_sp)

    def _refresh_tree(self, select_sp: str | None = None) -> None:
        self.tv.delete(*self.tv.get_children())
        q = self.v_search.get().strip().lower()
        mode = self.v_filter_mode.get()
        shown = 0

        for sp, rule in sorted(self.formulas.items(), key=lambda kv: kv[0].lower()):
            if mode == "Только активные" and rule.skip_cut:
                continue
            if mode == "Только «Не кроить»" and not rule.skip_cut:
                continue
            if q and (q not in sp.lower() and q not in rule.comment.lower()):
                continue

            sp_list = extract_spacers_from_spname(sp)
            sp_str = " / ".join(code for code, _, _ in sp_list) if sp_list else "—"
            tags = ("skip",) if rule.skip_cut else ()
            self.tv.insert(
                "", tk.END, iid=sp, tags=tags,
                values=(
                    sp, "Нет" if rule.skip_cut else "Да",
                    rule.g1, rule.g2, rule.g3, rule.g4, sp_str, rule.comment,
                ),
            )
            shown += 1

        self.lbl_count.config(text=f"Показано: {shown} из {len(self.formulas)}")
        if select_sp and self.tv.exists(select_sp):
            self.tv.selection_set(select_sp)
            self.tv.see(select_sp)
            self._on_select()

    def _on_select(self, _evt=None) -> None:
        sel = self.tv.selection()
        if not sel:
            return
        sp = sel[0]
        rule = self.formulas.get(sp)
        if not rule:
            return
        self._editing_orig_spname = sp
        self.v_sp.set(rule.spname)
        self.v_skip.set(rule.skip_cut)
        self.v_g1.set(rule.g1 if rule.g1 in self.choices else "0")
        self.v_g2.set(rule.g2 if rule.g2 in self.choices else "0")
        self.v_g3.set(rule.g3 if rule.g3 in self.choices else "0")
        self.v_g4.set(rule.g4 if rule.g4 in self.choices else "0")
        self.v_comm.set(rule.comment)

    def _new_entry(self) -> None:
        self._editing_orig_spname = None
        self.tv.selection_remove(self.tv.selection())
        self.v_sp.set("")
        self.v_skip.set(False)
        self.v_g1.set("0")
        self.v_g2.set("0")
        self.v_g3.set("0")
        self.v_g4.set("0")
        self.v_comm.set("")
        self.ent_sp.focus_set()

    def _auto_suggest(self) -> None:
        sp = self.v_sp.get().strip()
        if not sp:
            return
        sugg = suggest_formula_breakdown(sp)
        self.v_skip.set(sugg.skip_cut)
        self.v_g1.set(sugg.g1 if sugg.g1 in self.choices else "0")
        self.v_g2.set(sugg.g2 if sugg.g2 in self.choices else "0")
        self.v_g3.set(sugg.g3 if sugg.g3 in self.choices else "0")
        self.v_g4.set(sugg.g4 if sugg.g4 in self.choices else "0")
        if not self.v_comm.get().strip():
            self.v_comm.set(sugg.comment)

    def _save_current(self) -> None:
        sp = self.v_sp.get().strip()
        if not sp:
            messagebox.showwarning("Пустая формула", "Введите название формулы SPNAME.", parent=self)
            return
        rule = FormulaRule(
            spname=sp,
            skip_cut=self.v_skip.get(),
            g1=self.v_g1.get(),
            g2=self.v_g2.get(),
            g3=self.v_g3.get(),
            g4=self.v_g4.get(),
            comment=self.v_comm.get().strip(),
        )
        try:
            save_formula_rules([rule], rename_from=self._editing_orig_spname)
            self._editing_orig_spname = sp
            self.changed = True
            self._reload_table(select_sp=sp)
        except Exception as exc:
            messagebox.showerror("Ошибка сохранения", str(exc), parent=self)

    def _delete_current(self) -> None:
        sp = self._editing_orig_spname or self.v_sp.get().strip()
        if not sp or sp not in self.formulas:
            messagebox.showinfo("Удаление", "Выберите формулу в таблице для удаления.", parent=self)
            return
        if not messagebox.askyesno("Подтверждение", f"Удалить формулу из справочника?\n\n{sp}", parent=self):
            return
        try:
            delete_formula_rule(sp)
            self.changed = True
            self._new_entry()
            self._reload_table()
        except Exception as exc:
            messagebox.showerror("Ошибка удаления", str(exc), parent=self)

    def _import_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Выберите 'формулы SP.xlsx'",
            filetypes=[("Excel", "*.xlsx"), ("Все", "*.*")],
            parent=self,
        )
        if not path:
            return
        try:
            cnt, fixed = import_formulas_from_excel(path)
            self.changed = True
            self._reload_table()
            messagebox.showinfo(
                "Импорт завершен",
                f"Загружено/обновлено: {cnt}\nИсправлено опечаток: {fixed}\nВсего в БД: {len(self.formulas)}",
                parent=self,
            )
        except Exception as exc:
            messagebox.showerror("Ошибка импорта", str(exc), parent=self)


class MaterialParamsDialog(tk.Toplevel):
    """Редактор параметров стандартных стекол и сэндвича (CCALC.GLASS_MATERIALS)."""

    def __init__(self, parent: tk.Misc, materials: dict[str, MaterialParam]) -> None:
        super().__init__(parent)
        self.title("Параметры стекол и сэндвича (CCALC.GLASS_MATERIALS)")
        self.geometry("1020x530")
        self.transient(parent.winfo_toplevel())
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


class RaskroyGlassFrame(tk.Frame):
    """Экран раскроя стекла и сэндвича для встраивания в WindowProductionERP (main_erp.py)."""
    def _open_cnc_export(self) -> None:
        if not self.active_result_by_batch:
            messagebox.showwarning("Нет раскроя", "Сначала выполните или откройте раскрой стекла.", parent=self)
            return
        sandwich_codes = {code for code, mp in self.materials.items() if mp.is_sandwich}
        dlg = GlassCNCExportDialog(
            parent=self,
            raskroi_num=self.active_raskroi_num,
            active_result_by_batch=self.active_result_by_batch,
            base_code_by_batch=self.base_code_by_batch,
            sandwich_codes=sandwich_codes,
        )
        self.wait_window(dlg)
        
    def __init__(self, parent: tk.Misc, on_back_to_vybor=None, app=None, **kwargs) -> None:
        super().__init__(parent, bg="#f8fafc")
        self.on_back_to_vybor = on_back_to_vybor
        self.app = app
        self._initialized = False

        self.materials: dict[str, MaterialParam] = {}
        self.formulas: dict[str, FormulaRule] = {}
        self.batches: list[ProfileBatch] = []

        self.active_result_by_batch: dict[str, MethodResult] = {}
        self.all_results_by_batch: dict[str, list[MethodResult]] = {}
        self.base_code_by_batch: dict[str, str] = {}
        self.spacers_list: list[SpacerPiece] = []
        self.skipped_list: list[SkippedEntry] = []

        self.last_zaknums: list[str] = []
        self.active_raskroi_num: str | None = None
        self.igu_count: int = 0
        self.igu_area_m2: float = 0.0
        self.sandwich_count: int = 0
        self.sandwich_area_m2: float = 0.0
        self.used_harp_slots: int = 0
        self.max_harp_no: int = 0
        self.is_saved_state: bool = False
        self.saved_at_str: str = ""

        self.current_batch: str | None = None
        self.current_sheet_idx: int = 0
        self._canvas_item_map: dict[int, PlacedItem] = {}

        self._method_options = [("auto", f"Авто (все {len(CUTTING_METHODS)} способов)")] + [
            (k, name) for k, name, _ in CUTTING_METHODS
        ]
        self._harp_mode_options = [
            ("per_igu",  "Арфы 2×60: 1 СП = 1 место"),
            ("per_pane", "Арфы 2×60: 1 стекло = 1 место"),
        ]

        self._build_ui()
        self.after(50, self._ensure_init)

    def on_activate(self, selected_zaknums=None, select_raskroi_num=None) -> None:
        if not self._initialized:
            self._ensure_init(select_raskroi_num=select_raskroi_num)
        else:
            self._reload_batches(
                preserve_selection=(select_raskroi_num is None and not selected_zaknums),
                select_raskroi_num=select_raskroi_num,
            )

        if select_raskroi_num is not None:
            return

        if selected_zaknums:
            clean = [str(z).strip() for z in selected_zaknums if str(z).strip()]
            if clean:
                self.v_batch.set("Нет")
                self.active_raskroi_num = None
                self.v_manual_zaks.set(", ".join(clean))
                self.lbl_status.config(
                    text=f"Выбраны заказы: {', '.join(clean[:6])}. Нажмите «▶ Раскроить».",
                    foreground="#1e3a8a",
                )

    def on_show(self) -> None:
        self.on_activate()

    def _build_ui(self) -> None:
        # === ВЕРХНЯЯ ПАНЕЛЬ ===
        bar = ttk.Frame(self, padding=(6, 6, 6, 2))
        bar.pack(fill=tk.X)

        if self.on_back_to_vybor is not None:
            ttk.Button(bar, text="← Заказы", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 5))

        ttk.Label(bar, text="Заявка №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 3))
        self.v_batch = tk.StringVar(value="Нет")
        self._batch_by_label: dict[str, ProfileBatch] = {}
        self.cb_batch = ttk.Combobox(bar, textvariable=self.v_batch, width=28, state="readonly")
        self.cb_batch.pack(side=tk.LEFT, padx=2)
        self.cb_batch.bind("<<ComboboxSelected>>", self._on_batch_selected)
        ttk.Button(bar, text="↻", width=3, command=lambda: self._reload_batches(preserve_selection=True)).pack(side=tk.LEFT, padx=2)

        ttk.Label(bar, text="Заказ(ы):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(6, 2))
        self.v_manual_zaks = tk.StringVar()
        self.ent_manual_zaks = ttk.Entry(bar, textvariable=self.v_manual_zaks, width=16)
        self.ent_manual_zaks.pack(side=tk.LEFT, padx=2)
        self.ent_manual_zaks.bind("<Return>", lambda _e: self._on_manual_order_submit())
        self.ent_manual_zaks.bind("<Control-KeyPress>", self._on_manual_entry_ctrl)
        ttk.Button(bar, text="🔍", width=3, command=self._on_manual_order_submit).pack(side=tk.LEFT, padx=1)
        ttk.Button(bar, text="📋", width=3, command=self._paste_order_from_clipboard).pack(side=tk.LEFT, padx=1)
        ttk.Button(bar, text="📂 Заказы БД", command=self._open_order_picker).pack(side=tk.LEFT, padx=2)

        self.v_method = tk.StringVar(value=self._method_options[0][1])
        self.cb_method = ttk.Combobox(
            bar, textvariable=self.v_method,
            values=[label for _, label in self._method_options],
            width=25, state="readonly",
        )
        self.cb_method.pack(side=tk.LEFT, padx=3)

        self.v_harp_mode = tk.StringVar(value=self._harp_mode_options[0][1])
        self.cb_harp_mode = ttk.Combobox(
            bar, textvariable=self.v_harp_mode,
            values=[label for _, label in self._harp_mode_options],
            width=24, state="readonly",
        )
        self.cb_harp_mode.pack(side=tk.LEFT, padx=3)

        ttk.Button(bar, text="▶ Раскроить", command=self._run_cutting).pack(side=tk.LEFT, padx=(5, 3))
        self.btn_save = ttk.Button(bar, text="💾 Сохранить раскрой", command=self._save_cutting)
        self.btn_save.pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(bar, text="Печать отчета", command=self._print_report).pack(side=tk.RIGHT, padx=2)
        ttk.Button(bar, text="Редактирование формул", command=self._open_formula_editor).pack(side=tk.RIGHT, padx=2)
        ttk.Button(bar, text="Параметры", command=self._open_params).pack(side=tk.RIGHT, padx=2)

        # Строка ИТОГО (Заказы | Кол-во СП и м² | Заготовки | Листы | Арфы | Отходы)
        self.lbl_status = ttk.Label(
            self,
            text="Инициализация модуля раскроя стекла...",
            padding=(8, 3),
            foreground="#1e3a8a",
            font=("Segoe UI", 9, "bold"),
        )
        self.lbl_status.pack(fill=tk.X)

        # === ОСНОВНОЙ СПЛИТ ===
        paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=6, pady=(2, 6))

        # --- Левая панель: Партии материалов / Цвета ---
        left_frm = ttk.Frame(paned, width=445)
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
            ("method",  "Способ",           90, "w"),
        ):
            self.tv_mats.heading(cid, text=title)
            self.tv_mats.column(cid, width=w, anchor=anc)
        self.tv_mats.pack(fill=tk.BOTH, expand=True)
        self.tv_mats.bind("<<TreeviewSelect>>", self._on_mat_select)

        self.lbl_detail = ttk.Label(
            left_frm,
            text="Кликните на стекло на карте раскроя,\nчтобы увидеть заказ, арфу, место хранения и формулу.",
            relief=tk.GROOVE,
            padding=8,
            justify=tk.LEFT,
            background="#f8fafc",
        )
        self.lbl_detail.pack(fill=tk.X, pady=(6, 0))

        # --- Правая панель: Вкладки ---
        self.right_nb = ttk.Notebook(paned)
        paned.add(self.right_nb, weight=1)

        # Вкладка 1: Карта раскроя + таблица сравнения 8 способов
        self.tab_map = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(self.tab_map, text="Карта раскроя")

        cmp_box = ttk.LabelFrame(
            self.tab_map,
            text="Сравнение способов для выбранного материала (клик по строке — выбрать способ для сохранения)",
            padding=3,
        )
        cmp_box.pack(fill=tk.X, pady=(0, 4))

        c_cols = ("method", "sheets", "w_clean", "w_rem", "rem_m2", "cuts", "ms", "mark")
        self.tv_cmp_cur = ttk.Treeview(cmp_box, columns=c_cols, show="headings", height=5)
        for cid, title, w, anc in (
            ("method",  "Вид раскроя",          235, "w"),
            ("sheets",  "Листов",                52, "center"),
            ("w_clean", "Отходы чистые %",      102, "center"),
            ("w_rem",   "Отходы с дел. ост. %", 122, "center"),
            ("rem_m2",  "Дел. ост. (м²)",        88, "center"),
            ("cuts",    "Резов",                 52, "center"),
            ("ms",      "Время (мс)",            70, "center"),
            ("mark",    "Статус",                88, "center"),
        ):
            self.tv_cmp_cur.heading(cid, text=title)
            self.tv_cmp_cur.column(cid, width=w, anchor=anc)
        self.tv_cmp_cur.tag_configure("best", background="#dcfce7")
        sb_cmp = ttk.Scrollbar(cmp_box, orient=tk.VERTICAL, command=self.tv_cmp_cur.yview)
        self.tv_cmp_cur.configure(yscrollcommand=sb_cmp.set)
        self.tv_cmp_cur.pack(side=tk.LEFT, fill=tk.X, expand=True)
        sb_cmp.pack(side=tk.RIGHT, fill=tk.Y)
        self.tv_cmp_cur.bind("<<TreeviewSelect>>", self._on_cmp_cur_select)

        nav = ttk.Frame(self.tab_map)
        nav.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(nav, text="◀ Пред. лист", command=self._prev_sheet).pack(side=tk.LEFT, padx=2)
        self.lbl_sheet = ttk.Label(nav, text="Лист 0 / 0", font=("Segoe UI", 10, "bold"), width=13, anchor="center")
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

        # Вкладка 2: Ход раскроя (таблица отходов всех 8 способов)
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

        # Вкладка 3: Список заготовок (с Арфой и Местом хранения)
        tab_items = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(tab_items, text="Список заготовок (Арфы)")
        self.tv_items = ttk.Treeview(
            tab_items,
            columns=("batch", "sheet", "harp", "slot", "igu", "zak", "kon", "layer", "size", "rot", "sp"),
            show="headings",
        )
        for cid, title, w in (
            ("batch", "Материал / Цвет", 120),
            ("sheet", "Лист", 42),
            ("harp",  "Арфа", 52),
            ("slot",  "Место", 52),
            ("igu",   "СП №", 46),
            ("zak",   "Заказ", 82),
            ("kon",   "Констр.", 56),
            ("layer", "Слой", 42),
            ("size",  "Размер (L×H)", 92),
            ("rot",   "Пов.", 38),
            ("sp",    "Формула SPNAME", 250),
        ):
            self.tv_items.heading(cid, text=title)
            self.tv_items.column(cid, width=w, anchor="w" if cid in ("batch", "sp") else "center")
        sb_i = ttk.Scrollbar(tab_items, orient=tk.VERTICAL, command=self.tv_items.yview)
        self.tv_items.configure(yscrollcommand=sb_i.set)
        self.tv_items.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_i.pack(side=tk.RIGHT, fill=tk.Y)

        # Вкладка 4: Дистанционные рамки (данные для резки дистанции в «Заданиях в цех»)
        tab_spacers = ttk.Frame(self.right_nb, padding=4)
        self.right_nb.add(tab_spacers, text="Дистанционные рамки")

        self.lbl_spacers_summary = ttk.Label(
            tab_spacers, text="Сводка по дистанционным рамкам появится после раскроя.",
            font=("Segoe UI", 9, "bold"), foreground="#0f172a", padding=(4, 4),
        )
        self.lbl_spacers_summary.pack(fill=tk.X)

        self.tv_spacers = ttk.Treeview(
            tab_spacers,
            columns=("igu", "harp_lbl", "zak", "kon", "chamber", "code", "warm", "size", "perim", "sp"),
            show="headings",
        )
        for cid, title, w in (
            ("igu",      "СП №", 48),
            ("harp_lbl", "Арфа-Место", 82),
            ("zak",      "Заказ", 85),
            ("kon",      "Констр.", 58),
            ("chamber",  "Кам.", 44),
            ("code",     "Рамка", 65),
            ("warm",     "Тёпл.", 48),
            ("size",     "Габарит СП (L×H)", 115),
            ("perim",    "Периметр (мм)", 95),
            ("sp",       "Формула SPNAME", 260),
        ):
            self.tv_spacers.heading(cid, text=title)
            self.tv_spacers.column(cid, width=w, anchor="w" if cid == "sp" else "center")
        sb_sp = ttk.Scrollbar(tab_spacers, orient=tk.VERTICAL, command=self.tv_spacers.yview)
        self.tv_spacers.configure(yscrollcommand=sb_sp.set)
        self.tv_spacers.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_sp.pack(side=tk.RIGHT, fill=tk.Y)

        # Вкладка 5: Деловые остатки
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

        # Вкладка 6: Пропущенные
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

    def _ensure_init(self, select_raskroi_num=None) -> None:
        if self._initialized:
            return
        try:
            ensure_glass_tables()
            self.materials = load_materials()
            self.formulas = load_formulas()
            local_xlsx = Path(__file__).resolve().parent / "формулы SP.xlsx"
            if len(self.formulas) <= 25 and local_xlsx.exists():
                cnt, fixed = import_formulas_from_excel(local_xlsx)
                self.formulas = load_formulas()
                self.lbl_status.config(text=f"Авто-импорт 'формулы SP.xlsx': {cnt} формул (исправлено: {fixed}).")
            self._initialized = True
            self._reload_batches(preserve_selection=False, select_raskroi_num=select_raskroi_num)
        except Exception as exc:
            self.lbl_status.config(text=f"Ошибка инициализации БД: {exc}")

    def _clear_cutting_views(self, status_msg: str = "Заявка №: Нет — выберите Заявку № или введите номер заказа.") -> None:
        self.active_raskroi_num = None
        self.current_batch = None
        self.current_sheet_idx = 0
        self.is_saved_state = False
        self.saved_at_str = ""
        self.active_result_by_batch.clear()
        self.all_results_by_batch.clear()
        self.base_code_by_batch.clear()
        self.spacers_list = []
        self.skipped_list = []
        self.last_zaknums = []
        self._canvas_item_map.clear()
        for tv_name in ("tv_mats", "tv_cmp_cur", "tv_live", "tv_items", "tv_spacers", "tv_rems", "tv_skip"):
            tv = getattr(self, tv_name, None)
            if tv is not None:
                try:
                    tv.delete(*tv.get_children())
                except Exception:
                    pass
        try:
            self.canvas.delete("all")
        except Exception:
            pass
        self.lbl_status.config(text=status_msg, foreground="#475569")

    def _reload_batches(self, preserve_selection: bool = False, select_raskroi_num=None) -> None:
        try:
            prev_rnum = str(select_raskroi_num).strip() if select_raskroi_num is not None else (
                str(self.active_raskroi_num).strip() if (preserve_selection and self.active_raskroi_num) else None
            )
            self.batches = get_profile_raskroi_batches(limit=150)
            self._batch_by_label = {}
            labels = ["Нет"]
            target_label = "Нет"
            for b in self.batches:
                lbl = f"{'✓ ' if b.glass_saved else ''}№ {b.raskroi_num} ({b.order_count} зак.: {', '.join(b.zaknums[:3])}{'...' if b.order_count > 3 else ''})"
                labels.append(lbl)
                self._batch_by_label[lbl] = b
                if prev_rnum and str(b.raskroi_num).strip() == prev_rnum:
                    target_label = lbl

            self.cb_batch["values"] = labels
            self.v_batch.set(target_label)
            if target_label != "Нет":
                self._on_batch_selected()
            elif not preserve_selection or not self.v_manual_zaks.get().strip():
                self.v_manual_zaks.set("")
                self._clear_cutting_views()
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки заявок", str(exc), parent=self)

    def _on_batch_selected(self, _evt=None) -> None:
        chosen = self.v_batch.get()
        b = self._batch_by_label.get(chosen)
        if b is None:
            self.v_manual_zaks.set("")
            self._clear_cutting_views()
            return

        self.active_raskroi_num = b.raskroi_num
        self.v_manual_zaks.set(", ".join(b.zaknums))

        # Если для этой Заявки № уже сохранен раскрой СП — сразу подгружаем его из БД!
        if b.glass_saved:
            self._load_saved_plan(b.raskroi_num)
        else:
            self.is_saved_state = False
            self.saved_at_str = ""
            self.lbl_status.config(
                text=f"Выбрана Заявка № {b.raskroi_num} ({b.order_count} зак.). Нажмите «▶ Раскроить».",
                foreground="#1e3a8a",
            )

    def _on_manual_entry_ctrl(self, event):
        ks, kc = event.keysym.lower(), event.keycode
        if ks in ("v", "cyrillic_em") or (ks == "??" and kc == 86):
            self._paste_order_from_clipboard()
            return "break"

    def _paste_order_from_clipboard(self) -> None:
        try:
            text = self.clipboard_get().strip()
        except tk.TclError:
            return
        if text:
            self.v_batch.set("Нет")
            self.active_raskroi_num = None
            self.v_manual_zaks.set(text.splitlines()[0].strip())
            self._on_manual_order_submit()

    def _open_order_picker(self) -> None:
        import nakl_raskroy as nr

        def _on_pick(zak: str) -> None:
            self.v_batch.set("Нет")
            self.active_raskroi_num = None
            self.v_manual_zaks.set(zak)
            self._on_manual_order_submit()

        nr.OrderPickerWindow(self, _on_pick)

    def _on_manual_order_submit(self) -> None:
        raw = self.v_manual_zaks.get().strip()
        if not raw:
            return
        self.v_batch.set("Нет")
        self.active_raskroi_num = None
        self._run_cutting()

    def _load_saved_plan(self, raskroi_num: str) -> None:
        try:
            loaded = load_saved_glass_raskroi(raskroi_num)
        except Exception as exc:
            messagebox.showerror("Ошибка загрузки сохраненного раскроя", str(exc), parent=self)
            return
        if loaded is None:
            return

        self.active_raskroi_num = loaded.raskroi_num
        self.last_zaknums = loaded.zaknums
        self.igu_count = loaded.igu_count
        self.igu_area_m2 = loaded.igu_area_m2
        self.sandwich_count = loaded.sandwich_count
        self.sandwich_area_m2 = loaded.sandwich_area_m2
        self.used_harp_slots = loaded.used_harp_slots
        self.max_harp_no = loaded.max_harp_no
        self.is_saved_state = True
        self.saved_at_str = loaded.saved_at

        for k, lbl in self._harp_mode_options:
            if k == loaded.harp_mode:
                self.v_harp_mode.set(lbl)
                break

        self.active_result_by_batch = loaded.active_result_by_batch
        self.all_results_by_batch = {b: [r] for b, r in loaded.active_result_by_batch.items()}
        self.base_code_by_batch = loaded.base_code_by_batch
        self.spacers_list = loaded.spacers
        self.skipped_list = []

        self._populate_all_views()
        self.right_nb.select(self.tab_map)

    def _selected_method_key(self) -> str:
        sel_label = self.v_method.get()
        for k, lbl in self._method_options:
            if lbl == sel_label:
                return k
        return "auto"

    def _selected_harp_mode(self) -> str:
        sel_label = self.v_harp_mode.get()
        for k, lbl in self._harp_mode_options:
            if lbl == sel_label:
                return k
        return "per_igu"

    def _open_formula_editor(self) -> None:
        if not self._initialized:
            self._ensure_init()
        dlg = FormulaEditorDialog(self, list(self.materials.keys()))
        self.wait_window(dlg)
        if dlg.changed:
            self.formulas = load_formulas()
            self.lbl_status.config(text=f"Справочник формул обновлен ({len(self.formulas)} записей).", foreground="#1e3a8a")

    def _open_params(self) -> None:
        if not self._initialized:
            self._ensure_init()
        dlg = MaterialParamsDialog(self, self.materials)
        self.wait_window(dlg)
        if dlg.saved:
            self.materials = load_materials()
            self.lbl_status.config(text="Параметры стекол и сэндвича сохранены в БД.", foreground="#1e3a8a")

    def _run_cutting(self) -> None:
        if not self._initialized:
            self._ensure_init()

        raw_z = self.v_manual_zaks.get().strip()
        zaknums = [z.strip() for z in raw_z.replace(";", ",").split(",") if z.strip()]
        if not zaknums:
            messagebox.showwarning("Нет заказов", "Выберите раскрой профиля или введите заказы вручную.", parent=self)
            return

        # Синхронизируем active_raskroi_num с фактическими заказами
        resolved_rnum, found_rnums = resolve_raskroi_num_for_orders(zaknums)
        if resolved_rnum:
            self.active_raskroi_num = resolved_rnum
        elif len(found_rnums) != 1:
            # Проверяем совпадение с текущим комбобоксом
            cur_b = self._batch_by_label.get(self.v_batch.get())
            if cur_b is not None and set(cur_b.zaknums) == set(zaknums):
                self.active_raskroi_num = cur_b.raskroi_num
            else:
                self.active_raskroi_num = None

        try:
            rows = fetch_base6_rows(zaknums)
        except Exception as exc:
            messagebox.showerror("Ошибка чтения BASE6", str(exc), parent=self)
            return

        if not rows:
            messagebox.showinfo("Пусто", f"В BASE6 нет данных по заказам: {', '.join(zaknums)}", parent=self)
            return

        self.materials = load_materials()
        self.formulas = load_formulas()
        harp_mode = self._selected_harp_mode()

        dec = decompose_base6_rows(
            rows, self.formulas, self.materials,
            harp_count=DEFAULT_HARP_COUNT,
            harp_slots=DEFAULT_HARP_SLOTS,
            harp_mode=harp_mode,
        )

        if dec.unknown:
            dlg = FormulaBreakdownDialog(self, dec.unknown, list(self.materials.keys()))
            self.wait_window(dlg)
            if dlg.result_rules is None:
                self.lbl_status.config(text="Раскрой отменен: новые формулы не разбиты.")
                return
            save_formula_rules(dlg.result_rules)
            self.formulas = load_formulas()
            dec = decompose_base6_rows(
                rows, self.formulas, self.materials,
                harp_count=DEFAULT_HARP_COUNT,
                harp_slots=DEFAULT_HARP_SLOTS,
                harp_mode=harp_mode,
            )

        self.igu_count = dec.igu_count
        self.igu_area_m2 = dec.igu_area_m2
        self.sandwich_count = dec.sandwich_count
        self.sandwich_area_m2 = dec.sandwich_area_m2
        self.used_harp_slots = dec.used_harp_slots
        self.max_harp_no = dec.max_harp_no
        self.spacers_list = dec.spacers
        self.skipped_list = dec.skipped
        self.is_saved_state = False
        self.saved_at_str = ""

        by_batch: dict[str, list[CutItem]] = defaultdict(list)
        self.base_code_by_batch.clear()
        for uid, p in enumerate(dec.pieces, start=1):
            self.base_code_by_batch[p.batch_code] = p.base_code
            by_batch[p.batch_code].append(
                CutItem(
                    uid=uid, w=p.w, h=p.h, code=p.batch_code,
                    zaknum=p.zaknum, konnum=p.konnum, rama_id=p.rama_id,
                    spname=p.spname, layer=p.layer, color_name=p.color_name,
                    igu_uid=p.igu_uid, harp_no=p.harp_no, harp_slot=p.harp_slot,
                    harp_label=p.harp_label, is_sandwich=p.is_sandwich,
                )
            )

        self.active_result_by_batch.clear()
        self.all_results_by_batch.clear()
        self.last_zaknums = zaknums
        self.tv_live.delete(*self.tv_live.get_children())

        self.right_nb.select(self.tab_live)
        self.update_idletasks()

        method_key = self._selected_method_key()
        errors: list[str] = []

        print("\n" + "=" * 112)
        print(
            f"РАСКРОЙ СТЕКЛА И СЭНДВИЧА | Заявка №{self.active_raskroi_num or '-'} | "
            f"Заказы: {', '.join(zaknums)} | СП: {self.igu_count} шт. ({self.igu_area_m2:.2f} м²)"
        )
        print(
            f"{'Материал / Цвет':<22} | {'Вид раскроя':<34} | {'Лист.':>5} | "
            f"{'Отх.чист%':>9} | {'С дел.ост%':>10} | {'Ост.м2':>6} | {'Резов':>5}"
        )
        print("-" * 112)

        sorted_batches = sorted(
            by_batch.keys(),
            key=lambda b: (self.materials[self.base_code_by_batch[b]].is_sandwich, b),
        )

        for batch_code in sorted_batches:
            items = by_batch[batch_code]
            base_code = self.base_code_by_batch[batch_code]
            mp = self.materials[base_code]
            self.lbl_status.config(text=f"Идет раскрой: {batch_code} ({len(items)} шт.)...", foreground="#1e3a8a")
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

                best_iid = live_row_ids.get(best.method_key)
                if best_iid:
                    self.tv_live.set(best_iid, "mark", "★ Лучший")
                    self.tv_live.item(best_iid, tags=("best",))
                self.update()

                for r in all_res:
                    star = " ★" if r.is_best else ""
                    print(
                        f"{batch_code:<22} | {r.method_name:<34} | {r.sheets_count:5d} | "
                        f"{r.waste_clean_pct:8.2f}% | {r.waste_with_rem_pct:9.2f}% | "
                        f"{r.remnants_area_m2:6.2f} | {r.cuts_count:5d}{star}"
                    )
            except Exception as exc:
                errors.append(f"{batch_code}: {exc}")

        print("=" * 112)
        self._populate_all_views()
        self.right_nb.select(self.tab_map)

        if dec.harp_overflow:
            messagebox.showwarning(
                "Превышена емкость 2 арф",
                f"Занято мест: {dec.used_harp_slots} из {DEFAULT_HARP_COUNT * DEFAULT_HARP_SLOTS} "
                f"(2 арфы × {DEFAULT_HARP_SLOTS} мест).\n"
                f"Стеклопакетам сверх 120 мест присвоена Арфа №{dec.max_harp_no} (следующий цикл).",
                parent=self,
            )
        if errors:
            messagebox.showwarning("Предупреждения раскроя", "\n".join(errors), parent=self)

    def _save_cutting(self) -> None:
        """Сохраняет раскрой СП с фиксацией выбранных способов, арф, карт и дистанций под «Задания в цех»."""
        if not self.active_result_by_batch:
            messagebox.showwarning("Нет раскроя", "Сначала выполните раскрой стекла.", parent=self)
            return

        rnum = self.active_raskroi_num
        if not rnum:
            resolved, found = resolve_raskroi_num_for_orders(self.last_zaknums)
            if resolved:
                rnum = resolved
            else:
                msg = (
                    "Не удалось однозначно сопоставить заказы с сохраненным раскроем ПВХ (CCALC.RASKROI).\n"
                    f"Найденные № раскроев ПВХ: {', '.join(found) if found else 'нет'}.\n\n"
                    "Укажите Заявку № в списке или убедитесь, что заказы привязаны к одной заявке в LIST1."
                )
                messagebox.showwarning("Нет привязки к раскрою ПВХ", msg, parent=self)
                return

        methods_summary = "\n".join(
            f"  • {b_code}: {res.method_name} ({res.sheets_count} л., чист. отх. {res.waste_clean_pct:.1f}%)"
            for b_code, res in sorted(self.active_result_by_batch.items())
        )
        if not messagebox.askyesno(
            "Сохранение раскроя стекла",
            f"Сохранить раскрой СП для Заявки № {rnum}?\n"
            f"СП: {self.igu_count} шт. ({self.igu_area_m2:.2f} м²) | "
            f"Дистанций: {len(self.spacers_list)} рамок | Арфы: {self.used_harp_slots} мест\n\n"
            f"Зафиксированные способы раскроя:\n{methods_summary}",
            parent=self,
        ):
            return

        try:
            save_glass_raskroi_to_db(
                raskroi_num=rnum,
                zaknums=self.last_zaknums,
                active_result_by_batch=self.active_result_by_batch,
                base_code_by_batch=self.base_code_by_batch,
                spacers=self.spacers_list,
                igu_count=self.igu_count,
                igu_area_m2=self.igu_area_m2,
                sandwich_count=self.sandwich_count,
                sandwich_area_m2=self.sandwich_area_m2,
                harp_mode=self._selected_harp_mode(),
                harp_slots=DEFAULT_HARP_SLOTS,
                used_harp_slots=self.used_harp_slots,
                max_harp_no=self.max_harp_no,
            )
            self.active_raskroi_num = rnum
            self.is_saved_state = True
            self.saved_at_str = datetime.now().strftime("%d.%m.%Y %H:%M")

            # Обновляем метку '✓' в выпадающем списке без сброса текущего экрана
            self.batches = get_profile_raskroi_batches(limit=150)
            self._batch_by_label = {}
            labels = ["Нет"]
            sel_lbl = "Нет"
            for b in self.batches:
                lbl = f"{'✓ ' if b.glass_saved else ''}№ {b.raskroi_num} ({b.order_count} зак.: {', '.join(b.zaknums[:3])}{'...' if b.order_count > 3 else ''})"
                labels.append(lbl)
                self._batch_by_label[lbl] = b
                if b.raskroi_num == rnum:
                    sel_lbl = lbl
            self.cb_batch["values"] = labels
            self.v_batch.set(sel_lbl)

            self._update_status_bar()
            messagebox.showinfo(
                "Сохранено",
                f"Раскрой стекла для Заявки № {rnum} успешно сохранен!\n"
                f"• Зафиксированы способы раскроя в CCALC.RASKROI;\n"
                f"• Выгружены карты листов, адреса арф и {len(self.spacers_list)} дистанционных рамок "
                f"для печати в разделе «Задания в цех».",
                parent=self,
            )
        except Exception as exc:
            messagebox.showerror("Ошибка сохранения в БД", str(exc), parent=self)

    def _update_status_bar(self) -> None:
        tot_area = tot_used = tot_rem = tot_sheets = tot_pcs = 0
        for res in self.active_result_by_batch.values():
            tot_sheets += res.sheets_count
            tot_pcs += res.pieces_count
            tot_area += sum(p.total_area for p in res.plans)
            tot_used += sum(p.used_area for p in res.plans)
            tot_rem += sum(p.remnant_area for p in res.plans)

        tot_w_rem = ((tot_area - tot_used) / tot_area * 100.0) if tot_area else 0.0
        tot_w_clean = (max(0, tot_area - tot_used - tot_rem) / tot_area * 100.0) if tot_area else 0.0

        sd_part = f" | Сэндв.: {self.sandwich_count} шт. ({self.sandwich_area_m2:.2f} м²)" if self.sandwich_count else ""
        cap = DEFAULT_HARP_COUNT * DEFAULT_HARP_SLOTS
        harp_part = f" | Арфы: {self.used_harp_slots}/{cap}"
        if self.max_harp_no > DEFAULT_HARP_COUNT:
            harp_part += f" (⚠ Арф: {self.max_harp_no})"

        save_part = (
            f" | ✅ СОХРАНЕНО №{self.active_raskroi_num} ({self.saved_at_str})"
            if self.is_saved_state
            else (f" | ● НЕ СОХРАНЕНО (ПВХ №{self.active_raskroi_num})" if self.active_raskroi_num else " | ● НЕ СОХРАНЕНО")
        )

        self.lbl_status.config(
            text=(
                f"ИТОГО ({len(self.last_zaknums)} зак.) | "
                f"СП: {self.igu_count} шт. ({self.igu_area_m2:.2f} м²){sd_part} | "
                f"Заготовок: {tot_pcs} шт. | Листов: {tot_sheets}{harp_part} | "
                f"Отх. чист.: {tot_w_clean:.2f}% | С дел. ост.: {tot_w_rem:.2f}% | "
                f"Ост.: {tot_rem / 1_000_000:.2f} м²{save_part}"
            ),
            foreground="#b91c1c" if self.max_harp_no > DEFAULT_HARP_COUNT else ("#15803d" if self.is_saved_state else "#1e3a8a"),
        )

    def _populate_all_views(self) -> None:
        self.tv_mats.delete(*self.tv_mats.get_children())
        self.tv_skip.delete(*self.tv_skip.get_children())

        for batch_code in sorted(
            self.active_result_by_batch.keys(),
            key=lambda b: (self.materials.get(self.base_code_by_batch.get(b, b), MaterialParam("", "", 0, 0, 0, 0, True, 0, False)).is_sandwich, b),
        ):
            res = self.active_result_by_batch[batch_code]
            parts = res.method_name.split(" ")
            short_m = f"{parts[0]} {parts[1]}" if len(parts) >= 2 else res.method_name
            self.tv_mats.insert(
                "", tk.END, iid=batch_code,
                values=(
                    batch_code, res.pieces_count, res.sheets_count,
                    f"{res.waste_clean_pct:.1f}%", f"{res.waste_with_rem_pct:.1f}%", short_m,
                ),
            )

        for sk in self.skipped_list:
            self.tv_skip.insert(
                "", tk.END,
                values=(sk.zaknum, sk.konnum, sk.spname, f"{sk.l_mm}×{sk.h_mm}", sk.kolvo, sk.reason),
            )

        self._update_status_bar()
        self._rebuild_items_spacers_remnants_tabs()

        children = self.tv_mats.get_children()
        if children:
            self.tv_mats.selection_set(children[0])
            self._on_mat_select()
        else:
            self.current_batch = None
            self.current_sheet_idx = 0
            self._redraw_canvas()

    def _rebuild_items_spacers_remnants_tabs(self) -> None:
        self.tv_items.delete(*self.tv_items.get_children())
        self.tv_rems.delete(*self.tv_rems.get_children())
        self.tv_spacers.delete(*self.tv_spacers.get_children())

        for batch_code, res in self.active_result_by_batch.items():
            for pl in res.plans:
                for p in pl.placements:
                    it = p.item
                    harp_txt = f"А{it.harp_no}" if it.harp_no > 0 else "Сэндв."
                    slot_txt = f"{it.harp_slot:02d}" if it.harp_slot > 0 else "—"
                    igu_txt = str(it.igu_uid) if it.igu_uid > 0 else "—"
                    self.tv_items.insert(
                        "", tk.END,
                        values=(
                            batch_code, pl.sheet_idx, harp_txt, slot_txt, igu_txt,
                            it.zaknum, it.konnum, it.layer,
                            f"{it.w}×{it.h}", "↻" if p.rotated else "", it.spname,
                        ),
                    )
                for r in pl.remnants:
                    self.tv_rems.insert(
                        "", tk.END,
                        values=(batch_code, pl.sheet_idx, f"{r.w} × {r.h}", f"{r.w * r.h / 1_000_000:.2f}"),
                    )

        # Заполняем вкладку дистанционных рамок и считаем расход по типам рамок
        spacer_meters: dict[str, float] = defaultdict(float)
        spacer_counts: Counter[str] = Counter()
        for sp in self.spacers_list:
            spacer_meters[sp.spacer_code] += sp.perimeter_mm / 1000.0
            spacer_counts[sp.spacer_code] += 1
            self.tv_spacers.insert(
                "", tk.END,
                values=(
                    sp.igu_uid, sp.harp_label, sp.zaknum, sp.konnum, sp.chamber_no,
                    sp.spacer_code, "Да" if sp.is_warm_edge else "",
                    f"{sp.igu_w_mm}×{sp.igu_h_mm}", sp.perimeter_mm, sp.spname,
                ),
            )
        if spacer_counts:
            parts = [f"{code}: {spacer_counts[code]} шт. ({spacer_meters[code]:.1f} пог.м)" for code in sorted(spacer_counts.keys())]
            self.lbl_spacers_summary.config(text=f"Всего рамок: {len(self.spacers_list)} шт.  |  " + "  •  ".join(parts))
        else:
            self.lbl_spacers_summary.config(text="Дистанционные рамки не требуются (нет стеклопакетов в раскрое).")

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
        if not self.current_batch:
            return
        sel = self.tv_cmp_cur.selection()
        if not sel:
            return
        m_key = sel[0]
        for r in self.all_results_by_batch.get(self.current_batch, []):
            if r.method_key == m_key:
                if self.active_result_by_batch[self.current_batch].method_key != m_key:
                    self.is_saved_state = False
                self.active_result_by_batch[self.current_batch] = r
                self.current_sheet_idx = 0
                parts = r.method_name.split(" ")
                short_m = f"{parts[0]} {parts[1]}" if len(parts) >= 2 else r.method_name
                self.tv_mats.item(
                    self.current_batch,
                    values=(
                        self.current_batch, r.pieces_count, r.sheets_count,
                        f"{r.waste_clean_pct:.1f}%", f"{r.waste_with_rem_pct:.1f}%", short_m,
                    ),
                )
                for rr in self.all_results_by_batch[self.current_batch]:
                    mk = "★ Лучший" if rr.is_best else ""
                    if rr.method_key == r.method_key:
                        mk = (mk + " [акт.]").strip()
                    self.tv_cmp_cur.set(rr.method_key, "mark", mk)
                self._update_status_bar()
                self._rebuild_items_spacers_remnants_tabs()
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

        self.canvas.create_rectangle(
            tx(0), ty(plan.sheet_h), tx(plan.sheet_w), ty(0),
            fill="#e2e8f0", outline="#334155", width=2,
        )
        self.canvas.create_text(
            tx(plan.sheet_w / 2), ty(plan.sheet_h) - 14,
            text=f"{plan.sheet_w} мм", font=("Segoe UI", 9, "bold"), fill="#334155",
        )
        self.canvas.create_text(
            tx(0) - 18, ty(plan.sheet_h / 2),
            text=f"{plan.sheet_h}", font=("Segoe UI", 9, "bold"), fill="#334155", angle=90,
        )

        tr = plan.trim_mm
        self.canvas.create_rectangle(
            tx(tr), ty(plan.sheet_h - tr), tx(plan.sheet_w - tr), ty(tr),
            fill="#ffffff", outline="#94a3b8", dash=(4, 2),
        )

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
            harp_str = p.item.harp_label or ""
            if pw_px > 62 and ph_px > 48:
                txt = f"{p.w}×{p.h}{rot_mark}\n№{p.item.zaknum}/{p.item.konnum}\n[{harp_str}]"
                tid = self.canvas.create_text(
                    (x1 + x2) / 2, (y1 + y2) / 2,
                    text=txt, font=("Segoe UI", 8, "bold"), fill="#0f172a", justify=tk.CENTER,
                )
                self._canvas_item_map[tid] = p
            elif pw_px > 46 and ph_px > 28:
                txt = f"{p.w}×{p.h}{rot_mark}\n[{harp_str}]"
                tid = self.canvas.create_text(
                    (x1 + x2) / 2, (y1 + y2) / 2,
                    text=txt, font=("Segoe UI", 7, "bold"), fill="#0f172a", justify=tk.CENTER,
                )
                self._canvas_item_map[tid] = p
            elif pw_px > 32 and ph_px > 16:
                tid = self.canvas.create_text(
                    (x1 + x2) / 2, (y1 + y2) / 2,
                    text=harp_str or f"{p.w}×{p.h}", font=("Segoe UI", 7), fill="#0f172a",
                )
                self._canvas_item_map[tid] = p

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
        harp_info = (
            f"Арфа: №{it.harp_no} | Место: {it.harp_slot:02d} ({it.harp_label}) | СП №{it.igu_uid}"
            if it.harp_no > 0
            else "Хранение: Сэндвич-панель (без арфы)"
        )
        self.lbl_detail.config(
            text=(
                f"{harp_info}\n"
                f"Заказ: {it.zaknum} | Конструкция: {it.konnum} | Слой: {it.layer}{col_str}\n"
                f"Размер L×H: {it.w} × {it.h} мм | Поворот: {'Да (90°)' if placed.rotated else 'Нет'}\n"
                f"На листе: X={placed.x}, Y={placed.y} ({placed.w}×{placed.h})\n"
                f"SPNAME: {it.spname}"
            )
        )

    def _print_report(self) -> None:
        if not self.active_result_by_batch:
            messagebox.showinfo("Нет данных", "Сначала выполните раскрой.", parent=self)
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

        sp_agg_cnt: Counter[str] = Counter()
        sp_agg_m: dict[str, float] = defaultdict(float)
        for sp in self.spacers_list:
            sp_agg_cnt[sp.spacer_code] += 1
            sp_agg_m[sp.spacer_code] += sp.perimeter_mm / 1000.0
        spacer_summary_rows = [
            f"<tr><td align='center'><b>{code}</b></td><td align='center'>{sp_agg_cnt[code]}</td>"
            f"<td align='center'>{sp_agg_m[code]:.2f} пог.м</td></tr>"
            for code in sorted(sp_agg_cnt.keys())
        ]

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
<title>Отчет по раскрою стекла №{self.active_raskroi_num or '-'} — {now_str}</title>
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
<h2>Отчет по раскрою стекла и сэндвича — Заявка № {self.active_raskroi_num or '-'} ({now_str})</h2>
<p><b>Заказы ({len(self.last_zaknums)}):</b> {', '.join(self.last_zaknums)}<br>
<b>Стеклопакеты:</b> {self.igu_count} шт. ({self.igu_area_m2:.2f} м²) |
<b>Сэндвич:</b> {self.sandwich_count} шт. ({self.sandwich_area_m2:.2f} м²) |
<b>Арфы (2×60):</b> занято {self.used_harp_slots} мест</p>
<h3>1. Итоговая сводка (выбранные способы)</h3>
<table>
<tr><th>Материал / Цвет</th><th>Выбранный способ</th><th>Заготовок</th><th>Листов</th>
<th>Отходы чистые %<br>(без дел. ост.)</th><th>Отходы с дел. ост. %<br>(общие)</th><th>Дел. ост.</th><th>Резов</th></tr>
{''.join(summary_rows)}
<tr class="tot"><td colspan="2">ИТОГО ПО ПАРТИИ</td><td align="center">{tot_pcs}</td><td align="center">{tot_sh}</td>
<td align="center">{tot_w_clean:.2f}%</td><td align="center">{tot_w_rem:.2f}%</td>
<td align="center">{tot_rem/1_000_000:.2f} м²</td><td></td></tr>
</table>
<h3>2. Потребность в дистанционной рамке</h3>
<table style="width:50%;">
<tr><th>Тип рамки</th><th>Кол-во рамок (шт.)</th><th>Суммарный периметр</th></tr>
{''.join(spacer_summary_rows) if spacer_summary_rows else '<tr><td colspan="3" align="center">Нет дистанционных рамок</td></tr>'}
</table>
<h3>3. Сравнение способов раскроя</h3>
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
    root = tk.Tk()
    root.title("Раскрой стекла и сэндвича (автономный тест)")
    root.geometry("1480x880")
    frame = RaskroyGlassFrame(root)
    frame.pack(fill=tk.BOTH, expand=True)
    root.mainloop()