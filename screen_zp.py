# -*- coding: utf-8 -*-
"""
Модуль 25: screen_zp.py (Версия 3.8 — вкладка «Все цеха» без Погрузки в «ЗП Изделия» с привязкой ЗП № из «ЗП сейчас»)
Экран раздела «ЗП» (ZPFrame) для ERP управления производством ПВХ.
Изменения v1.5:
  - Строка автосуммы «СУММА» вынесена в отдельный закреплённый внизу таблицы виджет
    `tree_totals` (всегда видна при вертикальной прокрутке, синхронизируется с основной
    таблицей по горизонтальному скроллу и ширине столбцов).
  - Москитные сетки отображаются раздельно: «М/С окн шт» и «М/С дв шт».
  - Переделки и нестандарт ПВХ/СП отображаются и редактируются в штуках (`шт.`).
"""

import re
import threading
from datetime import date, datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

from access_table_menu import eval_column_filter, format_filter_short, merge_column_filter, show_access_cell_menu, show_base3_materials_dialog
from config_db import MIN_SHIP_DATE, parse_db_date, format_date_obj, clean_str, ToolTip
import zp_engine as ze
import zp_izdel_engine as zie

try:
    from construction_preview import ConstructionCanvas
except Exception:
    ConstructionCanvas = None

try:
    from construction_preview import fetch_order_constructions_geometry
except Exception:
    fetch_order_constructions_geometry = None


MANUAL_EDIT_COLS = {'NESTANDART_PVH', 'PEREDELKA_PVH', 'NESTANDART_SP', 'PEREDELKA_SP'}
TOTAL_ROW_IID = "zp_total_row"


class ExportByZpNumDialog(tk.Toplevel):
    """Выбор номера расчёта «ЗП №» для выгрузки полной ведомости в Excel."""

    def __init__(self, parent, zp_items, initial_zp_num="", on_export=None):
        super().__init__(parent)
        self.on_export = on_export
        self.label_to_num = {}

        self.title("Выгрузка расчёта в Excel по ЗП №")
        self.geometry("460x200")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        box = ttk.Frame(self, padding=14)
        box.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            box,
            text="Выберите номер расчёта ЗП для выгрузки в Excel:",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor=tk.W, pady=(0, 6))

        labels = []
        default_lbl = ""
        init_clean = clean_str(initial_zp_num)
        for it in zp_items:
            znum = it['zp_num']
            dt_s = format_date_obj(it['max_ship']) if it.get('max_ship') else "—"
            lbl = f"ЗП № {znum}  |  Заказов: {it['orders_cnt']}  |  Констр.: {it['rows_cnt']}  (до {dt_s})"
            labels.append(lbl)
            self.label_to_num[lbl] = znum
            if init_clean and znum == init_clean:
                default_lbl = lbl

        if not default_lbl and labels:
            default_lbl = labels[0]

        self.var_choice = tk.StringVar(value=default_lbl)
        self.cmb = ttk.Combobox(box, textvariable=self.var_choice, values=labels, state="readonly", width=56)
        self.cmb.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(
            box,
            text=(
                "В Excel попадут ВСЕ конструкции выбранного ЗП № (независимо от фильтров экрана):\n"
                "• Лист 1: список с суммами по всем столбцам от «Окна шт» и разбивкой «# белый» / «Цветной»\n"
                "• Лист 2: сводная ведомость по блоку «Окна шт — Штл. м» и остальным показателям"
            ),
            font=("Segoe UI", 8),
            foreground="#475569",
            justify=tk.LEFT,
        ).pack(anchor=tk.W, pady=(0, 12))

        btns = ttk.Frame(box)
        btns.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(btns, text="Отмена", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(
            btns, text="📊 Выгрузить в Excel...",
            bg="#15803d", fg="#ffffff", activebackground="#166534", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=4, cursor="hand2",
            command=self._confirm,
        ).pack(side=tk.RIGHT)

        self.bind("<Return>", lambda _e: self._confirm())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _confirm(self):
        zp_num = self.label_to_num.get(self.var_choice.get())
        if not zp_num:
            return
        cb = self.on_export
        self.destroy()
        if cb:
            cb(zp_num)


class ExcelMatchDialog(tk.Toplevel):
    """Окно предупреждения и отчёта при несоответствии списка заказов из Excel и таблицы ЗП."""

    def __init__(self, parent, filename, col_label, excel_total, matched_orders_cnt, matched_rows_cnt,
                 missing_in_db, hidden_by_filter, extra_in_table, already_numbered,
                 on_recalc_missing=None, on_show_hidden=None):
        super().__init__(parent)
        self.on_recalc_missing = on_recalc_missing
        self.on_show_hidden = on_show_hidden
        self.missing_in_db = list(missing_in_db or [])
        self.hidden_by_filter = list(hidden_by_filter or [])
        self.extra_in_table = list(extra_in_table or [])
        self.already_numbered = list(already_numbered or [])

        self.title("Сверка списка заказов из Excel — обнаружены несоответствия")
        self.geometry("760x560")
        self.minsize(600, 420)
        self.transient(parent)
        self.grab_set()

        hdr = tk.Frame(self, bg="#7c2d12", padx=12, pady=8)
        hdr.pack(side=tk.TOP, fill=tk.X)
        tk.Label(
            hdr,
            text=f"⚠ Файл: {filename}  (столбец: {col_label})",
            bg="#7c2d12", fg="#ffffff", font=("Segoe UI", 10, "bold"), anchor="w",
        ).pack(side=tk.TOP, fill=tk.X)
        tk.Label(
            hdr,
            text=(
                f"Заказов в Excel: {excel_total}   •   "
                f"Найдено и выделено в таблице: {matched_orders_cnt} ({matched_rows_cnt} констр.)   •   "
                f"Несвязанных из Excel: {len(self.missing_in_db) + len(self.hidden_by_filter)}"
            ),
            bg="#7c2d12", fg="#fed7aa", font=("Segoe UI", 9), anchor="w",
        ).pack(side=tk.TOP, fill=tk.X, pady=(2, 0))

        body = ttk.Frame(self, padding=10)
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.txt = tk.Text(body, font=("Consolas", 9), wrap="word", bg="#ffffff", fg="#0f172a", padx=8, pady=8)
        sb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        self.txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.txt.tag_configure("sec_err", font=("Segoe UI", 9, "bold"), foreground="#b91c1c")
        self.txt.tag_configure("sec_warn", font=("Segoe UI", 9, "bold"), foreground="#b45309")
        self.txt.tag_configure("sec_info", font=("Segoe UI", 9, "bold"), foreground="#1d4ed8")
        self.txt.tag_configure("item", font=("Consolas", 9), foreground="#0f172a")

        self._fill_report()
        self.txt.configure(state="disabled")

        bar = ttk.Frame(self, padding=(10, 8))
        bar.pack(side=tk.BOTTOM, fill=tk.X)

        ttk.Button(bar, text="📋 Копировать несвязанные", command=self._copy_unlinked).pack(side=tk.LEFT, padx=(0, 6))

        if self.missing_in_db and self.on_recalc_missing:
            tk.Button(
                bar,
                text=f"⚡ Пересчитать отсутствующие в БД ({len(self.missing_in_db)})",
                bg="#2563eb", fg="#ffffff", activebackground="#1d4ed8", activeforeground="#ffffff",
                font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=4, cursor="hand2",
                command=self._do_recalc_missing,
            ).pack(side=tk.LEFT, padx=4)

        if self.hidden_by_filter and self.on_show_hidden:
            ttk.Button(
                bar,
                text=f"👁 Сбросить фильтры и показать ({len(self.hidden_by_filter)})",
                command=self._do_show_hidden,
            ).pack(side=tk.LEFT, padx=4)

        ttk.Button(bar, text="Закрыть", command=self.destroy).pack(side=tk.RIGHT)
        self.bind("<Escape>", lambda _e: self.destroy())

    def _fill_report(self):
        if self.missing_in_db:
            self.txt.insert(
                tk.END,
                f"1. ИЗ EXCEL НЕ НАЙДЕНЫ В БАЗЕ CCALC.ZP (ещё не рассчитаны) — {len(self.missing_in_db)} шт.:\n",
                "sec_err",
            )
            for zk in self.missing_in_db:
                self.txt.insert(tk.END, f"   • {zk}\n", "item")
            self.txt.insert(tk.END, "\n")

        if self.hidden_by_filter:
            self.txt.insert(
                tk.END,
                f"2. ИЗ EXCEL ЕСТЬ В БАЗЕ CCALC.ZP, НО СКРЫТЫ ТЕКУЩИМИ ФИЛЬТРАМИ — {len(self.hidden_by_filter)} шт.:\n",
                "sec_warn",
            )
            for zk, info in self.hidden_by_filter:
                zps = f" (ЗП №: {', '.join(info['zp_nums'])})" if info.get('zp_nums') else ""
                self.txt.insert(tk.END, f"   • {zk} — {info.get('rows_cnt', 0)} констр.{zps}\n", "item")
            self.txt.insert(tk.END, "\n")

        if self.already_numbered:
            self.txt.insert(
                tk.END,
                f"3. ВНИМАНИЕ: СРЕДИ ВЫДЕЛЕННЫХ ИЗ EXCEL УЖЕ ЕСТЬ ПРОНУМЕРОВАННЫЕ ЗАКАЗЫ — {len(self.already_numbered)} шт.:\n",
                "sec_warn",
            )
            for zk, zp_list in self.already_numbered:
                self.txt.insert(tk.END, f"   • {zk}  →  уже присвоен ЗП №: {', '.join(zp_list)}\n", "item")
            self.txt.insert(tk.END, "\n")

        if self.extra_in_table:
            self.txt.insert(
                tk.END,
                f"4. ЕСТЬ В ТЕКУЩЕЙ ТАБЛИЦЕ ЗП, НО ОТСУТСТВУЮТ В ФАЙЛЕ EXCEL — {len(self.extra_in_table)} шт.:\n",
                "sec_info",
            )
            shown = self.extra_in_table[:100]
            self.txt.insert(tk.END, "   " + ", ".join(shown) + "\n", "item")
            if len(self.extra_in_table) > 100:
                self.txt.insert(tk.END, f"   ... и ещё {len(self.extra_in_table) - 100} заказов.\n", "item")

    def _copy_unlinked(self):
        lines = []
        if self.missing_in_db:
            lines.append("Нет в CCALC.ZP:")
            lines.extend(self.missing_in_db)
        if self.hidden_by_filter:
            lines.append("Скрыты фильтрами:")
            lines.extend(zk for zk, _ in self.hidden_by_filter)
        if not lines and self.extra_in_table:
            lines.append("Нет в Excel:")
            lines.extend(self.extra_in_table)
        text = "\n".join(lines)
        if text:
            self.clipboard_clear()
            self.clipboard_append(text)
            messagebox.showinfo("Скопировано", "Список несвязанных заказов скопирован в буфер обмена.", parent=self)

    def _do_recalc_missing(self):
        zaks = list(self.missing_in_db)
        cb = self.on_recalc_missing
        self.destroy()
        if cb and zaks:
            cb(zaks)

    def _do_show_hidden(self):
        cb = self.on_show_hidden
        self.destroy()
        if cb:
            cb()


class ZPRulesDialog(tk.Toplevel):
    """Редактор справочника правил сопоставления CCALC.ZP_RULES."""

    def __init__(self, parent, on_saved=None):
        super().__init__(parent)
        self.on_saved = on_saved
        self.title("Справочник правил расчёта ЗП (CCALC.ZP_RULES)")
        self.geometry("1120x620")
        self.minsize(880, 480)
        self.transient(parent)
        self.grab_set()

        self.rules_by_code = {}
        self._build_ui()
        self._reload()

    def _build_ui(self):
        top = ttk.Frame(self, padding=(10, 8))
        top.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(
            top,
            text="Правила разделяются символом «|» (ИЛИ). После изменения сохраните правило и нажмите «Пересчитать».",
            font=("Segoe UI", 9, "bold"),
            foreground="#334155",
        ).pack(side=tk.LEFT)
        ttk.Button(top, text="🔄 Сбросить к умолчаниям", command=self._reset_defaults).pack(side=tk.RIGHT)

        form = ttk.LabelFrame(self, text="Редактирование выбранного правила", padding=10)
        form.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=8)
        form.columnconfigure(1, weight=2)
        form.columnconfigure(3, weight=2)

        mid = ttk.Frame(self, padding=(10, 0))
        mid.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols = ("field_code", "source_table", "match_type", "pattern_text", "exclude_text", "is_active", "comment_text")
        self.tree = ttk.Treeview(mid, columns=cols, show="headings", selectmode="browse")
        headers = [
            ("field_code",   "Код поля",        145, tk.W),
            ("source_table", "Источник",        100, tk.CENTER),
            ("match_type",   "Тип",             135, tk.CENTER),
            ("pattern_text", "Маска / артикул", 250, tk.W),
            ("exclude_text", "Исключения",      180, tk.W),
            ("is_active",    "Вкл",              42, tk.CENTER),
            ("comment_text", "Комментарий",     230, tk.W),
        ]
        for cid, title, w, anc in headers:
            self.tree.heading(cid, text=title)
            self.tree.column(cid, width=w, anchor=anc, stretch=(cid in ("pattern_text", "comment_text")))

        sb_y = ttk.Scrollbar(mid, orient=tk.VERTICAL, command=self.tree.yview)
        sb_x = ttk.Scrollbar(mid, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        self.var_code = tk.StringVar()
        self.var_src = tk.StringVar(value="BASE3")
        self.var_type = tk.StringVar(value="MATNAME_CONTAINS")
        self.var_pat = tk.StringVar()
        self.var_exc = tk.StringVar()
        self.var_comm = tk.StringVar()
        self.var_act = tk.BooleanVar(value=True)

        ttk.Label(form, text="Код поля:").grid(row=0, column=0, sticky=tk.W, padx=(0, 6), pady=3)
        ttk.Entry(form, textvariable=self.var_code, state="readonly", width=22).grid(row=0, column=1, sticky=tk.W, pady=3)

        ttk.Label(form, text="Тип / Источник:").grid(row=0, column=2, sticky=tk.W, padx=(12, 6), pady=3)
        sub = ttk.Frame(form)
        sub.grid(row=0, column=3, sticky=tk.W, pady=3)
        ttk.Combobox(
            sub, textvariable=self.var_src,
            values=("BASE3", "BASE6", "BASE7", "BASE8", "BASE10", "BASE14", "GLASS_FORMULAS"),
            width=14, state="readonly"
        ).pack(side=tk.LEFT)
        ttk.Combobox(
            sub, textvariable=self.var_type,
            values=("MATNAME_CONTAINS", "NORM_CONTAINS", "MATART_EXACT", "COLOR_CONTAINS", "COLOR_EXACT", "GLASS_EXACT"),
            width=19, state="readonly"
        ).pack(side=tk.LEFT, padx=6)
        ttk.Checkbutton(sub, text="Активно", variable=self.var_act).pack(side=tk.LEFT, padx=6)

        ttk.Label(form, text="Маска (через |):").grid(row=1, column=0, sticky=tk.W, padx=(0, 6), pady=3)
        ttk.Entry(form, textvariable=self.var_pat).grid(row=1, column=1, sticky=tk.EW, pady=3)

        ttk.Label(form, text="Исключения (через |):").grid(row=1, column=2, sticky=tk.W, padx=(12, 6), pady=3)
        ttk.Entry(form, textvariable=self.var_exc).grid(row=1, column=3, sticky=tk.EW, pady=3)

        ttk.Label(form, text="Комментарий:").grid(row=2, column=0, sticky=tk.W, padx=(0, 6), pady=3)
        ttk.Entry(form, textvariable=self.var_comm).grid(row=2, column=1, columnspan=2, sticky=tk.EW, pady=3)

        btns = ttk.Frame(form)
        btns.grid(row=2, column=3, sticky=tk.E, pady=3)
        ttk.Button(btns, text="💾 Сохранить правило", command=self._save_current).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="Закрыть", command=self.destroy).pack(side=tk.LEFT)

    def _reload(self, select_code=None):
        try:
            self.rules_by_code = ze.load_zp_rules()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить ZP_RULES:\n{e}", parent=self)
            return
        self.tree.delete(*self.tree.get_children())
        for code, r in self.rules_by_code.items():
            self.tree.insert(
                "", tk.END, iid=code,
                values=(
                    code, r.get('source_table', ''), r.get('match_type', ''),
                    r.get('pattern_text', ''), r.get('exclude_text', ''),
                    "Да" if int(r.get('is_active', 1)) else "Нет",
                    r.get('comment_text', ''),
                )
            )
        target = select_code if (select_code and self.tree.exists(select_code)) else (
            self.tree.get_children()[0] if self.tree.get_children() else None
        )
        if target:
            self.tree.selection_set(target)
            self._on_select()

    def _on_select(self, _event=None):
        sel = self.tree.selection()
        if not sel:
            return
        r = self.rules_by_code.get(sel[0])
        if not r:
            return
        self.var_code.set(r.get('field_code', ''))
        self.var_src.set(r.get('source_table', 'BASE3'))
        self.var_type.set(r.get('match_type', 'MATNAME_CONTAINS'))
        self.var_pat.set(r.get('pattern_text', ''))
        self.var_exc.set(r.get('exclude_text', ''))
        self.var_comm.set(r.get('comment_text', ''))
        self.var_act.set(bool(int(r.get('is_active', 1))))

    def _save_current(self):
        code = self.var_code.get().strip()
        if not code:
            return
        try:
            ze.save_zp_rule(
                field_code=code,
                source_table=self.var_src.get().strip(),
                match_type=self.var_type.get().strip(),
                pattern_text=self.var_pat.get().strip(),
                exclude_text=self.var_exc.get().strip(),
                is_active=1 if self.var_act.get() else 0,
                comment_text=self.var_comm.get().strip(),
            )
            self._reload(select_code=code)
            if self.on_saved:
                self.on_saved()
        except Exception as e:
            messagebox.showerror("Ошибка сохранения", str(e), parent=self)

    def _reset_defaults(self):
        if not messagebox.askyesno("Сброс правил", "Вернуть все правила ZP_RULES к значениям по умолчанию?", parent=self):
            return
        try:
            ze.reset_zp_rules_to_defaults()
            self._reload()
            if self.on_saved:
                self.on_saved()
        except Exception as e:
            messagebox.showerror("Ошибка сброса", str(e), parent=self)


FILTERABLE_COLS = {"ZP_NUM", "ZAKNUM", "DATE_ZAY", "DATE_SHIP"}
DATE_FILTER_COLS = {"DATE_ZAY", "DATE_SHIP"}
EMPTY_FILTER_LBL = "(Пусто)"


class ZPConstructionsTab(ttk.Frame):
    """Вкладка 1: «ЗП Конструкции» (без изменений)."""

    def __init__(self, parent, on_back_to_vybor=None, orders_provider=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.orders_provider = orders_provider

        self.orders_dates_map = {}  # {zaknum: {"date_ship": date|None, "date_zay": date|None}}
        self.orders_ship_map = {}   # {zaknum: date_ship_obj_or_None}
        self.orders_zay_map = {}    # {zaknum: date_zay_obj_or_None}
        self._drag_anchor_iid = None
        self.rows_all = []          # все строки CCALC.ZP по заказам из «Заказы»
        self.rows_displayed = []    # строки после применения фильтров по столбцам
        self.row_by_iid = {}
        self.context_selected_zaknums = []

        self.column_filters = {}    # {col_id: {"op": ..., "value": ..., "raw": ..., "label": ...}}
        self._filter_popup = None

        self.sort_col = "DATE_ZAY"
        self.sort_desc = True
        self._busy = False
        self._inline_entry = None
        self._loaded_once = False
        self._pending_excel_orders = None
        self._syncing_x = False
        self._read_only = False
        self._empty_checked_zaks = set()  # заказы без конструкций в BASE4/BASE7 (чтобы не пересчитывать по кругу)

        self._build_ui()

    @staticmethod
    def _bind_tooltip(widget, text):
        tip = ToolTip(widget)
        widget.bind("<Enter>", lambda e: tip.show_at(text, e.x_root, e.y_root))
        widget.bind("<Leave>", lambda _e: tip.hide())

    def _build_ui(self):
        # 1. Единая объединённая панель инструментов (бывшие 3-я и 4-я строки)
        top = ttk.Frame(self, padding=(8, 6, 8, 4))
        top.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            btn_back = ttk.Button(top, text="← Заказы", command=self.on_back_to_vybor)
            btn_back.pack(side=tk.LEFT, padx=(0, 6))
            self._bind_tooltip(btn_back, "Вернуться на экран «Заказы»")

        ttk.Label(top, text="ЗП №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_assign_zp = tk.StringVar(value="")
        ent_assign = ttk.Entry(top, textvariable=self.var_assign_zp, width=8, font=("Segoe UI", 9, "bold"))
        ent_assign.pack(side=tk.LEFT, padx=(3, 2))
        ent_assign.bind("<Return>", lambda _e: self.assign_zp_num_to_selected())

        btn_next = ttk.Button(top, text="➕", width=3, command=self.fill_next_zp_num)
        btn_next.pack(side=tk.LEFT, padx=1)
        self._bind_tooltip(btn_next, "Предложить следующий свободный номер ЗП №")

        btn_assign = tk.Button(
            top, text="🏷 Присвоить",
            bg="#7c3aed", fg="#ffffff", activebackground="#6d28d9", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.assign_zp_num_to_selected,
        )
        btn_assign.pack(side=tk.LEFT, padx=(3, 2))
        self._bind_tooltip(btn_assign, "Присвоить указанный ЗП № выделенным строкам")

        btn_clear_zp = ttk.Button(top, text="🧹 Снять ЗП №", command=self.clear_zp_num_from_selected)
        btn_clear_zp.pack(side=tk.LEFT, padx=2)
        self._bind_tooltip(btn_clear_zp, "Очистить ЗП № у выделенных строк")

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        btn_excel_sel = tk.Button(
            top, text="📑 Из Excel",
            bg="#0284c7", fg="#ffffff", activebackground="#0369a1", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.select_orders_from_excel,
        )
        btn_excel_sel.pack(side=tk.LEFT, padx=2)
        self._bind_tooltip(btn_excel_sel, "Выделить заказы в таблице по списку из Excel")

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        self.btn_calc_sel = tk.Button(
            top, text="⚡ Пересчитать",
            bg="#2563eb", fg="#ffffff", activebackground="#1d4ed8", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.recalculate_selected_orders,
        )
        self.btn_calc_sel.pack(side=tk.LEFT, padx=2)
        self._bind_tooltip(self.btn_calc_sel, "Пересчитать выделенные заказы (с предупреждением для заказов с ЗП №)")

        self.btn_calc_all = tk.Button(
            top, text="⚡ Все",
            bg="#0f766e", fg="#ffffff", activebackground="#115e59", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=8, pady=3, cursor="hand2",
            command=self.recalculate_all_orders,
        )
        self.btn_calc_all.pack(side=tk.LEFT, padx=2)
        self._bind_tooltip(self.btn_calc_all, "Пересчитать заказы из «Заказы» (с защитой уже пронумерованных ЗП №)")

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        btn_refresh = ttk.Button(top, text="🔄", width=3, command=self._on_manual_refresh)
        btn_refresh.pack(side=tk.LEFT, padx=1)
        self._bind_tooltip(btn_refresh, "Обновить список из «Заказы» и пересчитать новые заказы")

        self.btn_reset_flt = ttk.Button(top, text="✕ Фильтры", command=self._reset_filters)
        self.btn_reset_flt.pack(side=tk.LEFT, padx=2)
        self._bind_tooltip(self.btn_reset_flt, "Сбросить все активные фильтры по столбцам")

        # Правая группа кнопок (бывшая правая часть 3-й строки)
        btn_rules = ttk.Button(top, text="⚙ Правила", command=self._open_rules)
        btn_rules.pack(side=tk.RIGHT, padx=2)
        self._bind_tooltip(btn_rules, "Редактор правил сопоставления CCALC.ZP_RULES")

        btn_exp_tbl = ttk.Button(top, text="📊 Таблица", command=self.export_excel)
        btn_exp_tbl.pack(side=tk.RIGHT, padx=2)
        self._bind_tooltip(btn_exp_tbl, "Экспортировать текущую отображаемую таблицу в Excel")

        btn_exp_zp = tk.Button(
            top, text="📊 Выгрузка по ЗП №",
            bg="#15803d", fg="#ffffff", activebackground="#166534", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.export_by_zp_num,
        )
        btn_exp_zp.pack(side=tk.RIGHT, padx=3)
        self._bind_tooltip(btn_exp_zp, "Выгрузить полную ведомость по выбранному ЗП № в Excel")

        # 2. Строка подсказки и активных фильтров
        hint = ttk.Frame(self, padding=(10, 1))
        hint.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(
            hint,
            text="ПКМ по ячейке — меню Access (чертёж, фильтры, сортировка)  |  ЛКМ по шапке — сортировка  |  2×клик по дате — день  |  2×клик «Нест./Перед.» — правка  |  Ctrl+A — все",
            foreground="#475569",
            font=("Segoe UI", 8, "italic"),
        ).pack(side=tk.LEFT)

        self.lbl_active_filters = ttk.Label(
            hint, text="", foreground="#1d4ed8", font=("Segoe UI", 8, "bold")
        )
        self.lbl_active_filters.pack(side=tk.RIGHT, padx=(8, 0))

        # 3. Нижние информационные панели упаковываем ДО таблицы
        self.lbl_status = ttk.Label(
            self, text="Модуль расчёта ЗП (v2.1) готов к работе",
            font=("Segoe UI", 9, "bold"), foreground="#1d4ed8", padding=(10, 3),
        )
        self.lbl_status.pack(side=tk.BOTTOM, fill=tk.X)

        self.lbl_totals = tk.Label(
            self, text="СУММА (0 констр.)",
            bg="#e2e8f0", fg="#0f172a", font=("Segoe UI", 9, "bold"),
            anchor="w", padx=10, pady=5,
        )
        self.lbl_totals.pack(side=tk.BOTTOM, fill=tk.X)

        # 4. Контейнер таблицы: основная прокручиваемая таблица + закреплённая внизу 1-строчная «СУММА»
        table_box = ttk.Frame(self, padding=(8, 4))
        table_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        col_ids = [c[0] for c in ze.ZP_DISPLAY_COLUMNS]

        self.sb_x = ttk.Scrollbar(table_box, orient=tk.HORIZONTAL, command=self._on_hscroll)
        self.sb_x.pack(side=tk.BOTTOM, fill=tk.X)

        totals_wrap = ttk.Frame(table_box)
        totals_wrap.pack(side=tk.BOTTOM, fill=tk.X)

        self.tree_totals = ttk.Treeview(
            totals_wrap, columns=col_ids, show="", height=1, selectmode="none", takefocus=0
        )
        self.tree_totals.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._totals_spacer = ttk.Frame(totals_wrap, width=17)
        self._totals_spacer.pack(side=tk.RIGHT, fill=tk.Y)

        main_wrap = ttk.Frame(table_box)
        main_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(main_wrap, columns=col_ids, show="headings", selectmode="extended")
        self.sb_y = ttk.Scrollbar(main_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=self.sb_y.set, xscrollcommand=self._on_tree_xscroll)
        self.tree_totals.configure(xscrollcommand=self._on_totals_xscroll)

        self.sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        for cid, title, w, fmt in ze.ZP_DISPLAY_COLUMNS:
            anc = tk.E if fmt in ("int", "f2", "f3") else (tk.CENTER if fmt in ("date", "zpnum") else tk.W)
            self.tree.heading(cid, text=title, command=lambda col=cid: self._sort_by(col))
            self.tree.column(cid, width=w, minwidth=46, anchor=anc, stretch=False)
            self.tree_totals.column(cid, width=w, minwidth=46, anchor=anc, stretch=False)

        self.tree_totals.tag_configure("total_row", background="#dbeafe", foreground="#0f172a", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.tag_configure("numbered", background="#ecfdf5")
        self.tree.tag_configure("locked", background="#fef9c3")

        self.tree.bind("<ButtonPress-1>", self._on_tree_button_press, add="+")
        self.tree.bind("<B1-Motion>", self._on_tree_drag_select, add="+")
        self.tree.bind("<ButtonRelease-1>", self._on_tree_button_release, add="+")
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.winfo_toplevel().bind("<Control-KeyPress>", self._on_global_ctrl_key, add="+")
        self.sb_y.bind("<Configure>", self._sync_totals_spacer, add="+")
        self.tree_totals.bind("<Button-1>", lambda _e: "break")

    # ================== СИНХРОНИЗАЦИЯ ЗАКРЕПЛЁННОЙ СТРОКИ «СУММА» ==================
    def _on_hscroll(self, *args):
        self.tree.xview(*args)
        self.tree_totals.xview(*args)

    def _on_tree_xscroll(self, first, last):
        self.sb_x.set(first, last)
        if not self._syncing_x:
            self._syncing_x = True
            try:
                self.tree_totals.xview_moveto(first)
            finally:
                self._syncing_x = False

    def _on_totals_xscroll(self, first, last):
        if not self._syncing_x:
            self._syncing_x = True
            try:
                self.sb_x.set(first, last)
                self.tree.xview_moveto(first)
            finally:
                self._syncing_x = False

    def _sync_totals_column_widths(self, _event=None):
        try:
            for cid, _t, _w, _fmt in ze.ZP_DISPLAY_COLUMNS:
                cur_w = self.tree.column(cid, option="width")
                if self.tree_totals.column(cid, option="width") != cur_w:
                    self.tree_totals.column(cid, width=cur_w)
            first, _last = self.tree.xview()
            self.tree_totals.xview_moveto(first)
        except tk.TclError:
            pass

    def _sync_totals_spacer(self, event=None):
        try:
            w = event.width if (event and event.width > 1) else self.sb_y.winfo_width()
            if w > 1:
                self._totals_spacer.configure(width=w)
        except tk.TclError:
            pass

    def set_readonly(self, read_only: bool):
        self._read_only = bool(read_only)

    # ================== СИНХРОНИЗАЦИЯ С ЭКРАНОМ «ЗАКАЗЫ» И ЗАГРУЗКА ==================
    def _resolve_orders_map(self, orders_source=None):
        """Собирает {zaknum: {'date_ship': date|None, 'date_zay': date|None}} по всем заказам из «Заказы»."""
        raw_orders = orders_source
        if raw_orders is None and callable(self.orders_provider):
            try:
                raw_orders = self.orders_provider()
            except Exception:
                raw_orders = None

        dates_map = {}
        if raw_orders:
            for item in raw_orders:
                if isinstance(item, dict):
                    zk = clean_str(item.get("zaknum") or item.get("ZAKNUM"))
                    if not zk:
                        continue
                    dt_ship = item.get("date_ship_obj")
                    if dt_ship is None and item.get("date_ship"):
                        dt_ship = parse_db_date(item.get("date_ship"))
                    dt_zay = item.get("date_zay_obj")
                    if dt_zay is None and item.get("date_zay"):
                        dt_zay = parse_db_date(item.get("date_zay"))
                    dates_map[zk] = {"date_ship": dt_ship, "date_zay": dt_zay}
                elif isinstance(item, str) and clean_str(item):
                    dates_map[clean_str(item)] = {"date_ship": None, "date_zay": None}
            if dates_map:
                return dates_map

        return ze.fetch_orders_like_zakazy()

    def _set_orders_maps(self, dates_map):
        self.orders_dates_map = dict(dates_map or {})
        self.orders_ship_map = {zk: info.get("date_ship") for zk, info in self.orders_dates_map.items()}
        self.orders_zay_map = {zk: info.get("date_zay") for zk, info in self.orders_dates_map.items()}

    def on_activate(self, selected_zaknums=None, orders_source=None):
        self.context_selected_zaknums = list(selected_zaknums or [])
        self._loaded_once = True
        self.reload_table(orders_source=orders_source, auto_calc_new=True, highlight_zaknums=self.context_selected_zaknums)
        if not self.var_assign_zp.get().strip():
            self.fill_next_zp_num(silent=True)

    def refresh_if_idle(self, remote_notice=""):
        if not self._loaded_once or self._busy:
            return
        self.reload_table(auto_calc_new=True)
        if remote_notice:
            self.lbl_status.configure(text=remote_notice, foreground="#1d4ed8")

    def _on_manual_refresh(self):
        if self._busy:
            return
        self._empty_checked_zaks.clear()
        self.reload_table(auto_calc_new=True)

    def _reset_filters(self):
        self.column_filters.clear()
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def reload_table(self, preserve_selection_ids=None, orders_source=None,
                     auto_calc_new=False, highlight_zaknums=None):
        try:
            self._set_orders_maps(self._resolve_orders_map(orders_source=orders_source))
        except Exception as e:
            messagebox.showerror("Ошибка загрузки списка заказов", str(e))
            return

        order_zaks = list(self.orders_dates_map.keys())
        if order_zaks and not self._read_only:
            try:
                ze.sync_order_dates(self.orders_dates_map)
            except Exception:
                pass

        try:
            if order_zaks:
                self.rows_all = ze.fetch_zp_rows_for_zaknums(order_zaks)
            else:
                self.rows_all = ze.fetch_zp_rows(date_from=MIN_SHIP_DATE)
        except Exception as e:
            messagebox.showerror("Ошибка чтения CCALC.ZP", str(e))
            return

        # Если у отдельных строк DATE_ZAY ещё пустое в БД (например, в режиме только просмотра) — подставляем из «Заказы» для отображения
        for r in self.rows_all:
            if r.get("DATE_ZAY") is None:
                zk = clean_str(r.get("ZAKNUM"))
                if zk in self.orders_zay_map and self.orders_zay_map[zk] is not None:
                    r["DATE_ZAY"] = self.orders_zay_map[zk]

        self._render_rows(preserve_selection_ids=preserve_selection_ids, highlight_zaknums=highlight_zaknums)

        # Вычисляем новые заказы (есть в «Заказы», но ещё отсутствуют в CCALC.ZP)
        existing_zaks_low = {clean_str(r.get("ZAKNUM")).lower() for r in self.rows_all if clean_str(r.get("ZAKNUM"))}
        new_zaks = [
            zk for zk in order_zaks
            if zk.lower() not in existing_zaks_low and zk.lower() not in self._empty_checked_zaks
        ]

        uniq_in_zp = len(existing_zaks_low)
        if auto_calc_new and new_zaks and not self._busy and not self._read_only:
            self._run_calc_async(
                sorted(new_zaks),
                date_ship_map={zk: self.orders_ship_map.get(zk) for zk in new_zaks},
                date_zay_map={zk: self.orders_zay_map.get(zk) for zk in new_zaks},
                is_auto_new=True,
                highlight_zaknums=highlight_zaknums,
            )
            return

        self.lbl_status.configure(
            text=(
                f"Заказов из «Заказы»: {len(order_zaks)}  |  Рассчитано: {uniq_in_zp} зак. ({len(self.rows_all)} констр.)"
                + (f"  |  Показано: {len(self.rows_displayed)}" if self.column_filters else "")
            ),
            foreground="#15803d",
        )

    def _selected_data_rows(self):
        return [
            self.row_by_iid[iid]
            for iid in self.tree.selection()
            if iid in self.row_by_iid
        ]

    # ================== КАСКАДНЫЕ ФИЛЬТРЫ ПО ЗАГОЛОВКАМ (ЗП №, ЗАКАЗ, ОТГРУЗКА) ==================
    @staticmethod
    def _natural_zp_key(val):
        s = clean_str(val)
        if not s:
            return (1, [])
        parts = [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r'(\d+)', s)]
        return (0, parts)

    def _row_matches_filters(self, row, exclude_col=None) -> bool:
        fmt_map = {c[0]: c[3] for c in ze.ZP_DISPLAY_COLUMNS}
        for col_id, flt in self.column_filters.items():
            if col_id == exclude_col:
                continue
            if col_id in DATE_FILTER_COLS:
                if not eval_column_filter(row.get(col_id), flt, col_type="date"):
                    return False
            elif fmt_map.get(col_id) in ("int", "f2", "f3"):
                if not eval_column_filter(row.get(col_id), flt, col_type="number"):
                    return False
            else:
                if not eval_column_filter(row.get(col_id), flt, col_type="text"):
                    return False
        return True

    def _get_rows_for_filter_choices(self, exclude_col):
        return [r for r in self.rows_all if self._row_matches_filters(r, exclude_col=exclude_col)]

    def _clear_column_filter(self, col_id):
        self.column_filters.pop(col_id, None)
        self._render_rows()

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
        source_rows = self._get_rows_for_filter_choices(col_id)

        container = ttk.Frame(dlg, padding=10)
        container.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            container, text=f"Фильтр по столбцу «{col_title}»", font=("Segoe UI", 10, "bold")
        ).pack(anchor=tk.W, pady=(0, 6))

        apply_fn = None

        # ---------- ФИЛЬТР ПО ДАТЕ (ДАТА ЗАЯВКИ / ОТГРУЗКА) ----------
        if col_id in DATE_FILTER_COLS:
            has_empty = any(parse_db_date(r.get(col_id)) is None for r in source_rows)
            date_objs = sorted(
                {parse_db_date(r.get(col_id)) for r in source_rows if parse_db_date(r.get(col_id)) is not None},
                reverse=True,
            )
            date_strs = [format_date_obj(d) for d in date_objs]
            list_keys = ([""] if has_empty else []) + date_strs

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
                state="readonly", width=20,
            )
            cmb_mode.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            body = ttk.Frame(container)
            body.pack(fill=tk.BOTH, expand=True)

            list_panel = ttk.Frame(body)
            check_vars = {}
            pre_selected = cur_flt["value"] if (cur_flt and cur_flt["op"] == "in") else None

            btns_sel = ttk.Frame(list_panel)
            btns_sel.pack(fill=tk.X, pady=(0, 4))
            ttk.Button(btns_sel, text="Все", width=6, command=lambda: [v.set(True) for v in check_vars.values()]).pack(side=tk.LEFT)
            ttk.Button(btns_sel, text="Снять", width=7, command=lambda: [v.set(False) for v in check_vars.values()]).pack(side=tk.LEFT, padx=4)

            cv = tk.Canvas(list_panel, bg="#ffffff", highlightthickness=1, highlightbackground="#cbd5e1", height=185)
            sb = ttk.Scrollbar(list_panel, orient=tk.VERTICAL, command=cv.yview)
            cv.configure(yscrollcommand=sb.set)
            sb.pack(side=tk.RIGHT, fill=tk.Y)
            cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            inner = ttk.Frame(cv)
            cv.create_window((0, 0), window=inner, anchor="nw")
            inner.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
            cv.bind("<MouseWheel>", lambda e: cv.yview_scroll(int(-1 * (e.delta / 120)), "units"))

            for ds in list_keys:
                disp = EMPTY_FILTER_LBL if ds == "" else ds
                is_on = True if pre_selected is None else (ds in pre_selected)
                bv = tk.BooleanVar(value=is_on)
                check_vars[ds] = bv
                ttk.Checkbutton(inner, text=disp, variable=bv).pack(anchor=tk.W, padx=4, pady=1)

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

            init_d1 = init_d2 = ""
            if cur_flt and cur_flt["op"] == "between":
                init_d1 = format_date_obj(cur_flt["value"][0])
                init_d2 = format_date_obj(cur_flt["value"][1])
            elif cur_flt and cur_flt["op"] in ("eq", "ne", "lt", "gt"):
                init_d1 = format_date_obj(cur_flt["value"])
            elif date_strs:
                init_d1 = init_d2 = date_strs[0]

            row_d1 = ttk.Frame(input_panel)
            row_d1.pack(fill=tk.X, pady=4)
            lbl_d1 = ttk.Label(row_d1, text="Дата:", width=8)
            lbl_d1.pack(side=tk.LEFT)
            w_d1 = _make_date_widget(row_d1, init_d1)
            w_d1.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

            row_d2 = ttk.Frame(input_panel)
            ttk.Label(row_d2, text="По:", width=8).pack(side=tk.LEFT)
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
                        disp_picked = [EMPTY_FILTER_LBL if k == "" else k for k in sorted(picked)]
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
                            "raw": f"{format_date_obj(d1)}..{format_date_obj(d2)}", "label": "Период",
                        },
                    )
                else:
                    d1 = parse_db_date(w_d1.get().strip())
                    if not d1:
                        messagebox.showwarning("Дата", "Некорректный формат даты.", parent=dlg)
                        return
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": op, "value": d1, "raw": format_date_obj(d1), "label": var_mode.get()},
                    )
                self._render_rows()
                dlg.destroy()
                self.tree.focus_set()

            apply_fn = _apply_date
            win_w, win_h = 310, 330

        # ---------- ФИЛЬТР ПО ЗП № ИЛИ ЗАКАЗУ ----------
        else:
            raw_vals = sorted(
                {clean_str(r.get(col_id)) for r in source_rows},
                key=lambda s: (s != "", self._natural_zp_key(s)),
            )
            display_vals = [EMPTY_FILTER_LBL if v == "" else v for v in raw_vals]

            if col_id == "ZP_NUM":
                preset_row = ttk.Frame(container)
                preset_row.pack(fill=tk.X, pady=(0, 6))

                def _apply_preset(op_name, lbl_txt):
                    self.column_filters[col_id] = {"op": op_name, "value": None, "raw": lbl_txt, "label": ""}
                    self._render_rows()
                    dlg.destroy()

                ttk.Button(
                    preset_row, text="Только без ЗП №",
                    command=lambda: _apply_preset("empty", "Без ЗП №"),
                ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))
                ttk.Button(
                    preset_row, text="Только с ЗП №",
                    command=lambda: _apply_preset("nonempty", "С ЗП №"),
                ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

            var_q = tk.StringVar(value=cur_flt["raw"] if (cur_flt and cur_flt["op"] == "contains") else "")
            row_q = ttk.Frame(container)
            row_q.pack(fill=tk.X, pady=(0, 6))
            ttk.Label(row_q, text="Поиск:").pack(side=tk.LEFT)
            ent_q = ttk.Entry(row_q, textvariable=var_q)
            ent_q.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            pre_selected = None
            if cur_flt:
                if cur_flt["op"] == "in":
                    pre_selected = cur_flt["value"]
                elif cur_flt["op"] == "empty":
                    pre_selected = {""}
                elif cur_flt["op"] == "nonempty":
                    pre_selected = {v for v in raw_vals if v != ""}

            check_vars = {v: tk.BooleanVar(value=(True if pre_selected is None else (v in pre_selected))) for v in raw_vals}

            btns_sel = ttk.Frame(container)
            btns_sel.pack(fill=tk.X, pady=(0, 4))

            cv = tk.Canvas(container, bg="#ffffff", highlightthickness=1, highlightbackground="#cbd5e1", height=205)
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

            ttk.Button(btns_sel, text="Выбрать все", command=lambda: [check_vars[k].set(True) for k in visible_keys]).pack(side=tk.LEFT)
            ttk.Button(btns_sel, text="Снять все", command=lambda: [check_vars[k].set(False) for k in visible_keys]).pack(side=tk.LEFT, padx=4)

            var_q.trace_add("write", _rebuild_checks)
            _rebuild_checks()
            ent_q.focus_set()

            def _apply_text():
                picked = {k for k in visible_keys if check_vars[k].get()}
                q_txt = var_q.get().strip()
                if len(picked) == len(raw_vals) and not q_txt:
                    self.column_filters.pop(col_id, None)
                elif picked:
                    disp_picked = [EMPTY_FILTER_LBL if k == "" else k for k in sorted(picked, key=self._natural_zp_key)]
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
                self._render_rows()
                dlg.destroy()
                self.tree.focus_set()

            ent_q.bind("<Return>", lambda _e: _apply_text())
            apply_fn = _apply_text
            win_w, win_h = 330, 385 if col_id == "ZP_NUM" else 350

        btn_bar = ttk.Frame(dlg, padding=(10, 6))
        btn_bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(btn_bar, text="✅ Применить", command=apply_fn).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(btn_bar, text="Сбросить", command=lambda: (self._clear_column_filter(col_id), dlg.destroy())).pack(side=tk.LEFT)
        if self.column_filters:
            ttk.Button(btn_bar, text="Сбросить всё", command=lambda: (self._reset_filters(), dlg.destroy())).pack(side=tk.LEFT, padx=4)

        scr_w, scr_h = self.winfo_screenwidth(), self.winfo_screenheight()
        px = max(10, min(x_root, scr_w - win_w - 20))
        py = max(10, min(y_root, scr_h - win_h - 45))
        dlg.geometry(f"{win_w}x{win_h}+{px}+{py}")

    def _sort_by(self, col_id):
        if self.sort_col == col_id:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col_id
            self.sort_desc = False
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def _sort_by_dir(self, col_id, descending=False):
        self.sort_col = col_id
        self.sort_desc = bool(descending)
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def _apply_access_filter(self, col_id, flt_dict):
        self.column_filters[col_id] = merge_column_filter(self.column_filters.get(col_id), flt_dict)
        self._render_rows()

    def _render_rows(self, preserve_selection_ids=None, highlight_zaknums=None):
        if self._inline_entry:
            try:
                self._inline_entry.destroy()
            except tk.TclError:
                pass
            self._inline_entry = None

        fmt_by_col = {c[0]: c[3] for c in ze.ZP_DISPLAY_COLUMNS}
        title_by_col = {c[0]: c[1] for c in ze.ZP_DISPLAY_COLUMNS}
        for cid, base_title, _w, _fmt in ze.ZP_DISPLAY_COLUMNS:
            flt_mark = "🔽 " if cid in self.column_filters else ""
            arrow = (" ▼" if self.sort_desc else " ▲") if cid == self.sort_col else ""
            self.tree.heading(cid, text=flt_mark + base_title + arrow)

        if self.column_filters:
            flt_parts = [
                f"{title_by_col.get(cid, cid)}: {format_filter_short(flt)}"
                for cid, flt in self.column_filters.items()
            ]
            self.lbl_active_filters.configure(text="Фильтры: " + "  |  ".join(flt_parts))
        else:
            self.lbl_active_filters.configure(text="")

        rows = [r for r in self.rows_all if self._row_matches_filters(r)]

        fmt_sort = fmt_by_col.get(self.sort_col, "str")
        if fmt_sort in ("int", "f2", "f3"):
            rows.sort(key=lambda r: ze._to_float(r.get(self.sort_col), 0.0), reverse=self.sort_desc)
        elif fmt_sort == "date":
            rows.sort(key=lambda r: parse_db_date(r.get(self.sort_col)) or date.min, reverse=self.sort_desc)
        elif fmt_sort == "zpnum":
            rows.sort(key=lambda r: self._natural_zp_key(r.get(self.sort_col)), reverse=self.sort_desc)
        else:
            rows.sort(key=lambda r: clean_str(r.get(self.sort_col)).lower(), reverse=self.sort_desc)

        self.rows_displayed = rows
        self.row_by_iid.clear()
        self.tree.delete(*self.tree.get_children())
        self.tree_totals.delete(*self.tree_totals.get_children())

        sums = {c[0]: 0.0 for c in ze.ZP_DISPLAY_COLUMNS if c[3] in ("int", "f2", "f3")}
        restore_iids = []
        hl_set = {clean_str(z).lower() for z in (highlight_zaknums or []) if clean_str(z)}

        for idx, r in enumerate(rows):
            iid = f"zp_{r['id']}"
            self.row_by_iid[iid] = r
            vals = []
            for cid, _t, _w, fmt in ze.ZP_DISPLAY_COLUMNS:
                raw = r.get(cid)
                if fmt == "int":
                    iv = int(round(ze._to_float(raw, 0.0)))
                    sums[cid] += iv
                    vals.append("" if (iv == 0 and cid not in ("KONNUM", "KOLVO_KON")) else str(iv))
                elif fmt == "f3":
                    fv = ze._to_float(raw, 0.0)
                    sums[cid] += fv
                    vals.append("" if abs(fv) < 1e-6 else f"{fv:.3f}")
                elif fmt == "f2":
                    fv = ze._to_float(raw, 0.0)
                    sums[cid] += fv
                    vals.append("" if abs(fv) < 1e-6 else f"{fv:.2f}")
                elif fmt == "date":
                    vals.append(format_date_obj(parse_db_date(raw)) if raw else "")
                else:
                    vals.append(clean_str(raw))

            if int(r.get("MANUAL_LOCK") or 0) == 1:
                tag = "locked"
            elif clean_str(r.get("ZP_NUM")):
                tag = "numbered"
            else:
                tag = "even" if idx % 2 == 0 else "odd"

            self.tree.insert("", tk.END, iid=iid, values=vals, tags=(tag,))
            if preserve_selection_ids and r['id'] in preserve_selection_ids:
                restore_iids.append(iid)
            elif not preserve_selection_ids and hl_set and clean_str(r.get("ZAKNUM")).lower() in hl_set:
                restore_iids.append(iid)

        first_sum_idx = next(
            (i for i, c in enumerate(ze.ZP_DISPLAY_COLUMNS) if c[0] == ze.FIRST_SUM_COL),
            6,
        )
        total_vals = []
        for idx_c, (cid, _t, _w, fmt) in enumerate(ze.ZP_DISPLAY_COLUMNS):
            if cid == "ZP_NUM":
                total_vals.append("СУММА")
            elif cid == "ZAKNUM":
                total_vals.append(f"Констр.: {len(rows)}")
            elif cid == "KOLVO_KON":
                total_vals.append(str(int(round(sums[cid]))))
            elif idx_c >= first_sum_idx and fmt == "int":
                iv = int(round(sums[cid]))
                total_vals.append("" if iv == 0 else str(iv))
            elif idx_c >= first_sum_idx and fmt == "f3":
                fv = sums[cid]
                total_vals.append("" if abs(fv) < 1e-6 else f"{fv:.3f}")
            elif idx_c >= first_sum_idx and fmt == "f2":
                fv = sums[cid]
                total_vals.append("" if abs(fv) < 1e-6 else f"{fv:.2f}")
            else:
                total_vals.append("")

        self.tree_totals.insert("", tk.END, iid=TOTAL_ROW_IID, values=total_vals, tags=("total_row",))
        self._sync_totals_column_widths()

        if restore_iids:
            self.tree.selection_set(restore_iids)
            self.tree.see(restore_iids[0])

        works_sht = int(round(
            sums['NESTANDART_PVH'] + sums['PEREDELKA_PVH'] + sums['NESTANDART_SP'] + sums['PEREDELKA_SP']
        ))
        self.lbl_totals.configure(
            text=(
                f"СУММА ({len(rows)} констр.) | "
                f"Окна: {int(sums['OKNA_SHT'])} ({sums['OKNA_MKV']:.2f} м²) • "
                f"Двери: {int(sums['DVERI_SHT'])} ({sums['DVERI_MKV']:.2f} м²) • "
                f"Глух.: {int(sums['GLUHAR_SHT'])} ({sums['GLUHAR_MKV']:.2f} м²) | "
                f"М/С окн: {int(sums['MS_SHT'])} • дв: {int(sums['MS_DVER_SHT'])} | "
                f"1к: {sums['SP_1KAM']:.2f} • 2к: {sums['SP_2KAM']:.2f} • СД: {sums['SENDVICH']:.2f} • "
                f"СТ: {sums['ST_MKV']:.2f} • СФ: {sums['SF_MKV']:.2f} • SN: {sums['SN_MKV']:.2f} м² • "
                f"ШПР: {int(sums['SHPR_SHT'])} | "
                f"Нест./Перед.: {works_sht} шт"
            )
        )

    # ================== ПРИСВОЕНИЕ И СНЯТИЕ «ЗП №» ==================
    def fill_next_zp_num(self, silent=False):
        try:
            nxt = ze.get_next_zp_num()
            self.var_assign_zp.set(nxt)
            if not silent:
                self.lbl_status.configure(text=f"Предложен следующий номер расчёта: ЗП № {nxt}", foreground="#1d4ed8")
        except Exception as e:
            if not silent:
                messagebox.showerror("Ошибка БД", f"Не удалось определить следующий ЗП №:\n{e}")

    def assign_zp_num_to_selected(self):
        selected_rows = self._selected_data_rows()
        if not selected_rows:
            messagebox.showwarning("Присвоение ЗП №", "Сначала выделите строки заказов в таблице (или загрузите список из Excel).")
            return

        new_zp = self.var_assign_zp.get().strip()
        if not new_zp:
            messagebox.showwarning("Присвоение ЗП №", "Укажите номер расчёта в поле «ЗП №» (или нажмите «➕»).")
            return

        already_rows = [r for r in selected_rows if clean_str(r.get('ZP_NUM'))]
        unnumbered_rows = [r for r in selected_rows if not clean_str(r.get('ZP_NUM'))]

        target_rows = selected_rows
        if already_rows:
            by_zak = {}
            for r in already_rows:
                zk = clean_str(r.get('ZAKNUM'))
                by_zak.setdefault(zk, set()).add(clean_str(r.get('ZP_NUM')))

            lines = [f"• {zk} — ЗП № {', '.join(sorted(zps))}" for zk, zps in sorted(by_zak.items())]
            preview_txt = "\n".join(lines[:15])
            if len(lines) > 15:
                preview_txt += f"\n... и ещё {len(lines) - 15} заказов."

            ans = messagebox.askyesnocancel(
                "Внимание: уже пронумерованные заказы",
                f"Среди выделенных уже есть ранее пронумерованные заказы ({len(by_zak)} зак., {len(already_rows)} стр.):\n\n"
                f"{preview_txt}\n\n"
                f"Присваиваемый номер: ЗП № {new_zp}\n\n"
                f"• «Да» — перезаписать ЗП № у ВСЕХ выделенных ({len(selected_rows)} стр.)\n"
                f"• «Нет» — присвоить ТОЛЬКО непронумерованным ({len(unnumbered_rows)} стр.)\n"
                f"• «Отмена» — ничего не менять",
            )
            if ans is None:
                return
            if ans is False:
                if not unnumbered_rows:
                    messagebox.showinfo("Присвоение ЗП №", "Все выделенные строки уже имеют ЗП №. Изменений не внесено.")
                    return
                target_rows = unnumbered_rows

        target_ids = [r['id'] for r in target_rows]
        try:
            ze.assign_zp_num_to_rows(target_ids, new_zp)
        except Exception as e:
            messagebox.showerror("Ошибка записи ЗП №", f"Не удалось сохранить ЗП № в БД:\n{e}")
            return

        sel_ids = {r['id'] for r in selected_rows}
        self.reload_table(preserve_selection_ids=sel_ids)
        self.lbl_status.configure(
            text=f"✅ Присвоен ЗП № «{new_zp}» для {len(target_ids)} строк",
            foreground="#15803d",
        )

    def clear_zp_num_from_selected(self):
        selected_rows = self._selected_data_rows()
        if not selected_rows:
            messagebox.showwarning("Снятие ЗП №", "Сначала выделите строки заказов в таблице.")
            return
        numbered = [r for r in selected_rows if clean_str(r.get('ZP_NUM'))]
        if not numbered:
            messagebox.showinfo("Снятие ЗП №", "У выделенных строк ЗП № не заполнен.")
            return

        if not messagebox.askyesno(
            "Подтверждение снятия ЗП №",
            f"Очистить «ЗП №» у {len(numbered)} выделенных строк?"
        ):
            return

        try:
            ze.assign_zp_num_to_rows([r['id'] for r in numbered], "")
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось снять ЗП №:\n{e}")
            return

        sel_ids = {r['id'] for r in selected_rows}
        self.reload_table(preserve_selection_ids=sel_ids)
        self.lbl_status.configure(text=f"✅ Снят ЗП № у {len(numbered)} строк", foreground="#15803d")

    # ================== ВЫДЕЛЕНИЕ ЗАКАЗОВ ПО СПИСКУ ИЗ EXCEL ==================
    def select_orders_from_excel(self):
        filepath = filedialog.askopenfilename(
            title="Выберите файл Excel со списком заказов",
            filetypes=[("Файлы Excel", "*.xlsx *.xlsm *.xls"), ("Все файлы", "*.*")],
        )
        if not filepath:
            return

        try:
            excel_orders, col_label = ze.read_orders_from_excel(filepath)
        except Exception as e:
            messagebox.showerror("Ошибка чтения Excel", f"Не удалось прочитать файл:\n{e}")
            return

        if not excel_orders:
            messagebox.showwarning("Пустой список", f"В файле не найдено номеров заказов ({col_label}).")
            return

        fname = filepath.split("/")[-1].split("\\")[-1]
        self._apply_excel_selection(excel_orders, filename=fname, col_label=col_label)

    def _apply_excel_selection(self, excel_orders, filename="", col_label=""):
        iids_by_zak_low = {}
        display_zak_by_low = {}
        for iid, row in self.row_by_iid.items():
            zk = clean_str(row.get('ZAKNUM'))
            if not zk:
                continue
            zlow = zk.lower()
            iids_by_zak_low.setdefault(zlow, []).append(iid)
            display_zak_by_low.setdefault(zlow, zk)

        matched_iids = []
        matched_orders_low = set()
        excel_not_in_table = []
        excel_low_set = set()

        for zk_raw in excel_orders:
            zlow = clean_str(zk_raw).lower()
            excel_low_set.add(zlow)
            if zlow in iids_by_zak_low:
                matched_iids.extend(iids_by_zak_low[zlow])
                matched_orders_low.add(zlow)
            else:
                excel_not_in_table.append(zk_raw)

        if matched_iids:
            self.tree.selection_set(matched_iids)
            self.tree.see(matched_iids[0])
        else:
            self.tree.selection_remove(self.tree.selection())

        missing_in_db = []
        hidden_by_filter = []
        if excel_not_in_table:
            try:
                db_found = ze.check_orders_in_zp_db(excel_not_in_table)
            except Exception:
                db_found = {}
            for zk_raw in excel_not_in_table:
                info = db_found.get(clean_str(zk_raw).lower())
                if info:
                    hidden_by_filter.append((zk_raw, info))
                else:
                    missing_in_db.append(zk_raw)

        extra_in_table = [
            display_zak_by_low[zlow]
            for zlow in sorted(display_zak_by_low.keys())
            if zlow not in excel_low_set
        ]

        already_numbered_map = {}
        for iid in matched_iids:
            r = self.row_by_iid.get(iid)
            if r and clean_str(r.get('ZP_NUM')):
                zk = clean_str(r.get('ZAKNUM'))
                already_numbered_map.setdefault(zk, set()).add(clean_str(r.get('ZP_NUM')))
        already_numbered = [(zk, sorted(zps)) for zk, zps in sorted(already_numbered_map.items())]

        has_discrepancy = bool(missing_in_db or hidden_by_filter or extra_in_table or already_numbered)

        if has_discrepancy:
            self._pending_excel_orders = (excel_orders, filename, col_label)
            self.lbl_status.configure(
                text=(
                    f"⚠ Excel ({filename}): выделено {len(matched_orders_low)} из {len(excel_orders)} зак. "
                    f"({len(matched_iids)} стр.) | Несвязанных из Excel: {len(excel_not_in_table)}"
                ),
                foreground="#b45309",
            )
            ExcelMatchDialog(
                self,
                filename=filename,
                col_label=col_label,
                excel_total=len(excel_orders),
                matched_orders_cnt=len(matched_orders_low),
                matched_rows_cnt=len(matched_iids),
                missing_in_db=missing_in_db,
                hidden_by_filter=hidden_by_filter,
                extra_in_table=extra_in_table,
                already_numbered=already_numbered,
                on_recalc_missing=self._recalc_missing_from_excel,
                on_show_hidden=self._reset_filters_and_reselect_excel,
            )
        else:
            self._pending_excel_orders = None
            self.lbl_status.configure(
                text=f"✅ Excel ({filename}): полное совпадение — выделено {len(matched_orders_low)} зак. ({len(matched_iids)} стр.)",
                foreground="#15803d",
            )

    def _recalc_missing_from_excel(self, missing_zaks):
        if not missing_zaks or self._busy:
            return
        self._run_calc_async(sorted(missing_zaks), date_ship_map=None, reselect_excel_after=True)

    def _reset_filters_and_reselect_excel(self):
        self.column_filters.clear()
        self._render_rows()
        if self._pending_excel_orders:
            excel_orders, filename, col_label = self._pending_excel_orders
            self._apply_excel_selection(excel_orders, filename=filename, col_label=col_label)

    # ================== ПЕРЕСЧЁТ В ФОНОВОМ ПОТОКЕ С ЗАЩИТОЙ ЗП № ==================
    def _set_busy(self, busy, status_text=None):
        self._busy = busy
        state = tk.DISABLED if (busy or self._read_only) else tk.NORMAL
        self.btn_calc_sel.configure(state=state)
        self.btn_calc_all.configure(state=state)
        if status_text:
            self.lbl_status.configure(text=status_text, foreground="#b45309" if busy else "#15803d")

    def _confirm_recalc_with_zp_warning(self, zaks, bulk_mode=False):
        """
        Проверяет, есть ли среди `zaks` заказы с уже присвоенным ЗП №.
        Заказы с существующим ЗП № пересчитываются ТОЛЬКО после явного подтверждения с предупреждением.
        Возвращает итоговый список заказов для пересчёта (или [] при отмене).
        """
        clean_zaks = sorted({clean_str(z) for z in zaks if clean_str(z)})
        if not clean_zaks:
            return []

        try:
            db_info = ze.check_orders_in_zp_db(clean_zaks)
        except Exception:
            db_info = {}

        numbered_list = []
        unnumbered_list = []
        for zk in clean_zaks:
            info = db_info.get(zk.lower())
            zps = (info or {}).get("zp_nums") or []
            if zps:
                numbered_list.append((zk, zps))
            else:
                unnumbered_list.append(zk)

        if not numbered_list:
            if bulk_mode:
                ok = messagebox.askyesno(
                    "Пересчёт заказов",
                    f"Пересчитать {len(unnumbered_list)} заказов без ЗП № из «Заказы»?\n"
                    f"(Ручные правки MANUAL_LOCK=1 сохранятся.)",
                    parent=self,
                )
                return unnumbered_list if ok else []
            return unnumbered_list

        preview_lines = [f"• {zk} — ЗП № {', '.join(zps)}" for zk, zps in numbered_list[:12]]
        if len(numbered_list) > 12:
            preview_lines.append(f"... и ещё {len(numbered_list) - 12} заказов с ЗП №.")
        preview_txt = "\n".join(preview_lines)

        if not unnumbered_list:
            ok = messagebox.askyesno(
                "⚠ Предупреждение: заказы уже имеют ЗП №",
                f"У выбранных заказов ({len(numbered_list)} шт.) уже присвоен номер ЗП:\n\n"
                f"{preview_txt}\n\n"
                f"Пересчёт обновит расчётные показатели этих заказов (номер ЗП № и ручные правки MANUAL_LOCK=1 сохранятся).\n"
                f"Вы действительно хотите пересчитать заказы с существующим ЗП №?",
                parent=self,
            )
            return clean_zaks if ok else []

        if bulk_mode:
            ans = messagebox.askyesnocancel(
                "⚠ Предупреждение: есть заказы с существующим ЗП №",
                f"Всего заказов из «Заказы»: {len(clean_zaks)} шт.\n"
                f"• Без ЗП № (включая новые): {len(unnumbered_list)} шт.\n"
                f"• С уже присвоенным ЗП №: {len(numbered_list)} шт.\n\n"
                f"Заказы с существующим ЗП №:\n{preview_txt}\n\n"
                f"• «Да» — пересчитать ТОЛЬКО без ЗП № ({len(unnumbered_list)} шт.)\n"
                f"• «Нет» — пересчитать ВСЕ, включая заказы с существующим ЗП № ({len(clean_zaks)} шт.)\n"
                f"• «Отмена» — ничего не пересчитывать",
                parent=self,
            )
            if ans is None:
                return []
            if ans is True:
                return unnumbered_list
            # Пользователь нажал «Нет» (хочет пересчитать включая уже пронумерованные) — дополнительное подтверждение
            confirm_all = messagebox.askyesno(
                "Подтверждение пересчёта заказов с ЗП №",
                f"Подтвердите пересчёт ВСЕХ {len(clean_zaks)} заказов, включая {len(numbered_list)} шт. с уже присвоенным ЗП №?\n"
                f"(Номера ЗП № и ручные правки MANUAL_LOCK=1 сохранятся.)",
                parent=self,
            )
            return clean_zaks if confirm_all else []

        ans = messagebox.askyesnocancel(
            "⚠ Предупреждение: среди выбранных есть заказы с ЗП №",
            f"Среди выбранных заказов уже есть пронумерованные ({len(numbered_list)} шт.):\n\n"
            f"{preview_txt}\n\n"
            f"• «Да» — пересчитать ВСЕ выбранные ({len(clean_zaks)} шт., включая с ЗП №)\n"
            f"• «Нет» — пересчитать ТОЛЬКО без ЗП № ({len(unnumbered_list)} шт.)\n"
            f"• «Отмена» — ничего не пересчитывать",
            parent=self,
        )
        if ans is None:
            return []
        return clean_zaks if ans else unnumbered_list

    def recalculate_selected_orders(self):
        if self._busy or self._read_only:
            return
        zaks = {clean_str(r['ZAKNUM']) for r in self._selected_data_rows() if r.get('ZAKNUM')}
        if not zaks and self.context_selected_zaknums:
            zaks.update(self.context_selected_zaknums)

        if not zaks:
            messagebox.showwarning(
                "Пересчёт ЗП",
                "Выделите нужные строки в таблице ЗП (мышью или Ctrl+A).",
                parent=self,
            )
            return

        target_zaks = self._confirm_recalc_with_zp_warning(zaks, bulk_mode=False)
        if not target_zaks:
            return

        ship_map = {zk: self.orders_ship_map.get(zk) for zk in target_zaks if zk in self.orders_ship_map}
        zay_map = {zk: self.orders_zay_map.get(zk) for zk in target_zaks if zk in self.orders_zay_map}
        self._run_calc_async(target_zaks, date_ship_map=ship_map or None, date_zay_map=zay_map or None)

    def recalculate_all_orders(self):
        if self._busy or self._read_only:
            return
        try:
            self._set_orders_maps(self._resolve_orders_map())
        except Exception as e:
            messagebox.showerror("Ошибка списка заказов", str(e), parent=self)
            return

        all_zaks = sorted(self.orders_dates_map.keys())
        if not all_zaks:
            messagebox.showinfo("Пересчёт", "Нет заказов для пересчёта.", parent=self)
            return

        target_zaks = self._confirm_recalc_with_zp_warning(all_zaks, bulk_mode=True)
        if not target_zaks:
            return

        self._empty_checked_zaks.clear()
        ship_map = {zk: self.orders_ship_map.get(zk) for zk in target_zaks}
        zay_map = {zk: self.orders_zay_map.get(zk) for zk in target_zaks}
        self._run_calc_async(target_zaks, date_ship_map=ship_map, date_zay_map=zay_map)

    def _run_calc_async(self, zaknums, date_ship_map=None, date_zay_map=None, reselect_excel_after=False,
                        is_auto_new=False, highlight_zaknums=None):
        prefix = "Автопересчёт новых заказов" if is_auto_new else "Расчёт ЗП"
        self._set_busy(True, f"{prefix}: {len(zaknums)} зак....")
        req_zaks = list(zaknums)

        def _worker():
            try:
                def _prog(msg):
                    self.after(0, lambda m=msg: self.lbl_status.configure(text=m, foreground="#b45309") if self.winfo_exists() else None)

                stats = ze.calculate_and_save_zp(
                    req_zaks,
                    date_ship_map=date_ship_map,
                    date_zay_map=date_zay_map,
                    progress_cb=_prog,
                )
                self.after(
                    0,
                    lambda s=stats: self._on_calc_done(
                        s, None, reselect_excel_after, is_auto_new, req_zaks, highlight_zaknums
                    ),
                )
            except Exception as e:
                self.after(0, lambda err=e: self._on_calc_done(None, err, False, is_auto_new, req_zaks, None))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_calc_done(self, stats, err, reselect_excel_after=False, is_auto_new=False,
                      req_zaks=None, highlight_zaknums=None):
        self._set_busy(False)
        if not self.winfo_exists():
            return
        if err is not None:
            self.lbl_status.configure(text=f"⚠ Ошибка расчёта ЗП: {err}", foreground="#b91c1c")
            if not is_auto_new:
                messagebox.showerror("Ошибка расчёта ЗП", str(err), parent=self)
            return

        self.reload_table(auto_calc_new=False, highlight_zaknums=highlight_zaknums)

        # Заказы, по которым не нашлось конструкций в BASE4/BASE7, помечаем на сессию, чтобы не зацикливаться
        if req_zaks:
            present_low = {clean_str(r.get("ZAKNUM")).lower() for r in self.rows_all}
            for zk in req_zaks:
                if clean_str(zk).lower() not in present_low:
                    self._empty_checked_zaks.add(clean_str(zk).lower())

        missing = stats.get('missing_formulas') or []
        label_act = "Автопересчёт новых" if is_auto_new else "Пересчитано"
        if missing:
            sample = ", ".join(missing[:3]) + ("…" if len(missing) > 3 else "")
            self.lbl_status.configure(
                text=f"✅ {label_act}: заказов {stats['orders']}, констр. {stats['saved']}  |  ⚠ Нет в GLASS_FORMULAS ({len(missing)}): {sample}",
                foreground="#b45309",
            )
        else:
            self.lbl_status.configure(
                text=f"✅ {label_act}: заказов {stats['orders']}, конструкций {stats['saved']}  |  Всего в таблице: {len(self.rows_displayed)}",
                foreground="#15803d",
            )

        if reselect_excel_after and self._pending_excel_orders:
            excel_orders, filename, col_label = self._pending_excel_orders
            self._apply_excel_selection(excel_orders, filename=filename, col_label=col_label)

    # ================== ВЫДЕЛЕНИЕ МЫШЬЮ И CTRL+A, ДВОЙНОЙ КЛИК (ФИЛЬТР ПО ДАТЕ / ПРАВКА) ==================
    def _on_tree_button_press(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region in ("cell", "tree"):
            iid = self.tree.identify_row(event.y)
            self._drag_anchor_iid = iid or None
            self.tree.focus_set()
        else:
            self._drag_anchor_iid = None

    def _on_tree_drag_select(self, event):
        self._sync_totals_column_widths(event)
        if not self._drag_anchor_iid:
            return
        # Не перебиваем модификаторы Ctrl/Shift
        if event.state & 0x0004 or event.state & 0x0001:
            return
        cur_iid = self.tree.identify_row(event.y)
        if not cur_iid or not self.tree.exists(self._drag_anchor_iid):
            return
        children = self.tree.get_children()
        try:
            i1 = children.index(self._drag_anchor_iid)
            i2 = children.index(cur_iid)
        except ValueError:
            return
        lo, hi = (i1, i2) if i1 <= i2 else (i2, i1)
        self.tree.selection_set(children[lo:hi + 1])
        self.tree.focus(cur_iid)

    def _on_tree_button_release(self, event):
        self._drag_anchor_iid = None
        self._sync_totals_column_widths(event)

    def _select_all_visible(self):
        children = self.tree.get_children()
        if not children:
            return
        self.tree.selection_set(children)
        self.tree.focus(children[0])
        self.tree.focus_set()
        zaks = {clean_str(self.row_by_iid[iid].get("ZAKNUM")) for iid in children if iid in self.row_by_iid}
        zaks.discard("")
        self.lbl_status.configure(
            text=f"✅ Выделены все отображаемые строки: {len(children)} констр. ({len(zaks)} зак.)",
            foreground="#1d4ed8",
        )

    @staticmethod
    def _is_ctrl_a_event(event) -> bool:
        ks = (getattr(event, "keysym", "") or "").lower()
        kc = getattr(event, "keycode", 0)
        return ks in ("a", "cyrillic_ef") or (ks == "??" and kc == 65)

    def _on_ctrl_key(self, event):
        if not self._is_ctrl_a_event(event):
            return
        if isinstance(event.widget, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox)):
            return
        self._select_all_visible()
        return "break"

    def _on_global_ctrl_key(self, event):
        if not self.winfo_exists() or not self.winfo_ismapped():
            return
        if not self._is_ctrl_a_event(event):
            return
        if isinstance(event.widget, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox)):
            return
        # Если открыт модальный диалог поверх главного окна — не перехватываем
        try:
            if event.widget.winfo_toplevel() != self.winfo_toplevel():
                return
        except Exception:
            return
        self._select_all_visible()
        return "break"

    def _toggle_date_filter_by_cell(self, clicked_iid, col_key):
        """Двойной щелчок по ячейке «Дата заявки» или «Отгрузка» — включает/снимает фильтр по этой дате."""
        row = self.row_by_iid.get(clicked_iid)
        if not row:
            return
        target_dt = parse_db_date(row.get(col_key))
        target_str = format_date_obj(target_dt) if target_dt else ""
        disp_lbl = target_str if target_str else EMPTY_FILTER_LBL
        col_title = next((c[1] for c in ze.ZP_DISPLAY_COLUMNS if c[0] == col_key), col_key)

        cur_flt = self.column_filters.get(col_key)
        is_same_single = bool(
            cur_flt
            and (
                (cur_flt.get("op") == "in" and cur_flt.get("value") == {target_str})
                or (cur_flt.get("op") == "eq" and target_dt is not None and cur_flt.get("value") == target_dt)
            )
        )

        if is_same_single:
            self.column_filters.pop(col_key, None)
            self._render_rows()
            self.tree.focus_set()
            self.lbl_status.configure(
                text=f"✕ Снят фильтр «{col_title}» — показано {len(self.rows_displayed)} констр.",
                foreground="#15803d",
            )
        else:
            new_day_flt = (
                {"op": "eq", "value": target_dt, "raw": disp_lbl, "label": "="}
                if target_dt is not None
                else {"op": "empty", "value": None, "raw": disp_lbl, "label": ""}
            )
            self.column_filters[col_key] = merge_column_filter(cur_flt, new_day_flt)
            self._render_rows()
            self.tree.focus_set()
            self.lbl_status.configure(
                text=f"🔍 Фильтр «{col_title}» = {disp_lbl}: показано {len(self.rows_displayed)} констр. (выделение: мышью или Ctrl+A)",
                foreground="#1d4ed8",
            )

    def _on_double_click(self, event):
        if self.tree.identify("region", event.x, event.y) != "cell":
            return
        iid = self.tree.identify_row(event.y)
        col_ident = self.tree.identify_column(event.x)
        if not iid or not col_ident:
            return
        col_idx = int(col_ident.lstrip("#")) - 1
        if not (0 <= col_idx < len(ze.ZP_DISPLAY_COLUMNS)):
            return
        col_key = ze.ZP_DISPLAY_COLUMNS[col_idx][0]

        # Двойной клик по «Дата заявки» или «Отгрузка» — фильтрация по выбранной дате (не выделение)
        if col_key in DATE_FILTER_COLS:
            self._toggle_date_filter_by_cell(iid, col_key)
            return

        if self._read_only:
            return
        if col_key not in MANUAL_EDIT_COLS:
            return

        row = self.row_by_iid.get(iid)
        if not row:
            return

        bbox = self.tree.bbox(iid, col_ident)
        if not bbox:
            return
        x, y, w, h = bbox

        if self._inline_entry:
            self._inline_entry.destroy()
            self._inline_entry = None

        entry = ttk.Entry(self.tree, font=("Segoe UI", 9, "bold"), justify=tk.RIGHT)
        entry.place(x=x, y=y, width=max(w, 72), height=h)
        entry.insert(0, str(int(round(ze._to_float(row.get(col_key), 0.0)))))
        entry.select_range(0, tk.END)
        entry.focus_set()
        self._inline_entry = entry

        def _commit(_e=None):
            if not self._inline_entry:
                return
            val_txt = self._inline_entry.get().strip()
            self._inline_entry.destroy()
            self._inline_entry = None
            try:
                ze.update_zp_manual_field(row['id'], col_key, val_txt)
                row[col_key] = int(round(ze._to_float(val_txt, 0.0)))
                row['MANUAL_LOCK'] = 1
                self._render_rows(preserve_selection_ids={row['id']})
                self.lbl_status.configure(
                    text=f"✅ Сохранено {col_key} = {row[col_key]} шт. (MANUAL_LOCK=1)",
                    foreground="#15803d",
                )
            except Exception as ex:
                messagebox.showerror("Ошибка записи", str(ex))

        def _cancel(_e=None):
            if self._inline_entry:
                self._inline_entry.destroy()
                self._inline_entry = None

        entry.bind("<Return>", _commit)
        entry.bind("<FocusOut>", _commit)
        entry.bind("<Escape>", _cancel)

    def _open_construction_drawing(self, row):
        if ConstructionCanvas is None or not row:
            return
        zaknum = clean_str(row.get('ZAKNUM'))
        konid = int(row.get('KONID') or 0)
        konnum = int(row.get('KONNUM') or 0)
        target_id = konid if konid > 0 else konnum

        dlg = tk.Toplevel(self)
        title_suffix = f"К{konnum} (KONID={konid})" if (konid > 0 and konid != konnum) else f"К{target_id}"
        dlg.title(f"Чертёж конструкции — {zaknum} {title_suffix}")
        dlg.geometry("760x760")
        dlg.transient(self)
        cv = ConstructionCanvas(dlg, compact=False)
        cv.pack(fill=tk.BOTH, expand=True)

        matched = None
        if fetch_order_constructions_geometry is not None:
            try:
                items = fetch_order_constructions_geometry(zaknum)
                if konid > 0:
                    matched = next((it for it in items if int(it.get('konid') or 0) == konid), None)
                if matched is None and konnum > 0:
                    matched = next((it for it in items if int(it.get('konnum') or 0) == konnum), None)
            except Exception:
                matched = None

        if matched is not None:
            cv.set_data(matched)
        else:
            cv.load_construction(zaknum, target_id)

        dlg.bind("<Escape>", lambda _e: dlg.destroy())

    # ================== ПКМ: ФИЛЬТР ПО ЗАГОЛОВКУ ИЛИ МЕНЮ ACCESS ПО ЯЧЕЙКЕ ==================
    def _on_right_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region == "heading":
            return "break"

        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        row = self.row_by_iid.get(iid)
        if not row:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
            self.tree.focus(iid)

        col_ident = self.tree.identify_column(event.x)
        try:
            col_idx = int(col_ident.lstrip("#")) - 1
        except Exception:
            col_idx = 0
        if not (0 <= col_idx < len(ze.ZP_DISPLAY_COLUMNS)):
            col_idx = 0

        col_id, col_title, _w, fmt = ze.ZP_DISPLAY_COLUMNS[col_idx]
        vals = self.tree.item(iid, "values") or ()
        cell_disp = clean_str(vals[col_idx] if col_idx < len(vals) else "")
        cell_d = parse_db_date(row.get(col_id)) if col_id in DATE_FILTER_COLS else None
        if col_id in DATE_FILTER_COLS:
            col_type = "date"
            cell_disp = format_date_obj(cell_d) if cell_d else ""
        elif fmt in ("int", "f2", "f3"):
            col_type = "number"
        else:
            col_type = "text"

        zaknum = clean_str(row.get('ZAKNUM'))
        konnum = int(row.get('KONNUM') or 0)

        extra = None
        if col_id in MANUAL_EDIT_COLS and not self._read_only:
            def _edit_manual(r=row, ck=col_id, ct=col_title):
                cur_q = int(round(ze._to_float(r.get(ck), 0.0)))
                nv = simpledialog.askinteger(
                    f"Ручная правка: {ct}",
                    f"Заказ: {r['ZAKNUM']} | Констр.: К{r['KONNUM']}\nВведите количество (шт.):",
                    initialvalue=cur_q, minvalue=0, maxvalue=999, parent=self,
                )
                if nv is None or nv == cur_q:
                    return
                try:
                    ze.update_zp_manual_field(r['id'], ck, nv)
                    r[ck] = nv
                    r['MANUAL_LOCK'] = 1
                    self._render_rows(preserve_selection_ids={r['id']})
                    self.lbl_status.configure(text=f"✅ Сохранено {ck} = {nv} шт. (MANUAL_LOCK=1)", foreground="#15803d")
                except Exception as ex:
                    messagebox.showerror("Ошибка записи", str(ex), parent=self)
            extra = [(f"✎ Изменить «{col_title}» вручную...", _edit_manual)]

        show_access_cell_menu(
            self, event.x_root, event.y_root,
            col_id=col_id,
            col_title=col_title,
            col_type=col_type,
            cell_display=cell_disp,
            cell_date_obj=cell_d,
            has_col_filter=(col_id in self.column_filters),
            has_any_filter=bool(self.column_filters),
            on_sort=self._sort_by_dir,
            on_apply_filter=self._apply_access_filter,
            on_clear_col_filter=self._clear_column_filter,
            on_clear_all_filters=self._reset_filters,
            on_open_list_filter=(self._open_column_filter_popup if col_id in FILTERABLE_COLS else None),
            preview_label=f"🖼 Показать чертёж ({zaknum} К{konnum})",
            on_preview=(lambda r=row: self._open_construction_drawing(r)) if ConstructionCanvas is not None else None,
            materials_label=(f"🧾 Показать материал конструкции ({zaknum} К{konnum})" if zaknum else None),
            on_show_materials=(
                lambda r=row: show_base3_materials_dialog(
                    self,
                    clean_str(r.get('ZAKNUM')),
                    konnum=int(r.get('KONNUM') or 0),
                    konid=int(r.get('KONID') or 0),
                )
            ) if zaknum else None,
            extra_actions=extra,
            copy_order_value=zaknum,
        )
        return "break"

    def _open_rules(self):
        ZPRulesDialog(self)

    def export_by_zp_num(self):
        try:
            zp_items = ze.fetch_distinct_zp_nums()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось получить список ЗП № из CCALC.ZP:\n{e}")
            return

        if not zp_items:
            messagebox.showwarning(
                "Выгрузка по ЗП №",
                "В базе CCALC.ZP пока нет ни одного присвоенного номера ЗП.\n"
                "Сначала выделите нужные заказы и нажмите «🏷 Присвоить»."
            )
            return

        init_zp = ""
        sel_rows = self._selected_data_rows()
        if sel_rows and clean_str(sel_rows[0].get("ZP_NUM")):
            init_zp = clean_str(sel_rows[0].get("ZP_NUM"))
        elif self.var_assign_zp.get().strip():
            init_zp = self.var_assign_zp.get().strip()

        ExportByZpNumDialog(self, zp_items, initial_zp_num=init_zp, on_export=self._do_export_zp_num)

    def _do_export_zp_num(self, zp_num):
        safe_zp = re.sub(r'[^A-Za-zА-Яа-я0-9_-]', '_', clean_str(zp_num))
        dst = filedialog.asksaveasfilename(
            title=f"Сохранить выгрузку ЗП № {zp_num}",
            defaultextension=".xlsx",
            initialfile=f"ZP_N{safe_zp}_{date.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not dst:
            return
        try:
            cnt = ze.export_zp_num_to_excel(zp_num, dst)
            if cnt == 0:
                messagebox.showwarning("Выгрузка по ЗП №", f"По ЗП № «{zp_num}» строк не найдено.")
                return
            self.lbl_status.configure(
                text=f"✅ Выгружен ЗП № {zp_num} ({cnt} констр., с разбивкой # белый / Цветной) → {dst}",
                foreground="#15803d",
            )
        except Exception as e:
            messagebox.showerror("Ошибка выгрузки Excel", str(e))

    def export_excel(self):
        rows_out = self.rows_displayed if self.rows_displayed else self.rows_all
        if not rows_out:
            messagebox.showwarning("Экспорт Excel", "Нет данных для выгрузки. Сначала загрузите или пересчитайте ЗП.")
            return
        dst = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"ZP_export_{date.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not dst:
            return
        try:
            ze.export_zp_to_excel(rows_out, dst, zp_num=None)
            self.lbl_status.configure(text=f"✅ Выгружено в Excel ({len(rows_out)} констр.): {dst}", foreground="#15803d")
        except Exception as e:
            messagebox.showerror("Ошибка экспорта Excel", str(e))



# ==============================================================================
# ДИАЛОГИ ДЛЯ ВКЛАДКИ «ЗП ИЗДЕЛИЯ»: РАСЦЕНКИ (ZP_RATES) И ПК ФИКСАЦИИ (ZP_STAGE_CFG)
# ==============================================================================
class ZPRatesDialog(tk.Toplevel):
    """Редактор справочника расценок по всем цехам и работам (CCALC.ZP_RATES)."""

    def __init__(self, parent, read_only=False, initial_workshop=None, on_saved=None):
        super().__init__(parent)
        self.read_only = bool(read_only)
        self.initial_workshop = initial_workshop
        self.on_saved = on_saved
        self.rates_list = []
        self.rates_by_code = {}
        self._dirty_codes = set()
        self._inline_entry = None

        self.title("Расценки на работы (CCALC.ZP_RATES — Цеха 1..4 и Погрузка)")
        self.geometry("1120x660")
        self.minsize(900, 500)
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self._reload()

    def _build_ui(self):
        top = ttk.Frame(self, padding=(10, 8))
        top.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(top, text="Цех:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        ws_names = ["Все цеха"] + [v[1] for v in zie.WORKSHOP_VIEWS if v[0] not in ("SUMMARY", "ALL_WORK")]
        init_ws_lbl = "Все цеха"
        if self.initial_workshop and self.initial_workshop in zie.WORKSHOP_VIEW_MAP and self.initial_workshop not in ("SUMMARY", "ALL_WORK"):
            init_ws_lbl = zie.WORKSHOP_VIEW_MAP[self.initial_workshop][1]

        self.var_ws_filter = tk.StringVar(value=init_ws_lbl)
        self.cmb_ws = ttk.Combobox(top, textvariable=self.var_ws_filter, values=ws_names, state="readonly", width=24)
        self.cmb_ws.pack(side=tk.LEFT, padx=(0, 10))
        self.cmb_ws.bind("<<ComboboxSelected>>", lambda _e: self._on_ws_changed())

        ttk.Label(top, text="Операция:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.var_grp_filter = tk.StringVar(value="Все операции")
        self.cmb_grp = ttk.Combobox(top, textvariable=self.var_grp_filter, values=("Все операции",), state="readonly", width=18)
        self.cmb_grp.pack(side=tk.LEFT, padx=(0, 10))
        self.cmb_grp.bind("<<ComboboxSelected>>", lambda _e: self._render_tree())

        ttk.Label(
            top,
            text=(
                "Режим просмотра (редактирование недоступно)"
                if self.read_only
                else "Двойной клик по «Расценка ₽» — быстрая правка  |  Сохранение пересчитает все суммы без ЗП №"
            ),
            foreground="#b45309" if self.read_only else "#475569",
            font=("Segoe UI", 8, "italic"),
        ).pack(side=tk.LEFT)

        form = ttk.LabelFrame(self, text="Параметры выбранной расценки", padding=10)
        form.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=8)
        form.columnconfigure(1, weight=2)
        form.columnconfigure(3, weight=1)

        mid = ttk.Frame(self, padding=(10, 0))
        mid.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols = ("workshop_name", "op_group_name", "rate_code", "title", "item_scope", "color_scope", "unit", "rate_rub", "is_active", "comment_text")
        self.tree = ttk.Treeview(mid, columns=cols, show="headings", selectmode="browse")
        headers = [
            ("workshop_name", "Цех",                 155, tk.W),
            ("op_group_name", "Операция",             95, tk.W),
            ("rate_code",     "Код",                 120, tk.W),
            ("title",         "Наименование работы", 260, tk.W),
            ("item_scope",    "Изделие",              70, tk.CENTER),
            ("color_scope",   "Цвет",                 66, tk.CENTER),
            ("unit",          "Ед.",                  56, tk.CENTER),
            ("rate_rub",      "Расценка ₽",           86, tk.E),
            ("is_active",     "Вкл",                  40, tk.CENTER),
            ("comment_text",  "Комментарий",         180, tk.W),
        ]
        for cid, title, w, anc in headers:
            self.tree.heading(cid, text=title)
            self.tree.column(cid, width=w, anchor=anc, stretch=(cid in ("title", "comment_text")))

        sb_y = ttk.Scrollbar(mid, orient=tk.VERTICAL, command=self.tree.yview)
        sb_x = ttk.Scrollbar(mid, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.tag_configure("dirty", background="#fef9c3")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Double-1>", self._on_double_click)

        self.var_code = tk.StringVar()
        self.var_title = tk.StringVar()
        self.var_rate = tk.StringVar()
        self.var_unit = tk.StringVar()
        self.var_act = tk.BooleanVar(value=True)
        self.var_comm = tk.StringVar()

        ttk.Label(form, text="Работа:").grid(row=0, column=0, sticky=tk.W, padx=(0, 6), pady=3)
        ttk.Entry(form, textvariable=self.var_title, state="readonly").grid(row=0, column=1, sticky=tk.EW, pady=3)

        ttk.Label(form, text="Расценка (₽):").grid(row=0, column=2, sticky=tk.W, padx=(14, 6), pady=3)
        sub_r = ttk.Frame(form)
        sub_r.grid(row=0, column=3, sticky=tk.W, pady=3)
        self.ent_rate = ttk.Entry(sub_r, textvariable=self.var_rate, width=12, justify=tk.RIGHT, font=("Segoe UI", 9, "bold"))
        self.ent_rate.pack(side=tk.LEFT)
        self.ent_rate.bind("<Return>", lambda _e: self._apply_form_to_row())
        ttk.Label(sub_r, textvariable=self.var_unit, foreground="#475569").pack(side=tk.LEFT, padx=(6, 10))
        self.chk_act = ttk.Checkbutton(sub_r, text="Активно", variable=self.var_act)
        self.chk_act.pack(side=tk.LEFT)

        ttk.Label(form, text="Комментарий:").grid(row=1, column=0, sticky=tk.W, padx=(0, 6), pady=3)
        self.ent_comm = ttk.Entry(form, textvariable=self.var_comm)
        self.ent_comm.grid(row=1, column=1, sticky=tk.EW, pady=3)
        self.ent_comm.bind("<Return>", lambda _e: self._apply_form_to_row())

        btns = ttk.Frame(form)
        btns.grid(row=1, column=2, columnspan=2, sticky=tk.E, pady=3)
        self.btn_apply_row = ttk.Button(btns, text="✓ Применить к строке", command=self._apply_form_to_row)
        self.btn_apply_row.pack(side=tk.LEFT, padx=3)
        self.btn_save_all = tk.Button(
            btns, text="💾 Сохранить расценки и пересчитать ₽",
            bg="#15803d", fg="#ffffff", activebackground="#166534", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=4, cursor="hand2",
            command=self._save_all,
        )
        self.btn_save_all.pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="Закрыть", command=self.destroy).pack(side=tk.LEFT, padx=(4, 0))

        if self.read_only:
            self.ent_rate.configure(state="readonly")
            self.ent_comm.configure(state="readonly")
            self.chk_act.configure(state=tk.DISABLED)
            self.btn_apply_row.configure(state=tk.DISABLED)
            self.btn_save_all.configure(state=tk.DISABLED)

        self.bind("<Escape>", lambda _e: self.destroy())

    @staticmethod
    def _scope_item_lbl(v):
        return {"RAMA": "Рама", "STVORKA": "Створка", "UNIT": "В сборе", "ALL": "Все"}.get(clean_str(v).upper(), v)

    @staticmethod
    def _scope_color_lbl(v):
        return {"WHITE": "Белый", "COLOR": "Цветной", "ALL": "Любой"}.get(clean_str(v).upper(), v)

    def _reload(self):
        try:
            rmap = zie.load_zp_rates()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить CCALC.ZP_RATES:\n{e}", parent=self)
            return
        self.rates_by_code = {k: dict(v) for k, v in rmap.items()}
        self.rates_list = list(self.rates_by_code.values())
        self._dirty_codes.clear()
        self._on_ws_changed()

    def _on_ws_changed(self):
        ws_flt = self.var_ws_filter.get()
        ops = []
        for r in self.rates_list:
            if ws_flt != "Все цеха" and clean_str(r.get("workshop_name")) != ws_flt:
                continue
            op_n = clean_str(r.get("op_group_name"))
            if op_n and op_n not in ops:
                ops.append(op_n)
        vals = ["Все операции"] + ops
        self.cmb_grp.configure(values=vals)
        if self.var_grp_filter.get() not in vals:
            self.var_grp_filter.set("Все операции")
        self._render_tree()

    def _render_tree(self, select_code=None):
        ws_flt = self.var_ws_filter.get()
        op_flt = self.var_grp_filter.get()
        self.tree.delete(*self.tree.get_children())
        idx = 0
        for r in self.rates_list:
            if ws_flt != "Все цеха" and clean_str(r.get("workshop_name")) != ws_flt:
                continue
            if op_flt != "Все операции" and clean_str(r.get("op_group_name")) != op_flt:
                continue
            code = r["rate_code"]
            tag = "dirty" if code in self._dirty_codes else ("even" if idx % 2 == 0 else "odd")
            self.tree.insert(
                "", tk.END, iid=code, tags=(tag,),
                values=(
                    r.get("workshop_name", ""),
                    r.get("op_group_name", ""),
                    code,
                    r.get("title", ""),
                    self._scope_item_lbl(r.get("item_scope")),
                    self._scope_color_lbl(r.get("color_scope")),
                    r.get("unit", ""),
                    f"{ze._to_float(r.get('rate_rub'), 0.0):.2f}",
                    "Да" if int(r.get("is_active", 1)) else "Нет",
                    r.get("comment_text", ""),
                ),
            )
            idx += 1

        target = select_code if (select_code and self.tree.exists(select_code)) else (
            self.tree.get_children()[0] if self.tree.get_children() else None
        )
        if target:
            self.tree.selection_set(target)
            self._on_select()

    def _on_select(self, _evt=None):
        sel = self.tree.selection()
        if not sel:
            return
        r = self.rates_by_code.get(sel[0])
        if not r:
            return
        self.var_code.set(r["rate_code"])
        self.var_title.set(r.get("title", ""))
        self.var_rate.set(f"{ze._to_float(r.get('rate_rub'), 0.0):.2f}")
        self.var_unit.set(f"₽ / {r.get('unit', '')}")
        self.var_act.set(bool(int(r.get("is_active", 1))))
        self.var_comm.set(r.get("comment_text", ""))

    def _apply_form_to_row(self):
        if self.read_only:
            return
        code = self.var_code.get().strip()
        if not code or code not in self.rates_by_code:
            return
        val = round(ze._to_float(self.var_rate.get(), 0.0), 2)
        if val < 0:
            messagebox.showwarning("Расценка", "Расценка не может быть отрицательной.", parent=self)
            return
        r = self.rates_by_code[code]
        r["rate_rub"] = val
        r["is_active"] = 1 if self.var_act.get() else 0
        r["comment_text"] = self.var_comm.get().strip()
        self._dirty_codes.add(code)
        self._render_tree(select_code=code)

    def _on_double_click(self, event):
        if self.read_only:
            return
        if self.tree.identify("region", event.x, event.y) != "cell":
            return
        iid = self.tree.identify_row(event.y)
        col_ident = self.tree.identify_column(event.x)
        if not iid or col_ident != "#8":  # Расценка ₽ (8-й столбец)
            return
        r = self.rates_by_code.get(iid)
        if not r:
            return
        bbox = self.tree.bbox(iid, col_ident)
        if not bbox:
            return
        x, y, w, h = bbox
        if self._inline_entry:
            self._inline_entry.destroy()
            self._inline_entry = None

        ent = ttk.Entry(self.tree, font=("Segoe UI", 9, "bold"), justify=tk.RIGHT)
        ent.place(x=x, y=y, width=max(w, 74), height=h)
        ent.insert(0, f"{ze._to_float(r.get('rate_rub'), 0.0):.2f}")
        ent.select_range(0, tk.END)
        ent.focus_set()
        self._inline_entry = ent

        def _commit(_e=None):
            if not self._inline_entry:
                return
            txt = self._inline_entry.get().strip()
            self._inline_entry.destroy()
            self._inline_entry = None
            val = max(0.0, round(ze._to_float(txt, 0.0), 2))
            r["rate_rub"] = val
            self._dirty_codes.add(iid)
            self._render_tree(select_code=iid)

        def _cancel(_e=None):
            if self._inline_entry:
                self._inline_entry.destroy()
                self._inline_entry = None

        ent.bind("<Return>", _commit)
        ent.bind("<FocusOut>", _commit)
        ent.bind("<Escape>", _cancel)

    def _save_all(self):
        if self.read_only:
            return
        self._apply_form_to_row()
        to_save = [self.rates_by_code[c] for c in self._dirty_codes if c in self.rates_by_code]
        if not to_save:
            to_save = list(self.rates_by_code.values())

        try:
            zie.save_zp_rates_batch(to_save)
            updated_cnt = zie.recompute_izdel_sums_in_db(include_numbered=False)
        except Exception as e:
            messagebox.showerror("Ошибка сохранения расценок", str(e), parent=self)
            return

        self._dirty_codes.clear()
        self._render_tree(select_code=self.var_code.get().strip() or None)
        if self.on_saved:
            self.on_saved()
        messagebox.showinfo(
            "Расценки сохранены",
            f"Сохранено расценок: {len(to_save)}\n"
            f"Обновлены суммы (₽) для {updated_cnt} строк без закрытого ЗП №.",
            parent=self,
        )


class ZPStageWorkplacesDialog(tk.Toplevel):
    """Настройка компьютеров фиксации для всех 5 этапов (Цех 1..4 + Погрузка) из workshop.WORKPLACE."""

    STAGE_ROWS = [
        ("PREP_RAMA",    "Цех 1 (Подготовка) — ПК фиксации РАМ:"),
        ("PREP_STVORKA", "Цех 1 (Подготовка) — ПК фиксации СТВОРОК:"),
        ("IMP_RAMA",     "Цех 2 (Импост/Резина) — ПК фиксации РАМ:"),
        ("IMP_STVORKA",  "Цех 2 (Импост/Резина) — ПК фиксации СТВОРОК:"),
        ("FURN_UNIT",    "Цех 3 (Фурнитура) — ПК фиксации изделия в сборе:"),
        ("GLAZE_UNIT",   "Цех 4 (Штапиковка/ОТК) — ПК фиксации в сборе:"),
        ("LOAD_UNIT",    "Погрузка — ПК фиксации отгрузки/погрузки:"),
    ]

    def __init__(self, parent, read_only=False, on_saved=None):
        super().__init__(parent)
        self.read_only = bool(read_only)
        self.on_saved = on_saved
        self.title("Настройка ПК фиксации — Цеха 1..4 и Погрузка")
        self.geometry("640x390")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.wp_items = zie.fetch_workshop_workplaces()
        self.cfg = zie.load_stage_cfg()
        self.label_to_wp = {"(Не задано)": (None, "")}
        labels = ["(Не задано)"]
        for ip, name in self.wp_items:
            lbl = f"IP {ip} — {name or 'без имени'}"
            labels.append(lbl)
            self.label_to_wp[lbl] = (ip, name)

        box = ttk.Frame(self, padding=14)
        box.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            box,
            text="Назначьте рабочие места (ПК из workshop.WORKPLACE) для автоматической фиксации\nпрохождения каждого этапа (даты подтягиваются из workshop.DETAL_TIME):",
            font=("Segoe UI", 9, "bold"),
            justify=tk.LEFT,
        ).pack(anchor=tk.W, pady=(0, 10))

        def _find_lbl(stage_code):
            cur = self.cfg.get(stage_code) or {}
            cur_ip = cur.get("workplace_ip")
            if cur_ip is None:
                return labels[0]
            for lbl, (ip, _nm) in self.label_to_wp.items():
                if ip == int(cur_ip):
                    return lbl
            extra = f"IP {cur_ip} — {cur.get('workplace_name') or 'задан ранее'}"
            self.label_to_wp[extra] = (int(cur_ip), cur.get("workplace_name") or "")
            labels.append(extra)
            return extra

        grid = ttk.Frame(box)
        grid.pack(fill=tk.X, pady=2)
        grid.columnconfigure(1, weight=1)

        self.vars_by_stage = {}
        self.combos = []
        for r_idx, (scode, stitle) in enumerate(self.STAGE_ROWS):
            ttk.Label(grid, text=stitle, font=("Segoe UI", 9)).grid(row=r_idx, column=0, sticky=tk.W, pady=5, padx=(0, 8))
            var = tk.StringVar(value=_find_lbl(scode))
            self.vars_by_stage[scode] = var
            cb = ttk.Combobox(grid, textvariable=var, values=labels, state="readonly")
            cb.grid(row=r_idx, column=1, sticky=tk.EW, pady=5)
            self.combos.append(cb)

        btns = ttk.Frame(box)
        btns.pack(side=tk.BOTTOM, fill=tk.X, pady=(12, 0))
        ttk.Button(btns, text="Закрыть", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        btn_ok = tk.Button(
            btns, text="💾 Сохранить и обновить фиксации",
            bg="#2563eb", fg="#ffffff", activebackground="#1d4ed8", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=4, cursor="hand2",
            command=self._save,
        )
        btn_ok.pack(side=tk.RIGHT)

        if self.read_only:
            for cb in self.combos:
                cb.configure(state=tk.DISABLED)
            btn_ok.configure(state=tk.DISABLED)

        self.bind("<Escape>", lambda _e: self.destroy())

    def _save(self):
        if self.read_only:
            return
        try:
            for scode, var in self.vars_by_stage.items():
                ip_v, nm_v = self.label_to_wp.get(var.get(), (None, ""))
                zie.save_stage_cfg(scode, ip_v, nm_v)
        except Exception as e:
            messagebox.showerror("Ошибка сохранения", str(e), parent=self)
            return
        cb = self.on_saved
        self.destroy()
        if cb:
            cb()


# ==============================================================================
# ВКЛАДКА 2: «ЗП ИЗДЕЛИЯ» (ПЕРЕКЛЮЧАТЕЛЬ ЦЕХОВ 1..4, ПОГРУЗКА И СВОДКА)
# ==============================================================================
IZDEL_DATE_FILTER_COLS = {"DATE_ZAY", "DATE_SHIP", "STAGE1_DATE", "STAGE2_DATE", "STAGE3_DATE", "STAGE4_DATE", "STAGE5_DATE"}
IZDEL_FILTERABLE_COLS = (
    {"ZP_NUM", "ZP_NUM_2", "ZP_NUM_3", "ZP_NUM_4", "ZP_NUM_5", "ZP_NOW_NUM", "ZAKNUM", "ITEM_LABEL", "UNIT_LABEL", "COLOR_GROUP", "LAM_LABEL"}
    | IZDEL_DATE_FILTER_COLS
)
IZDEL_TOTAL_ROW_IID = "zpi_total_row"


class ZPIzdelTab(ttk.Frame):
    """Вкладка 2: «ЗП Изделия» — расчёт сдельной ЗП по Цехам 1..4, Погрузке и Сводке."""

    def __init__(self, parent, on_back_to_vybor=None, orders_provider=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.orders_provider = orders_provider

        self.active_view = "PREP"   # PREP | IMP | FURN | GLAZE | LOAD | ALL_WORK | SUMMARY
        self.orders_dates_map = {}
        self.orders_ship_map = {}
        self.orders_zay_map = {}
        self.rows_all = []
        self.rows_displayed = []
        self.row_by_iid = {}
        self.context_selected_zaknums = []

        self.column_filters = {}
        self._filter_popup = None

        self.sort_col = "DATE_ZAY"
        self.sort_desc = True
        self._busy = False
        self._loaded_once = False
        self._syncing_x = False
        self._read_only = False
        self._drag_anchor_iid = None
        self._empty_checked_zaks = set()

        self._build_ui()

    @staticmethod
    def _bind_tooltip(widget, text):
        tip = ToolTip(widget)
        widget.bind("<Enter>", lambda e: tip.show_at(text, e.x_root, e.y_root))
        widget.bind("<Leave>", lambda _e: tip.hide())

    def _cur_view_meta(self):
        return zie.WORKSHOP_VIEW_MAP.get(self.active_view, zie.WORKSHOP_VIEWS[0])

    def _cur_cols(self):
        return zie.ZP_IZDEL_COLUMNS_BY_VIEW.get(self.active_view, zie.ZP_IZDEL_COLUMNS_BY_VIEW["PREP"])

    def _cur_zp_col(self):
        return self._cur_view_meta()[2]

    def _cur_stage_date_col(self):
        return self._cur_view_meta()[3]

    def _cur_stage_done_col(self):
        return self._cur_view_meta()[4]

    def _cur_anchors_only(self):
        return bool(self._cur_view_meta()[6])

    def _build_ui(self):
        # 1. Верхняя панель кнопок управления
        top = ttk.Frame(self, padding=(8, 6, 8, 2))
        top.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            btn_back = ttk.Button(top, text="← Заказы", command=self.on_back_to_vybor)
            btn_back.pack(side=tk.LEFT, padx=(0, 6))
            self._bind_tooltip(btn_back, "Вернуться на экран «Заказы»")

        ttk.Label(top, text="ЗП №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_assign_zp = tk.StringVar(value="")
        ent_assign = ttk.Entry(top, textvariable=self.var_assign_zp, width=8, font=("Segoe UI", 9, "bold"))
        ent_assign.pack(side=tk.LEFT, padx=(3, 2))
        ent_assign.bind("<Return>", lambda _e: self.assign_zp_num_to_selected())

        btn_next = ttk.Button(top, text="➕", width=3, command=self.fill_next_zp_num)
        btn_next.pack(side=tk.LEFT, padx=1)
        self._bind_tooltip(btn_next, "Следующий свободный ЗП № для активного цеха")

        self.btn_assign_zp = tk.Button(
            top, text="🏷 Присвоить",
            bg="#7c3aed", fg="#ffffff", activebackground="#6d28d9", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.assign_zp_num_to_selected,
        )
        self.btn_assign_zp.pack(side=tk.LEFT, padx=(3, 2))
        self._bind_tooltip(self.btn_assign_zp, "Присвоить ЗП № выделенным строкам для выбранного цеха")

        self.btn_clr_zp = ttk.Button(top, text="🧹 Снять ЗП №", command=self.clear_zp_num_from_selected)
        self.btn_clr_zp.pack(side=tk.LEFT, padx=2)

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        self.btn_calc_sel = tk.Button(
            top, text="⚡ Пересчитать",
            bg="#2563eb", fg="#ffffff", activebackground="#1d4ed8", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.recalculate_selected_orders,
        )
        self.btn_calc_sel.pack(side=tk.LEFT, padx=2)
        self._bind_tooltip(self.btn_calc_sel, "Пересчитать все показатели Цехов 1..4 и Погрузки для выделенных заказов")

        self.btn_calc_all = tk.Button(
            top, text="⚡ Все",
            bg="#0f766e", fg="#ffffff", activebackground="#115e59", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=8, pady=3, cursor="hand2",
            command=self.recalculate_all_orders,
        )
        self.btn_calc_all.pack(side=tk.LEFT, padx=2)

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        btn_ref = ttk.Button(top, text="🔄", width=3, command=self._on_manual_refresh)
        btn_ref.pack(side=tk.LEFT, padx=1)
        self._bind_tooltip(btn_ref, "Обновить список, подтянуть фиксации из workshop.DETAL_TIME и пересчитать новые")

        ttk.Button(top, text="✕ Фильтры", command=self._reset_filters).pack(side=tk.LEFT, padx=2)

        btn_exp = tk.Button(
            top, text="📊 Excel",
            bg="#15803d", fg="#ffffff", activebackground="#166534", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=3, cursor="hand2",
            command=self.export_excel,
        )
        btn_exp.pack(side=tk.RIGHT, padx=2)
        self._bind_tooltip(btn_exp, "Выгрузить таблицу выбранного цеха (или Сводку) и действующие расценки в Excel")

        btn_wp = ttk.Button(top, text="🖥 ПК фиксации", command=self._open_stage_cfg)
        btn_wp.pack(side=tk.RIGHT, padx=2)
        self._bind_tooltip(btn_wp, "Настроить компьютеры фиксации для Цехов 1..4 и Погрузки")

        btn_rates = tk.Button(
            top, text="💰 Расценки",
            bg="#b45309", fg="#ffffff", activebackground="#92400e", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=3, cursor="hand2",
            command=self._open_rates,
        )
        btn_rates.pack(side=tk.RIGHT, padx=3)
        self._bind_tooltip(btn_rates, "Открыть и редактировать таблицу расценок CCALC.ZP_RATES")

        # 2. Панель переключения цехов (Цех 1..4, Погрузка, Сводка)
        ws_bar = tk.Frame(self, bg="#e2e8f0", padx=8, pady=4)
        ws_bar.pack(side=tk.TOP, fill=tk.X)

        tk.Label(ws_bar, text="Цех / этап:", bg="#e2e8f0", fg="#0f172a", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 6))
        self.ws_buttons = {}
        for v_code, v_title, *_rest in zie.WORKSHOP_VIEWS:
            btn = tk.Button(
                ws_bar,
                text=v_title,
                font=("Segoe UI", 9, "bold"),
                relief=tk.FLAT,
                padx=10,
                pady=3,
                cursor="hand2",
                command=lambda vc=v_code: self._switch_workshop_view(vc),
            )
            btn.pack(side=tk.LEFT, padx=2)
            self.ws_buttons[v_code] = btn

        self.lbl_active_filters = tk.Label(ws_bar, text="", bg="#e2e8f0", fg="#1d4ed8", font=("Segoe UI", 8, "bold"))
        self.lbl_active_filters.pack(side=tk.RIGHT, padx=(8, 0))

        # 3. Строка подсказки
        hint = ttk.Frame(self, padding=(10, 1))
        hint.pack(side=tk.TOP, fill=tk.X)
        self.lbl_hint = ttk.Label(
            hint,
            text="ПКМ по ячейке — меню Access (чертёж, фильтры, сортировка)  |  ЛКМ по шапке — сортировка  |  2×клик по дате — день  |  Ctrl+A — все",
            foreground="#475569",
            font=("Segoe UI", 8, "italic"),
        )
        self.lbl_hint.pack(side=tk.LEFT)

        # 4. Нижние статусные панели (до таблицы)
        self.lbl_status = ttk.Label(
            self, text="ЗП Изделия (Цеха 1..4 + Погрузка) готов к работе",
            font=("Segoe UI", 9, "bold"), foreground="#1d4ed8", padding=(10, 3),
        )
        self.lbl_status.pack(side=tk.BOTTOM, fill=tk.X)

        self.lbl_totals = tk.Label(
            self, text="ИТОГО (0 изд.)",
            bg="#e2e8f0", fg="#0f172a", font=("Segoe UI", 9, "bold"),
            anchor="w", padx=10, pady=5,
        )
        self.lbl_totals.pack(side=tk.BOTTOM, fill=tk.X)

        # 5. Таблица + закреплённая внизу строка «СУММА»
        table_box = ttk.Frame(self, padding=(8, 4))
        table_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.sb_x = ttk.Scrollbar(table_box, orient=tk.HORIZONTAL, command=self._on_hscroll)
        self.sb_x.pack(side=tk.BOTTOM, fill=tk.X)

        totals_wrap = ttk.Frame(table_box)
        totals_wrap.pack(side=tk.BOTTOM, fill=tk.X)

        init_cols = [c[0] for c in self._cur_cols()]
        self.tree_totals = ttk.Treeview(
            totals_wrap, columns=init_cols, show="", height=1, selectmode="none", takefocus=0
        )
        self.tree_totals.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._totals_spacer = ttk.Frame(totals_wrap, width=17)
        self._totals_spacer.pack(side=tk.RIGHT, fill=tk.Y)

        main_wrap = ttk.Frame(table_box)
        main_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(main_wrap, columns=init_cols, show="headings", selectmode="extended")
        self.sb_y = ttk.Scrollbar(main_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=self.sb_y.set, xscrollcommand=self._on_tree_xscroll)
        self.tree_totals.configure(xscrollcommand=self._on_totals_xscroll)

        self.sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree_totals.tag_configure("total_row", background="#dbeafe", foreground="#0f172a", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.tag_configure("stage_done", background="#f0fdf4")
        self.tree.tag_configure("numbered", background="#dcfce7")

        self.tree.bind("<ButtonPress-1>", self._on_tree_button_press, add="+")
        self.tree.bind("<B1-Motion>", self._on_tree_drag_select, add="+")
        self.tree.bind("<ButtonRelease-1>", self._on_tree_button_release, add="+")
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.winfo_toplevel().bind("<Control-KeyPress>", self._on_global_ctrl_key, add="+")
        self.sb_y.bind("<Configure>", self._sync_totals_spacer, add="+")
        self.tree_totals.bind("<Button-1>", lambda _e: "break")

        self._apply_workshop_columns()
        self._update_ws_buttons_style()

    def _update_ws_buttons_style(self):
        for vc, btn in self.ws_buttons.items():
            if vc == self.active_view:
                btn.configure(bg="#2563eb", fg="#ffffff", activebackground="#1d4ed8", activeforeground="#ffffff")
            else:
                btn.configure(bg="#cbd5e1", fg="#0f172a", activebackground="#94a3b8", activeforeground="#0f172a")

        # В «Все цеха» ЗП № подтягивается из «ЗП сейчас», а в «Сводке» у каждого цеха свой ЗП №
        is_readonly_zp = self.active_view in ("SUMMARY", "ALL_WORK")
        st_zp = tk.DISABLED if (self._read_only or is_readonly_zp) else tk.NORMAL
        self.btn_assign_zp.configure(state=st_zp)
        self.btn_clr_zp.configure(state=st_zp)

    def _apply_workshop_columns(self):
        cols_def = self._cur_cols()
        col_ids = [c[0] for c in cols_def]
        self.tree.delete(*self.tree.get_children())
        self.tree_totals.delete(*self.tree_totals.get_children())

        self.tree.configure(columns=col_ids)
        self.tree_totals.configure(columns=col_ids)
        for cid, title, w, fmt in cols_def:
            anc = tk.E if fmt in ("int", "f2", "f3") else (tk.CENTER if fmt in ("date", "dt", "zpnum") else tk.W)
            self.tree.heading(cid, text=title, command=lambda col=cid: self._sort_by(col))
            self.tree.column(cid, width=w, minwidth=42, anchor=anc, stretch=False)
            self.tree_totals.column(cid, width=w, minwidth=42, anchor=anc, stretch=False)

        if self.sort_col not in col_ids:
            self.sort_col = "DATE_ZAY" if "DATE_ZAY" in col_ids else ("DATE_SHIP" if "DATE_SHIP" in col_ids else col_ids[0])
            self.sort_desc = True

    def _switch_workshop_view(self, view_code):
        if view_code == self.active_view:
            return
        self.active_view = view_code
        # Оставляем только фильтры по общим столбцам, присутствующим в новом цехе
        valid_cols = {c[0] for c in self._cur_cols()}
        self.column_filters = {k: v for k, v in self.column_filters.items() if k in valid_cols}
        self._apply_workshop_columns()
        self._update_ws_buttons_style()
        self._render_rows()
        if view_code not in ("SUMMARY", "ALL_WORK"):
            self.fill_next_zp_num(silent=True)

    # ================== СИНХРОНИЗАЦИЯ СТРОКИ «СУММА» ==================
    def _on_hscroll(self, *args):
        self.tree.xview(*args)
        self.tree_totals.xview(*args)

    def _on_tree_xscroll(self, first, last):
        self.sb_x.set(first, last)
        if not self._syncing_x:
            self._syncing_x = True
            try:
                self.tree_totals.xview_moveto(first)
            finally:
                self._syncing_x = False

    def _on_totals_xscroll(self, first, last):
        if not self._syncing_x:
            self._syncing_x = True
            try:
                self.sb_x.set(first, last)
                self.tree.xview_moveto(first)
            finally:
                self._syncing_x = False

    def _sync_totals_column_widths(self, _event=None):
        try:
            for cid, _t, _w, _fmt in self._cur_cols():
                cur_w = self.tree.column(cid, option="width")
                if self.tree_totals.column(cid, option="width") != cur_w:
                    self.tree_totals.column(cid, width=cur_w)
            first, _last = self.tree.xview()
            self.tree_totals.xview_moveto(first)
        except tk.TclError:
            pass

    def _sync_totals_spacer(self, event=None):
        try:
            w = event.width if (event and event.width > 1) else self.sb_y.winfo_width()
            if w > 1:
                self._totals_spacer.configure(width=w)
        except tk.TclError:
            pass

    def set_readonly(self, read_only: bool):
        self._read_only = bool(read_only)
        self._update_ws_buttons_style()

    # ================== ЗАГРУЗКА И АВТОРАСЧЁТ НОВЫХ ЗАКАЗОВ ==================
    def _resolve_orders_map(self, orders_source=None):
        raw_orders = orders_source
        if raw_orders is None and callable(self.orders_provider):
            try:
                raw_orders = self.orders_provider()
            except Exception:
                raw_orders = None

        dates_map = {}
        if raw_orders:
            for item in raw_orders:
                if isinstance(item, dict):
                    zk = clean_str(item.get("zaknum") or item.get("ZAKNUM"))
                    if not zk:
                        continue
                    dt_ship = item.get("date_ship_obj")
                    if dt_ship is None and item.get("date_ship"):
                        dt_ship = parse_db_date(item.get("date_ship"))
                    dt_zay = item.get("date_zay_obj")
                    if dt_zay is None and item.get("date_zay"):
                        dt_zay = parse_db_date(item.get("date_zay"))
                    dates_map[zk] = {"date_ship": dt_ship, "date_zay": dt_zay}
                elif isinstance(item, str) and clean_str(item):
                    dates_map[clean_str(item)] = {"date_ship": None, "date_zay": None}
            if dates_map:
                return dates_map

        return ze.fetch_orders_like_zakazy()

    def _set_orders_maps(self, dates_map):
        self.orders_dates_map = dict(dates_map or {})
        self.orders_ship_map = {zk: info.get("date_ship") for zk, info in self.orders_dates_map.items()}
        self.orders_zay_map = {zk: info.get("date_zay") for zk, info in self.orders_dates_map.items()}

    def on_activate(self, selected_zaknums=None, orders_source=None):
        self.context_selected_zaknums = list(selected_zaknums or [])
        self._loaded_once = True
        self.reload_table(orders_source=orders_source, auto_calc_new=True, sync_workshop=True, highlight_zaknums=self.context_selected_zaknums)
        if not self.var_assign_zp.get().strip():
            self.fill_next_zp_num(silent=True)

    def refresh_if_idle(self, remote_notice=""):
        if not self._loaded_once or self._busy:
            return
        self.reload_table(auto_calc_new=True, sync_workshop=True)
        if remote_notice:
            self.lbl_status.configure(text=remote_notice, foreground="#1d4ed8")

    def _on_manual_refresh(self):
        if self._busy:
            return
        self._empty_checked_zaks.clear()
        self.reload_table(auto_calc_new=True, sync_workshop=True)

    def _reset_filters(self):
        self.column_filters.clear()
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def reload_table(self, preserve_selection_ids=None, orders_source=None,
                     auto_calc_new=False, sync_workshop=False, highlight_zaknums=None):
        try:
            self._set_orders_maps(self._resolve_orders_map(orders_source=orders_source))
        except Exception as e:
            messagebox.showerror("Ошибка загрузки списка заказов", str(e), parent=self)
            return

        order_zaks = list(self.orders_dates_map.keys())
        if order_zaks and not self._read_only:
            try:
                zie.sync_izdel_order_dates(self.orders_dates_map)
            except Exception:
                pass
        if sync_workshop and order_zaks:
            try:
                zie.sync_all_stage_fixations_from_workshop(order_zaks)
            except Exception:
                pass

        try:
            self.rows_all = zie.fetch_zp_izdel_rows_for_zaknums(order_zaks)
        except Exception as e:
            messagebox.showerror("Ошибка чтения CCALC.ZP_IZDEL", str(e), parent=self)
            return

        for r in self.rows_all:
            if r.get("DATE_ZAY") is None:
                zk = clean_str(r.get("ZAKNUM"))
                if zk in self.orders_zay_map and self.orders_zay_map[zk] is not None:
                    r["DATE_ZAY"] = self.orders_zay_map[zk]

        self._render_rows(preserve_selection_ids=preserve_selection_ids, highlight_zaknums=highlight_zaknums)

        existing_zaks_low = {clean_str(r.get("ZAKNUM")).lower() for r in self.rows_all if clean_str(r.get("ZAKNUM"))}
        new_zaks = [
            zk for zk in order_zaks
            if zk.lower() not in existing_zaks_low and zk.lower() not in self._empty_checked_zaks
        ]

        if auto_calc_new and new_zaks and not self._busy and not self._read_only:
            self._run_calc_async(
                sorted(new_zaks),
                date_ship_map={zk: self.orders_ship_map.get(zk) for zk in new_zaks},
                date_zay_map={zk: self.orders_zay_map.get(zk) for zk in new_zaks},
                is_auto_new=True,
                highlight_zaknums=highlight_zaknums,
            )
            return

        v_title = self._cur_view_meta()[1]
        done_col = self._cur_stage_done_col()
        done_cnt = sum(1 for r in self.rows_displayed if int(r.get(done_col) or 0) == 1)
        self.lbl_status.configure(
            text=(
                f"{v_title}: заказов {len(existing_zaks_low)}/{len(order_zaks)}  |  "
                f"Показано строк: {len(self.rows_displayed)} (прошли этап: {done_cnt})"
            ),
            foreground="#15803d",
        )

    def _selected_data_rows(self):
        return [self.row_by_iid[iid] for iid in self.tree.selection() if iid in self.row_by_iid]

    # ================== КАСКАДНЫЕ ФИЛЬТРЫ И СОРТИРОВКА ==================
    @staticmethod
    def _natural_key(val):
        s = clean_str(val)
        if not s:
            return (1, [])
        return (0, [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r'(\d+)', s)])

    def _base_rows_for_view(self):
        if self._cur_anchors_only():
            return [r for r in self.rows_all if int(r.get("IS_UNIT_ANCHOR") or 0) == 1]
        return list(self.rows_all)

    def _row_matches_filters(self, row, exclude_col=None) -> bool:
        fmt_map = {c[0]: c[3] for c in self._cur_cols()}
        for col_id, flt in self.column_filters.items():
            if col_id == exclude_col:
                continue
            op = flt["op"]
            target = flt["value"]

            if col_id in IZDEL_DATE_FILTER_COLS:
                if not eval_column_filter(row.get(col_id), flt, col_type="date"):
                    return False
            elif col_id == "ITEM_LABEL":
                raw_grp = "Рама" if clean_str(row.get("ITEM_TYPE")).upper() == "RAMA" else "Створка"
                def _match_item_lbl(f_obj):
                    f_op = f_obj.get("op")
                    f_val = f_obj.get("value")
                    if f_op == "and":
                        return all(_match_item_lbl(s) for s in (f_val or ()))
                    if f_op == "or":
                        subs = f_val or ()
                        return any(_match_item_lbl(s) for s in subs) if subs else True
                    if f_op == "in" and isinstance(f_val, set) and f_val.issubset({"Рама", "Створка"}):
                        return raw_grp in f_val
                    return eval_column_filter(row.get(col_id), f_obj, col_type="text")
                if not _match_item_lbl(flt):
                    return False
            elif fmt_map.get(col_id) in ("int", "f2", "f3"):
                if not eval_column_filter(row.get(col_id), flt, col_type="number"):
                    return False
            else:
                if not eval_column_filter(row.get(col_id), flt, col_type="text"):
                    return False
        return True

    def _get_rows_for_filter_choices(self, exclude_col):
        return [r for r in self._base_rows_for_view() if self._row_matches_filters(r, exclude_col=exclude_col)]

    def _clear_column_filter(self, col_id):
        self.column_filters.pop(col_id, None)
        self._render_rows()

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
        source_rows = self._get_rows_for_filter_choices(col_id)

        container = ttk.Frame(dlg, padding=10)
        container.pack(fill=tk.BOTH, expand=True)
        ttk.Label(container, text=f"Фильтр по столбцу «{col_title}»", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 6))

        apply_fn = None

        if col_id in IZDEL_DATE_FILTER_COLS:
            is_stage_col = col_id.startswith("STAGE")
            if is_stage_col:
                pr = ttk.Frame(container)
                pr.pack(fill=tk.X, pady=(0, 6))

                def _apply_st_preset(op_name, lbl_txt):
                    self.column_filters[col_id] = {"op": op_name, "value": None, "raw": lbl_txt, "label": ""}
                    self._render_rows()
                    dlg.destroy()
                    self.tree.focus_set()

                ttk.Button(pr, text="✅ Прошли этап", command=lambda: _apply_st_preset("nonempty", "Прошли")).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))
                ttk.Button(pr, text="⏳ Не прошли", command=lambda: _apply_st_preset("empty", "Не прошли")).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

            has_empty = any(parse_db_date(r.get(col_id)) is None for r in source_rows)
            date_objs = sorted({parse_db_date(r.get(col_id)) for r in source_rows if parse_db_date(r.get(col_id)) is not None}, reverse=True)
            date_strs = [format_date_obj(d) for d in date_objs]
            list_keys = ([""] if has_empty else []) + date_strs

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
            init_op = cur_flt["op"] if (cur_flt and cur_flt["op"] in op_to_lbl) else "in"
            var_mode = tk.StringVar(value=op_to_lbl.get(init_op, "Выбор из списка"))

            mode_row = ttk.Frame(container)
            mode_row.pack(fill=tk.X, pady=(0, 6))
            ttk.Label(mode_row, text="Условие:").pack(side=tk.LEFT)
            cmb_mode = ttk.Combobox(mode_row, textvariable=var_mode, values=[m[0] for m in mode_map], state="readonly", width=20)
            cmb_mode.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            body = ttk.Frame(container)
            body.pack(fill=tk.BOTH, expand=True)

            list_panel = ttk.Frame(body)
            check_vars = {}
            pre_sel = cur_flt["value"] if (cur_flt and cur_flt["op"] == "in") else None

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
                disp = EMPTY_FILTER_LBL if ds == "" else ds
                bv = tk.BooleanVar(value=(True if pre_sel is None else (ds in pre_sel)))
                check_vars[ds] = bv
                ttk.Checkbutton(inner, text=disp, variable=bv).pack(anchor=tk.W, padx=4, pady=1)

            input_panel = ttk.Frame(body)
            try:
                from tkcalendar import DateEntry
                has_cal = True
            except ImportError:
                has_cal = False

            def _mk_dw(pf, init_s):
                if has_cal:
                    w = DateEntry(pf, width=14, date_pattern="dd.mm.yyyy", font=("Segoe UI", 9))
                    di = parse_db_date(init_s)
                    if di:
                        w.set_date(di)
                    return w
                return ttk.Combobox(pf, textvariable=tk.StringVar(value=init_s), values=date_strs, width=16)

            init_d1 = init_d2 = ""
            if cur_flt and cur_flt["op"] == "between":
                init_d1, init_d2 = format_date_obj(cur_flt["value"][0]), format_date_obj(cur_flt["value"][1])
            elif cur_flt and cur_flt["op"] in ("eq", "ne", "lt", "gt"):
                init_d1 = format_date_obj(cur_flt["value"])
            elif date_strs:
                init_d1 = init_d2 = date_strs[0]

            row_d1 = ttk.Frame(input_panel)
            row_d1.pack(fill=tk.X, pady=4)
            lbl_d1 = ttk.Label(row_d1, text="Дата:", width=8)
            lbl_d1.pack(side=tk.LEFT)
            w_d1 = _mk_dw(row_d1, init_d1)
            w_d1.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

            row_d2 = ttk.Frame(input_panel)
            ttk.Label(row_d2, text="По:", width=8).pack(side=tk.LEFT)
            w_d2 = _mk_dw(row_d2, init_d2)
            w_d2.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

            def _toggle_dm(_e=None):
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

            cmb_mode.bind("<<ComboboxSelected>>", _toggle_dm)
            _toggle_dm()

            def _apply_date():
                op = lbl_to_op.get(var_mode.get(), "in")
                if op == "in":
                    picked = {k for k, v in check_vars.items() if v.get()}
                    if not picked or len(picked) == len(check_vars):
                        self.column_filters.pop(col_id, None)
                    else:
                        disp_p = [EMPTY_FILTER_LBL if k == "" else k for k in sorted(picked)]
                        self.column_filters[col_id] = merge_column_filter(
                            self.column_filters.get(col_id),
                            {
                                "op": "in", "value": picked,
                                "raw": ", ".join(disp_p[:3]) + ("..." if len(disp_p) > 3 else ""), "label": "Выбрано",
                            },
                            replace_same_in=True,
                        )
                elif op == "between":
                    d1, d2 = parse_db_date(w_d1.get().strip()), parse_db_date(w_d2.get().strip())
                    if not d1 or not d2:
                        messagebox.showwarning("Дата", "Укажите корректные даты.", parent=dlg)
                        return
                    if d1 > d2:
                        d1, d2 = d2, d1
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {
                            "op": "between", "value": (d1, d2),
                            "raw": f"{format_date_obj(d1)}..{format_date_obj(d2)}", "label": "Период",
                        },
                    )
                else:
                    d1 = parse_db_date(w_d1.get().strip())
                    if not d1:
                        messagebox.showwarning("Дата", "Некорректная дата.", parent=dlg)
                        return
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": op, "value": d1, "raw": format_date_obj(d1), "label": var_mode.get()},
                    )
                self._render_rows()
                dlg.destroy()
                self.tree.focus_set()

            apply_fn = _apply_date
            win_w, win_h = 315, 365 if is_stage_col else 330

        else:
            if col_id == "ITEM_LABEL":
                raw_vals = ["Рама", "Створка"]
            else:
                raw_vals = sorted({clean_str(r.get(col_id)) for r in source_rows}, key=lambda s: (s != "", self._natural_key(s)))
            display_vals = [EMPTY_FILTER_LBL if v == "" else v for v in raw_vals]

            is_zp_col = (col_id in zie.ALLOWED_ZP_NUM_COLS) or (col_id == "ZP_NOW_NUM")
            if is_zp_col:
                pr = ttk.Frame(container)
                pr.pack(fill=tk.X, pady=(0, 6))

                def _ap_zp(op_n, lbl_t):
                    self.column_filters[col_id] = {"op": op_n, "value": None, "raw": lbl_t, "label": ""}
                    self._render_rows()
                    dlg.destroy()
                    self.tree.focus_set()

                ttk.Button(pr, text="Только без ЗП №", command=lambda: _ap_zp("empty", "Без ЗП №")).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))
                ttk.Button(pr, text="Только с ЗП №", command=lambda: _ap_zp("nonempty", "С ЗП №")).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

            var_q = tk.StringVar(value=cur_flt["raw"] if (cur_flt and cur_flt["op"] == "contains") else "")
            row_q = ttk.Frame(container)
            row_q.pack(fill=tk.X, pady=(0, 6))
            ttk.Label(row_q, text="Поиск:").pack(side=tk.LEFT)
            ent_q = ttk.Entry(row_q, textvariable=var_q)
            ent_q.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            pre_sel = None
            if cur_flt:
                if cur_flt["op"] == "in":
                    pre_sel = cur_flt["value"]
                elif cur_flt["op"] == "empty":
                    pre_sel = {""}
                elif cur_flt["op"] == "nonempty":
                    pre_sel = {v for v in raw_vals if v != ""}

            check_vars = {v: tk.BooleanVar(value=(True if pre_sel is None else (v in pre_sel))) for v in raw_vals}
            btns_sel = ttk.Frame(container)
            btns_sel.pack(fill=tk.X, pady=(0, 4))

            cv = tk.Canvas(container, bg="#ffffff", highlightthickness=1, highlightbackground="#cbd5e1", height=195)
            sb = ttk.Scrollbar(container, orient=tk.VERTICAL, command=cv.yview)
            cv.configure(yscrollcommand=sb.set)
            sb.pack(side=tk.RIGHT, fill=tk.Y)
            cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            inner = ttk.Frame(cv)
            cv.create_window((0, 0), window=inner, anchor="nw")
            inner.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
            cv.bind("<MouseWheel>", lambda e: cv.yview_scroll(int(-1 * (e.delta / 120)), "units"))

            visible_keys = []

            def _rebuild(*_a):
                ql = var_q.get().strip().lower()
                for w in inner.winfo_children():
                    w.destroy()
                visible_keys.clear()
                for rv, dv in zip(raw_vals, display_vals):
                    if ql and ql not in dv.lower():
                        continue
                    visible_keys.append(rv)
                    ttk.Checkbutton(inner, text=dv, variable=check_vars[rv]).pack(anchor=tk.W, padx=4, pady=1)

            ttk.Button(btns_sel, text="Выбрать все", command=lambda: [check_vars[k].set(True) for k in visible_keys]).pack(side=tk.LEFT)
            ttk.Button(btns_sel, text="Снять все", command=lambda: [check_vars[k].set(False) for k in visible_keys]).pack(side=tk.LEFT, padx=4)
            var_q.trace_add("write", _rebuild)
            _rebuild()
            ent_q.focus_set()

            def _apply_txt():
                picked = {k for k in visible_keys if check_vars[k].get()}
                qt = var_q.get().strip()
                if len(picked) == len(raw_vals) and not qt:
                    self.column_filters.pop(col_id, None)
                elif picked:
                    disp_p = [EMPTY_FILTER_LBL if k == "" else k for k in sorted(picked, key=self._natural_key)]
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {
                            "op": "in", "value": picked,
                            "raw": ", ".join(disp_p[:3]) + ("..." if len(disp_p) > 3 else ""), "label": "Выбрано",
                        },
                        replace_same_in=True,
                    )
                elif qt:
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": "contains", "value": qt.lower(), "raw": qt, "label": "Содержит"},
                    )
                else:
                    self.column_filters.pop(col_id, None)
                self._render_rows()
                dlg.destroy()
                self.tree.focus_set()

            ent_q.bind("<Return>", lambda _e: _apply_txt())
            apply_fn = _apply_txt
            win_w, win_h = 330, 385 if is_zp_col else 340

        btn_bar = ttk.Frame(dlg, padding=(10, 6))
        btn_bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(btn_bar, text="✅ Применить", command=apply_fn).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(btn_bar, text="Сбросить", command=lambda: (self._clear_column_filter(col_id), dlg.destroy())).pack(side=tk.LEFT)
        if self.column_filters:
            ttk.Button(btn_bar, text="Сбросить всё", command=lambda: (self._reset_filters(), dlg.destroy())).pack(side=tk.LEFT, padx=4)

        scr_w, scr_h = self.winfo_screenwidth(), self.winfo_screenheight()
        dlg.geometry(f"{win_w}x{win_h}+{max(10, min(x_root, scr_w - win_w - 20))}+{max(10, min(y_root, scr_h - win_h - 45))}")

    def _sort_by(self, col_id):
        if self.sort_col == col_id:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col_id
            self.sort_desc = False
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def _sort_by_dir(self, col_id, descending=False):
        self.sort_col = col_id
        self.sort_desc = bool(descending)
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def _apply_access_filter(self, col_id, flt_dict):
        self.column_filters[col_id] = merge_column_filter(self.column_filters.get(col_id), flt_dict)
        self._render_rows()

    def _render_rows(self, preserve_selection_ids=None, highlight_zaknums=None):
        cols_def = self._cur_cols()
        fmt_by_col = {c[0]: c[3] for c in cols_def}
        title_by_col = {c[0]: c[1] for c in cols_def}
        zp_col = self._cur_zp_col()
        done_col = self._cur_stage_done_col()

        for cid, base_title, _w, _fmt in cols_def:
            flt_mark = "🔽 " if cid in self.column_filters else ""
            arrow = (" ▼" if self.sort_desc else " ▲") if cid == self.sort_col else ""
            self.tree.heading(cid, text=flt_mark + base_title + arrow)

        if self.column_filters:
            flt_parts = [f"{title_by_col.get(cid, cid)}: {format_filter_short(flt)}" for cid, flt in self.column_filters.items()]
            self.lbl_active_filters.configure(text="Фильтры: " + "  |  ".join(flt_parts))
        else:
            self.lbl_active_filters.configure(text="")

        rows = [r for r in self._base_rows_for_view() if self._row_matches_filters(r)]

        fmt_sort = fmt_by_col.get(self.sort_col, "str")
        if fmt_sort in ("int", "f2", "f3"):
            rows.sort(key=lambda r: ze._to_float(r.get(self.sort_col), 0.0), reverse=self.sort_desc)
        elif fmt_sort == "date":
            rows.sort(key=lambda r: parse_db_date(r.get(self.sort_col)) or date.min, reverse=self.sort_desc)
        elif fmt_sort == "dt":
            rows.sort(
                key=lambda r: r.get(self.sort_col) if isinstance(r.get(self.sort_col), datetime) else datetime.min,
                reverse=self.sort_desc,
            )
        elif fmt_sort == "zpnum":
            rows.sort(key=lambda r: self._natural_key(r.get(self.sort_col)), reverse=self.sort_desc)
        else:
            rows.sort(key=lambda r: clean_str(r.get(self.sort_col)).lower(), reverse=self.sort_desc)

        self.rows_displayed = rows
        self.row_by_iid.clear()
        self.tree.delete(*self.tree.get_children())
        self.tree_totals.delete(*self.tree_totals.get_children())

        sums = {c[0]: 0.0 for c in cols_def if c[3] in ("int", "f2", "f3")}
        restore_iids = []
        hl_set = {clean_str(z).lower() for z in (highlight_zaknums or []) if clean_str(z)}
        done_cnt = 0

        for idx, r in enumerate(rows):
            iid = f"zpi_{r['id']}"
            self.row_by_iid[iid] = r
            if int(r.get(done_col) or 0) == 1:
                done_cnt += 1

            vals = []
            for cid, _t, _w, fmt in cols_def:
                raw = r.get(cid)
                if fmt == "int":
                    iv = int(round(ze._to_float(raw, 0.0)))
                    sums[cid] += iv
                    vals.append("" if (iv == 0 and cid not in ("KONNUM", "NUMIZDELIE")) else str(iv))
                elif fmt == "f3":
                    fv = ze._to_float(raw, 0.0)
                    sums[cid] += fv
                    vals.append("" if abs(fv) < 1e-6 else f"{fv:.3f}")
                elif fmt == "f2":
                    fv = ze._to_float(raw, 0.0)
                    sums[cid] += fv
                    vals.append("" if abs(fv) < 1e-6 else f"{fv:.2f}")
                elif fmt == "date":
                    vals.append(format_date_obj(parse_db_date(raw)) if raw else "")
                elif fmt == "dt":
                    if isinstance(raw, datetime):
                        vals.append(raw.strftime("%d.%m.%Y %H:%M"))
                    elif isinstance(raw, date):
                        vals.append(raw.strftime("%d.%m.%Y"))
                    else:
                        vals.append("")
                else:
                    vals.append(clean_str(raw))

            if clean_str(r.get(zp_col)):
                tag = "numbered"
            elif int(r.get(done_col) or 0) == 1:
                tag = "stage_done"
            else:
                tag = "even" if idx % 2 == 0 else "odd"

            self.tree.insert("", tk.END, iid=iid, values=vals, tags=(tag,))
            if preserve_selection_ids and r['id'] in preserve_selection_ids:
                restore_iids.append(iid)
            elif not preserve_selection_ids and hl_set and clean_str(r.get("ZAKNUM")).lower() in hl_set:
                restore_iids.append(iid)

        first_sum_col = zie.FIRST_SUM_COL_BY_VIEW.get(self.active_view, cols_def[0][0])
        first_sum_idx = next((i for i, c in enumerate(cols_def) if c[0] == first_sum_col), len(cols_def))

        total_vals = []
        for idx_c, (cid, _t, _w, fmt) in enumerate(cols_def):
            if idx_c == 0:
                total_vals.append("СУММА")
            elif cid == "ZAKNUM":
                total_vals.append(f"Стр.: {len(rows)}")
            elif idx_c >= first_sum_idx and fmt == "int":
                iv = int(round(sums[cid]))
                total_vals.append("" if iv == 0 else str(iv))
            elif idx_c >= first_sum_idx and fmt == "f3":
                fv = sums[cid]
                total_vals.append("" if abs(fv) < 1e-6 else f"{fv:.3f}")
            elif idx_c >= first_sum_idx and fmt == "f2":
                fv = sums[cid]
                total_vals.append("" if abs(fv) < 1e-6 else f"{fv:.2f}")
            else:
                total_vals.append("")

        self.tree_totals.insert("", tk.END, iid=IZDEL_TOTAL_ROW_IID, values=total_vals, tags=("total_row",))
        self._sync_totals_column_widths()

        if restore_iids:
            self.tree.selection_set(restore_iids)
            self.tree.see(restore_iids[0])

        # Нижняя сводная строка в зависимости от активного цеха
        if self.active_view == "PREP":
            self.lbl_totals.configure(
                text=(
                    f"ЦЕХ 1 ({len(rows)} изд. | Прошли: {done_cnt})  ||  "
                    f"Пила: {sums['SUM_SAW']:.2f} ₽ • Арм.: {sums['SUM_ARM']:.2f} ₽ • "
                    f"Дрен.: {sums['SUM_DREN']:.2f} ₽ • Сварка: {sums['SUM_WELD']:.2f} ₽ • "
                    f"Зачистка: {sums['SUM_CLEAN']:.2f} ₽  ==>  ИТОГО: {sums['SUM_PREP_TOTAL']:.2f} ₽"
                )
            )
        elif self.active_view == "IMP":
            self.lbl_totals.configure(
                text=(
                    f"ЦЕХ 2 ({len(rows)} изд. | Прошли: {done_cnt})  ||  "
                    f"Импост: {sums['SUM_IMPOST']:.2f} ₽ ({int(sums['IMP_JOINTS_CNT'])} т.с., порог×2: {int(sums['POROG_POINTS_CNT'])}) • "
                    f"Подст.: {sums['SUM_BRUS']:.2f} ₽ ({sums['BRUS_M']:.2f} м) • "
                    f"Резина: {sums['SUM_REZINA']:.2f} ₽ ({sums['REZINA_M']:.2f} м) • "
                    f"Покраска: {sums['SUM_PAINT']:.2f} ₽ (1-ст: {int(sums['PAINT_CORNERS_1S_CNT'])}, 2-ст: {int(sums['PAINT_CORNERS_2S_CNT'])})  ==>  "
                    f"ИТОГО: {sums['SUM_IMP_TOTAL']:.2f} ₽"
                )
            )
        elif self.active_view == "FURN":
            self.lbl_totals.configure(
                text=(
                    f"ЦЕХ 3 ({len(rows)} собр. изд. | Прошли: {done_cnt})  ||  "
                    f"Компл. фурн.: {int(sums['FURN_KOMPL_CNT'])} • Петли дв.: {int(sums['PETLI_DVER_CNT'])} • "
                    f"Ответки зам.: {int(sums['OTVETKA_ZAMOK_CNT'])} • Штульп ×2: {int(sums['SHTULP_POINTS_CNT'])}  ==>  "
                    f"ИТОГО: {sums['SUM_FURN_TOTAL']:.2f} ₽"
                )
            )
        elif self.active_view == "GLAZE":
            self.lbl_totals.configure(
                text=(
                    f"ЦЕХ 4 ({len(rows)} собр. изд. | Прошли: {done_cnt})  ||  "
                    f"СП ≤25 кг: {int(sums['SP_LE25_CNT'])} шт • СП >25 кг: {int(sums['SP_GT25_CNT'])} шт • "
                    f"Сэндв.: {sums['SENDVICH_PERIM_M']:.2f} м (Штап.: {sums['SUM_SHTAP']:.2f} ₽) • "
                    f"ОТК глух.: {int(sums['OTK_GLUHAR_CNT'])} / со ств.: {int(sums['OTK_STV_CNT'])} ({sums['SUM_OTK']:.2f} ₽)  ==>  "
                    f"ИТОГО: {sums['SUM_GLAZE_TOTAL']:.2f} ₽"
                )
            )
        elif self.active_view == "LOAD":
            self.lbl_totals.configure(
                text=(
                    f"ПОГРУЗКА ({len(rows)} собр. изд. | Общий вес: {sums['UNIT_VES_KG']:.1f} кг | Прошли: {done_cnt})  ||  "
                    f"До 100 кг: {int(sums['LOAD_LE100_CNT'])} шт • Свыше 100 кг: {int(sums['LOAD_GT100_CNT'])} шт  ==>  "
                    f"ИТОГО: {sums['SUM_LOAD_TOTAL']:.2f} ₽"
                )
            )
        elif self.active_view == "ALL_WORK":
            self.lbl_totals.configure(
                text=(
                    f"ВСЕ ЦЕХА без Погрузки ({len(rows)} изд. | ЗП № из «ЗП сейчас»)  ||  "
                    f"Цех 1: {sums['SUM_PREP_TOTAL']:.2f} ₽ • Цех 2: {sums['SUM_IMP_TOTAL']:.2f} ₽ • "
                    f"Цех 3: {sums['SUM_FURN_TOTAL']:.2f} ₽ • Цех 4: {sums['SUM_GLAZE_TOTAL']:.2f} ₽  ==>  "
                    f"ИТОГО: {sums['SUM_ALL_NO_LOAD']:.2f} ₽"
                )
            )
        else:
            self.lbl_totals.configure(
                text=(
                    f"СВОДКА ({len(rows)} собр. изд. | Вес: {sums['UNIT_VES_KG']:.1f} кг)  ||  "
                    f"Цех 1: {sums['UNIT_SUM_PREP']:.2f} • Цех 2: {sums['UNIT_SUM_IMP']:.2f} • "
                    f"Цех 3: {sums['SUM_FURN_TOTAL']:.2f} • Цех 4: {sums['SUM_GLAZE_TOTAL']:.2f} • "
                    f"Погр.: {sums['SUM_LOAD_TOTAL']:.2f}  ==>  ВСЕГО: {sums['SUM_ALL_TOTAL']:.2f} ₽"
                )
            )

    # ================== НУМЕРАЦИЯ ЗП № (РАЗДЕЛЬНО ПО ЦЕХАМ) И ПЕРЕСЧЁТ ==================
    def fill_next_zp_num(self, silent=False):
        zp_col = self._cur_zp_col()
        try:
            nxt = zie.get_next_izdel_zp_num(zp_col=zp_col)
            self.var_assign_zp.set(nxt)
            if not silent:
                self.lbl_status.configure(text=f"Следующий ЗП № ({self._cur_view_meta()[1]}): {nxt}", foreground="#1d4ed8")
        except Exception as e:
            if not silent:
                messagebox.showerror("Ошибка БД", str(e), parent=self)

    def assign_zp_num_to_selected(self):
        if self._read_only or self.active_view in ("SUMMARY", "ALL_WORK"):
            return
        selected_rows = self._selected_data_rows()
        if not selected_rows:
            messagebox.showwarning("Присвоение ЗП №", "Сначала выделите строки в таблице.", parent=self)
            return
        new_zp = self.var_assign_zp.get().strip()
        if not new_zp:
            messagebox.showwarning("Присвоение ЗП №", "Укажите номер в поле «ЗП №» (или нажмите «➕»).", parent=self)
            return

        zp_col = self._cur_zp_col()
        already = [r for r in selected_rows if clean_str(r.get(zp_col))]
        unnumbered = [r for r in selected_rows if not clean_str(r.get(zp_col))]
        target_rows = selected_rows

        if already:
            ans = messagebox.askyesnocancel(
                "Уже пронумерованные строки",
                f"В цехе «{self._cur_view_meta()[1]}» у {len(already)} из {len(selected_rows)} выделенных уже есть ЗП №.\n"
                f"Присваиваемый номер: ЗП № {new_zp}\n\n"
                f"• «Да» — перезаписать ЗП № у ВСЕХ выделенных ({len(selected_rows)} стр.)\n"
                f"• «Нет» — присвоить ТОЛЬКО непронумерованным ({len(unnumbered)} стр.)\n"
                f"• «Отмена» — отменить",
                parent=self,
            )
            if ans is None:
                return
            if ans is False:
                if not unnumbered:
                    return
                target_rows = unnumbered

        try:
            zie.assign_zp_num_to_izdel_rows([r['id'] for r in target_rows], new_zp, zp_col=zp_col)
        except Exception as e:
            messagebox.showerror("Ошибка записи ЗП №", str(e), parent=self)
            return

        self.reload_table(preserve_selection_ids={r['id'] for r in selected_rows})
        self.lbl_status.configure(
            text=f"✅ Присвоен ЗП № «{new_zp}» ({self._cur_view_meta()[1]}) для {len(target_rows)} строк",
            foreground="#15803d",
        )

    def clear_zp_num_from_selected(self):
        if self._read_only or self.active_view in ("SUMMARY", "ALL_WORK"):
            return
        zp_col = self._cur_zp_col()
        selected_rows = self._selected_data_rows()
        numbered = [r for r in selected_rows if clean_str(r.get(zp_col))]
        if not numbered:
            messagebox.showinfo("Снятие ЗП №", "У выделенных строк ЗП № не заполнен.", parent=self)
            return
        if not messagebox.askyesno("Снятие ЗП №", f"Очистить «ЗП №» ({self._cur_view_meta()[1]}) у {len(numbered)} строк?", parent=self):
            return
        try:
            zie.assign_zp_num_to_izdel_rows([r['id'] for r in numbered], "", zp_col=zp_col)
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e), parent=self)
            return
        self.reload_table(preserve_selection_ids={r['id'] for r in selected_rows})

    def _set_busy(self, busy, status_text=None):
        self._busy = busy
        st = tk.DISABLED if (busy or self._read_only) else tk.NORMAL
        self.btn_calc_sel.configure(state=st)
        self.btn_calc_all.configure(state=st)
        if status_text:
            self.lbl_status.configure(text=status_text, foreground="#b45309" if busy else "#15803d")

    def _confirm_recalc_with_zp_warning(self, zaks, bulk_mode=False):
        clean_zaks = sorted({clean_str(z) for z in zaks if clean_str(z)})
        if not clean_zaks:
            return []
        try:
            db_info = zie.check_orders_in_zp_izdel_db(clean_zaks)
        except Exception:
            db_info = {}

        numbered = [(zk, (db_info.get(zk.lower()) or {}).get("zp_nums") or []) for zk in clean_zaks if (db_info.get(zk.lower()) or {}).get("zp_nums")]
        unnumbered = [zk for zk in clean_zaks if not ((db_info.get(zk.lower()) or {}).get("zp_nums"))]

        if not numbered:
            if bulk_mode:
                return unnumbered if messagebox.askyesno("Пересчёт изделий", f"Пересчитать показатели Цехов 1..4 и Погрузки для {len(unnumbered)} заказов?", parent=self) else []
            return unnumbered

        prev = "\n".join(f"• {zk} — {', '.join(zps)}" for zk, zps in numbered[:10])
        if len(numbered) > 10:
            prev += f"\n... и ещё {len(numbered) - 10} заказов."

        if not unnumbered:
            ok = messagebox.askyesno(
                "⚠ Предупреждение: есть ЗП №",
                f"У выбранных заказов ({len(numbered)} шт.) уже присвоены номера ЗП:\n\n{prev}\n\nПересчитать их изделия?",
                parent=self,
            )
            return clean_zaks if ok else []

        if bulk_mode:
            ans = messagebox.askyesnocancel(
                "⚠ Предупреждение: есть заказы с ЗП №",
                f"Всего заказов: {len(clean_zaks)} (без ЗП №: {len(unnumbered)}, с ЗП №: {len(numbered)}).\n\n{prev}\n\n"
                f"• «Да» — пересчитать ТОЛЬКО без ЗП № ({len(unnumbered)} шт.)\n"
                f"• «Нет» — пересчитать ВСЕ включая с ЗП № ({len(clean_zaks)} шт.)\n"
                f"• «Отмена» — отменить",
                parent=self,
            )
            if ans is None:
                return []
            return unnumbered if ans else clean_zaks

        ans = messagebox.askyesnocancel(
            "⚠ Предупреждение: есть заказы с ЗП №",
            f"Среди выбранных есть заказы с ЗП № ({len(numbered)} шт.):\n\n{prev}\n\n"
            f"• «Да» — пересчитать ВСЕ выбранные ({len(clean_zaks)} шт.)\n"
            f"• «Нет» — пересчитать ТОЛЬКО без ЗП № ({len(unnumbered)} шт.)\n"
            f"• «Отмена» — отменить",
            parent=self,
        )
        if ans is None:
            return []
        return clean_zaks if ans else unnumbered

    def recalculate_selected_orders(self):
        if self._busy or self._read_only:
            return
        zaks = {clean_str(r['ZAKNUM']) for r in self._selected_data_rows() if r.get('ZAKNUM')}
        if not zaks and self.context_selected_zaknums:
            zaks.update(self.context_selected_zaknums)
        if not zaks:
            messagebox.showwarning("Пересчёт изделий", "Выделите нужные строки в таблице «ЗП Изделия» (мышью или Ctrl+A).", parent=self)
            return
        target = self._confirm_recalc_with_zp_warning(zaks, bulk_mode=False)
        if not target:
            return
        self._run_calc_async(
            target,
            date_ship_map={zk: self.orders_ship_map.get(zk) for zk in target if zk in self.orders_ship_map},
            date_zay_map={zk: self.orders_zay_map.get(zk) for zk in target if zk in self.orders_zay_map},
        )

    def recalculate_all_orders(self):
        if self._busy or self._read_only:
            return
        try:
            self._set_orders_maps(self._resolve_orders_map())
        except Exception as e:
            messagebox.showerror("Ошибка списка заказов", str(e), parent=self)
            return
        all_zaks = sorted(self.orders_dates_map.keys())
        if not all_zaks:
            return
        target = self._confirm_recalc_with_zp_warning(all_zaks, bulk_mode=True)
        if not target:
            return
        self._empty_checked_zaks.clear()
        self._run_calc_async(
            target,
            date_ship_map={zk: self.orders_ship_map.get(zk) for zk in target},
            date_zay_map={zk: self.orders_zay_map.get(zk) for zk in target},
        )

    def _run_calc_async(self, zaknums, date_ship_map=None, date_zay_map=None, is_auto_new=False, highlight_zaknums=None):
        prefix = "Автопересчёт новых изделий" if is_auto_new else "Расчёт ЗП Изделия"
        self._set_busy(True, f"{prefix}: {len(zaknums)} зак....")
        req_zaks = list(zaknums)

        def _worker():
            try:
                def _prog(msg):
                    self.after(0, lambda m=msg: self.lbl_status.configure(text=m, foreground="#b45309") if self.winfo_exists() else None)
                stats = zie.calculate_and_save_zp_izdel(
                    req_zaks, date_ship_map=date_ship_map, date_zay_map=date_zay_map, progress_cb=_prog
                )
                self.after(0, lambda s=stats: self._on_calc_done(s, None, is_auto_new, req_zaks, highlight_zaknums))
            except Exception as e:
                self.after(0, lambda err=e: self._on_calc_done(None, err, is_auto_new, req_zaks, None))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_calc_done(self, stats, err, is_auto_new=False, req_zaks=None, highlight_zaknums=None):
        self._set_busy(False)
        if not self.winfo_exists():
            return
        if err is not None:
            self.lbl_status.configure(text=f"⚠ Ошибка расчёта изделий: {err}", foreground="#b91c1c")
            if not is_auto_new:
                messagebox.showerror("Ошибка расчёта ЗП Изделия", str(err), parent=self)
            return

        self.reload_table(auto_calc_new=False, sync_workshop=False, highlight_zaknums=highlight_zaknums)
        if req_zaks:
            present = {clean_str(r.get("ZAKNUM")).lower() for r in self.rows_all}
            for zk in req_zaks:
                if clean_str(zk).lower() not in present:
                    self._empty_checked_zaks.add(clean_str(zk).lower())

        lbl_act = "Автопересчёт новых" if is_auto_new else "Пересчитано"
        self.lbl_status.configure(
            text=f"✅ {lbl_act}: заказов {stats['orders']}, изделий {stats['saved']}  |  Показано: {len(self.rows_displayed)}",
            foreground="#15803d",
        )

    # ================== МЫШЬ, CTRL+A, ДВОЙНОЙ КЛИК ПО ДАТАМ, ПКМ ==================
    def _on_tree_button_press(self, event):
        if self.tree.identify_region(event.x, event.y) in ("cell", "tree"):
            self._drag_anchor_iid = self.tree.identify_row(event.y) or None
            self.tree.focus_set()
        else:
            self._drag_anchor_iid = None

    def _on_tree_drag_select(self, event):
        self._sync_totals_column_widths(event)
        if not self._drag_anchor_iid or (event.state & 0x0004) or (event.state & 0x0001):
            return
        cur_iid = self.tree.identify_row(event.y)
        if not cur_iid or not self.tree.exists(self._drag_anchor_iid):
            return
        children = self.tree.get_children()
        try:
            i1, i2 = children.index(self._drag_anchor_iid), children.index(cur_iid)
        except ValueError:
            return
        lo, hi = (i1, i2) if i1 <= i2 else (i2, i1)
        self.tree.selection_set(children[lo:hi + 1])
        self.tree.focus(cur_iid)

    def _on_tree_button_release(self, event):
        self._drag_anchor_iid = None
        self._sync_totals_column_widths(event)

    def _select_all_visible(self):
        children = self.tree.get_children()
        if not children:
            return
        self.tree.selection_set(children)
        self.tree.focus(children[0])
        self.tree.focus_set()
        self.lbl_status.configure(text=f"✅ Выделены все отображаемые строки: {len(children)} шт.", foreground="#1d4ed8")

    @staticmethod
    def _is_ctrl_a_event(event) -> bool:
        ks = (getattr(event, "keysym", "") or "").lower()
        kc = getattr(event, "keycode", 0)
        return ks in ("a", "cyrillic_ef") or (ks == "??" and kc == 65)

    def _on_ctrl_key(self, event):
        if not self._is_ctrl_a_event(event) or isinstance(event.widget, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox)):
            return
        self._select_all_visible()
        return "break"

    def _on_global_ctrl_key(self, event):
        if not self.winfo_exists() or not self.winfo_ismapped():
            return
        if not self._is_ctrl_a_event(event) or isinstance(event.widget, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox)):
            return
        try:
            if event.widget.winfo_toplevel() != self.winfo_toplevel():
                return
        except Exception:
            return
        self._select_all_visible()
        return "break"

    def _on_double_click(self, event):
        if self.tree.identify("region", event.x, event.y) != "cell":
            return
        iid = self.tree.identify_row(event.y)
        col_ident = self.tree.identify_column(event.x)
        if not iid or not col_ident:
            return
        cols_def = self._cur_cols()
        col_idx = int(col_ident.lstrip("#")) - 1
        if not (0 <= col_idx < len(cols_def)):
            return
        col_key, col_title = cols_def[col_idx][0], cols_def[col_idx][1]
        if col_key not in IZDEL_DATE_FILTER_COLS:
            return

        row = self.row_by_iid.get(iid)
        if not row:
            return
        target_dt = parse_db_date(row.get(col_key))
        target_str = format_date_obj(target_dt) if target_dt else ""
        disp_lbl = target_str if target_str else EMPTY_FILTER_LBL

        cur_flt = self.column_filters.get(col_key)
        is_same = bool(
            cur_flt
            and (
                (cur_flt.get("op") == "in" and cur_flt.get("value") == {target_str})
                or (cur_flt.get("op") == "eq" and target_dt is not None and cur_flt.get("value") == target_dt)
                or (cur_flt.get("op") == "empty" and target_dt is None)
            )
        )
        if is_same:
            self.column_filters.pop(col_key, None)
            self._render_rows()
            self.tree.focus_set()
            self.lbl_status.configure(text=f"✕ Снят фильтр «{col_title}» — показано {len(self.rows_displayed)} стр.", foreground="#15803d")
        else:
            new_day_flt = (
                {"op": "eq", "value": target_dt, "raw": disp_lbl, "label": "="}
                if target_dt is not None
                else {"op": "empty", "value": None, "raw": disp_lbl, "label": ""}
            )
            self.column_filters[col_key] = merge_column_filter(cur_flt, new_day_flt)
            self._render_rows()
            self.tree.focus_set()
            self.lbl_status.configure(text=f"🔍 Фильтр «{col_title}» = {disp_lbl}: показано {len(self.rows_displayed)} стр. (мышь / Ctrl+A)", foreground="#1d4ed8")

    def _open_construction_drawing(self, row):
        if ConstructionCanvas is None or not row:
            return
        zaknum = clean_str(row.get('ZAKNUM'))
        konid = int(row.get('KONID') or 0)
        konnum = int(row.get('KONNUM') or 0)
        target_id = konid if konid > 0 else konnum

        dlg = tk.Toplevel(self)
        lbl_it = row.get('UNIT_LABEL') if self._cur_anchors_only() else row.get('ITEM_LABEL', '')
        dlg.title(f"Чертёж — {zaknum} К{konnum} ({lbl_it})")
        dlg.geometry("760x760")
        dlg.transient(self)
        cv = ConstructionCanvas(dlg, compact=False)
        cv.pack(fill=tk.BOTH, expand=True)

        matched = None
        if fetch_order_constructions_geometry is not None:
            try:
                items = fetch_order_constructions_geometry(zaknum)
                if konid > 0:
                    matched = next((it for it in items if int(it.get('konid') or 0) == konid), None)
                if matched is None and konnum > 0:
                    matched = next((it for it in items if int(it.get('konnum') or 0) == konnum), None)
            except Exception:
                matched = None
        if matched is not None:
            cv.set_data(matched)
        else:
            cv.load_construction(zaknum, target_id)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())

    def _on_right_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        cols_def = self._cur_cols()
        if region == "heading":
            return "break"

        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        row = self.row_by_iid.get(iid)
        if not row:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
            self.tree.focus(iid)

        col_ident = self.tree.identify_column(event.x)
        try:
            col_idx = int(col_ident.lstrip("#")) - 1
        except Exception:
            col_idx = 0
        if not (0 <= col_idx < len(cols_def)):
            col_idx = 0

        col_id, col_title, _w, fmt = cols_def[col_idx]
        vals = self.tree.item(iid, "values") or ()
        cell_disp = clean_str(vals[col_idx] if col_idx < len(vals) else "")
        cell_d = parse_db_date(row.get(col_id)) if col_id in IZDEL_DATE_FILTER_COLS else None
        if col_id in IZDEL_DATE_FILTER_COLS:
            col_type = "date"
            cell_disp = format_date_obj(cell_d) if cell_d else ""
        elif fmt in ("int", "f2", "f3"):
            col_type = "number"
        else:
            col_type = "text"

        zaknum = clean_str(row.get('ZAKNUM'))
        konnum = int(row.get('KONNUM') or 0)
        lbl_it = clean_str(row.get('UNIT_LABEL') if self._cur_anchors_only() else row.get('ITEM_LABEL', ''))

        show_access_cell_menu(
            self, event.x_root, event.y_root,
            col_id=col_id,
            col_title=col_title,
            col_type=col_type,
            cell_display=cell_disp,
            cell_date_obj=cell_d,
            has_col_filter=(col_id in self.column_filters),
            has_any_filter=bool(self.column_filters),
            on_sort=self._sort_by_dir,
            on_apply_filter=self._apply_access_filter,
            on_clear_col_filter=self._clear_column_filter,
            on_clear_all_filters=self._reset_filters,
            on_open_list_filter=(self._open_column_filter_popup if col_id in IZDEL_FILTERABLE_COLS else None),
            preview_label=f"🖼 Показать чертёж ({zaknum} К{konnum} {lbl_it})".strip(),
            on_preview=(lambda r=row: self._open_construction_drawing(r)) if ConstructionCanvas is not None else None,
            copy_order_value=zaknum,
        )
        return "break"

    def _open_rates(self):
        ZPRatesDialog(
            self,
            read_only=self._read_only,
            initial_workshop=self.active_view,
            on_saved=lambda: self.reload_table(auto_calc_new=False),
        )

    def _open_stage_cfg(self):
        ZPStageWorkplacesDialog(
            self,
            read_only=self._read_only,
            on_saved=lambda: self.reload_table(auto_calc_new=False, sync_workshop=True),
        )

    def export_excel(self):
        rows_out = self.rows_displayed if self.rows_displayed else self._base_rows_for_view()
        if not rows_out:
            messagebox.showwarning("Экспорт Excel", "Нет данных для выгрузки.", parent=self)
            return
        dst = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"ZP_Izdel_{self.active_view}_{date.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not dst:
            return
        try:
            rmap = zie.load_zp_rates()
            zie.export_zp_izdel_to_excel(rows_out, dst, view_code=self.active_view, rates_map=rmap)
            self.lbl_status.configure(
                text=f"✅ Выгружено «{self._cur_view_meta()[1]}» ({len(rows_out)} стр.): {dst}",
                foreground="#15803d",
            )
        except Exception as e:
            messagebox.showerror("Ошибка экспорта Excel", str(e), parent=self)


# ==============================================================================
# ВКЛАДКА «ЗП СЕЙЧАС»: РЕДАКТОР РАСЦЕНОК (CCALC.ZP_NOW_RATES) И ЭКРАН ZPNowTab
# ==============================================================================
class ZPNowRatesDialog(tk.Toplevel):
    """Редактор таблицы «Расценки» для вкладки «ЗП сейчас» (CCALC.ZP_NOW_RATES, точность до 3 знаков)."""

    def __init__(self, parent, read_only=False, on_saved=None):
        super().__init__(parent)
        self.read_only = bool(read_only)
        self.on_saved = on_saved
        self.rates_list = []
        self.rates_by_code = {}
        self._dirty_codes = set()
        self._inline_entry = None

        self.title("Расценки «ЗП сейчас» (CCALC.ZP_NOW_RATES)")
        self.geometry("1020x640")
        self.minsize(840, 480)
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self._reload()

    def _build_ui(self):
        top = ttk.Frame(self, padding=(10, 8))
        top.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(
            top,
            text=(
                "Режим просмотра (редактирование недоступно)"
                if self.read_only
                else "Таблица расценок «ЗП сейчас» (23 опции)  |  Двойной клик по «Расценка ₽» — быстрая правка (поддержка до 3 знаков, напр. 548.205)"
            ),
            foreground="#b45309" if self.read_only else "#334155",
            font=("Segoe UI", 9, "bold" if not self.read_only else "italic"),
        ).pack(side=tk.LEFT)

        form = ttk.LabelFrame(self, text="Редактирование выбранной расценки", padding=10)
        form.pack(side=tk.BOTTOM, fill=tk.X, padx=10, pady=8)
        form.columnconfigure(1, weight=2)
        form.columnconfigure(3, weight=1)

        mid = ttk.Frame(self, padding=(10, 0))
        mid.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols = ("num", "rate_code", "title", "unit", "rate_rub", "is_active", "comment_text")
        self.tree = ttk.Treeview(mid, columns=cols, show="headings", selectmode="browse")
        headers = [
            ("num",          "№",               38, tk.CENTER),
            ("rate_code",    "Код",            120, tk.W),
            ("title",        "Опция",          170, tk.W),
            ("unit",         "Ед. изм.",        72, tk.CENTER),
            ("rate_rub",     "Расценка ₽",      98, tk.E),
            ("is_active",    "Вкл",             44, tk.CENTER),
            ("comment_text", "Правило расчёта", 420, tk.W),
        ]
        for cid, title, w, anc in headers:
            self.tree.heading(cid, text=title)
            self.tree.column(cid, width=w, anchor=anc, stretch=(cid == "comment_text"))

        sb_y = ttk.Scrollbar(mid, orient=tk.VERTICAL, command=self.tree.yview)
        sb_x = ttk.Scrollbar(mid, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.tag_configure("dirty", background="#fef9c3")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Double-1>", self._on_double_click)

        self.var_code = tk.StringVar()
        self.var_title = tk.StringVar()
        self.var_rate = tk.StringVar()
        self.var_unit = tk.StringVar()
        self.var_act = tk.BooleanVar(value=True)
        self.var_comm = tk.StringVar()

        ttk.Label(form, text="Опция:").grid(row=0, column=0, sticky=tk.W, padx=(0, 6), pady=3)
        ttk.Entry(form, textvariable=self.var_title, state="readonly").grid(row=0, column=1, sticky=tk.EW, pady=3)

        ttk.Label(form, text="Расценка (₽):").grid(row=0, column=2, sticky=tk.W, padx=(14, 6), pady=3)
        sub_r = ttk.Frame(form)
        sub_r.grid(row=0, column=3, sticky=tk.W, pady=3)
        self.ent_rate = ttk.Entry(sub_r, textvariable=self.var_rate, width=12, justify=tk.RIGHT, font=("Segoe UI", 9, "bold"))
        self.ent_rate.pack(side=tk.LEFT)
        self.ent_rate.bind("<Return>", lambda _e: self._apply_form_to_row())
        ttk.Label(sub_r, textvariable=self.var_unit, foreground="#475569").pack(side=tk.LEFT, padx=(6, 10))
        self.chk_act = ttk.Checkbutton(sub_r, text="Включено", variable=self.var_act)
        self.chk_act.pack(side=tk.LEFT)

        ttk.Label(form, text="Комментарий:").grid(row=1, column=0, sticky=tk.W, padx=(0, 6), pady=3)
        self.ent_comm = ttk.Entry(form, textvariable=self.var_comm)
        self.ent_comm.grid(row=1, column=1, sticky=tk.EW, pady=3)
        self.ent_comm.bind("<Return>", lambda _e: self._apply_form_to_row())

        btns = ttk.Frame(form)
        btns.grid(row=1, column=2, columnspan=2, sticky=tk.E, pady=3)
        self.btn_reset = ttk.Button(btns, text="🔄 Сброс по умолч.", command=self._reset_defaults)
        self.btn_reset.pack(side=tk.LEFT, padx=3)
        self.btn_apply_row = ttk.Button(btns, text="✓ Применить", command=self._apply_form_to_row)
        self.btn_apply_row.pack(side=tk.LEFT, padx=3)
        self.btn_save_all = tk.Button(
            btns, text="💾 Сохранить расценки",
            bg="#15803d", fg="#ffffff", activebackground="#166534", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=12, pady=4, cursor="hand2",
            command=self._save_all,
        )
        self.btn_save_all.pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text="Закрыть", command=self.destroy).pack(side=tk.LEFT, padx=(4, 0))

        if self.read_only:
            self.ent_rate.configure(state="readonly")
            self.ent_comm.configure(state="readonly")
            self.chk_act.configure(state=tk.DISABLED)
            self.btn_reset.configure(state=tk.DISABLED)
            self.btn_apply_row.configure(state=tk.DISABLED)
            self.btn_save_all.configure(state=tk.DISABLED)

        self.bind("<Escape>", lambda _e: self.destroy())

    def _reload(self):
        try:
            rmap = ze.load_zp_now_rates()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить CCALC.ZP_NOW_RATES:\n{e}", parent=self)
            return
        self.rates_by_code = {k: dict(v) for k, v in rmap.items()}
        self.rates_list = list(self.rates_by_code.values())
        self._dirty_codes.clear()
        self._render_tree()

    def _render_tree(self, select_code=None):
        self.tree.delete(*self.tree.get_children())
        for idx, r in enumerate(self.rates_list, start=1):
            code = r["rate_code"]
            tag = "dirty" if code in self._dirty_codes else ("even" if idx % 2 == 1 else "odd")
            self.tree.insert(
                "", tk.END, iid=code, tags=(tag,),
                values=(
                    idx,
                    code,
                    r.get("title", ""),
                    r.get("unit", ""),
                    ze.format_rate_3dec(r.get("rate_rub", 0.0)),
                    "Да" if int(r.get("is_active", 1)) else "Нет",
                    r.get("comment_text", ""),
                ),
            )
        target = select_code if (select_code and self.tree.exists(select_code)) else (
            self.tree.get_children()[0] if self.tree.get_children() else None
        )
        if target:
            self.tree.selection_set(target)
            self._on_select()

    def _on_select(self, _evt=None):
        sel = self.tree.selection()
        if not sel:
            return
        r = self.rates_by_code.get(sel[0])
        if not r:
            return
        self.var_code.set(r["rate_code"])
        self.var_title.set(r.get("title", ""))
        self.var_rate.set(ze.format_rate_3dec(r.get("rate_rub", 0.0)))
        self.var_unit.set(f"₽ / {r.get('unit', '')}")
        self.var_act.set(bool(int(r.get("is_active", 1))))
        self.var_comm.set(r.get("comment_text", ""))

    def _apply_form_to_row(self):
        if self.read_only:
            return
        code = self.var_code.get().strip()
        if not code or code not in self.rates_by_code:
            return
        val = round(ze._to_float(self.var_rate.get(), 0.0), 3)
        if val < 0:
            messagebox.showwarning("Расценка", "Расценка не может быть отрицательной.", parent=self)
            return
        r = self.rates_by_code[code]
        r["rate_rub"] = val
        r["is_active"] = 1 if self.var_act.get() else 0
        r["comment_text"] = self.var_comm.get().strip()
        self._dirty_codes.add(code)
        self._render_tree(select_code=code)

    def _on_double_click(self, event):
        if self.read_only:
            return
        if self.tree.identify("region", event.x, event.y) != "cell":
            return
        iid = self.tree.identify_row(event.y)
        col_ident = self.tree.identify_column(event.x)
        if not iid or col_ident != "#5":  # Расценка ₽
            return
        r = self.rates_by_code.get(iid)
        if not r:
            return
        bbox = self.tree.bbox(iid, col_ident)
        if not bbox:
            return
        x, y, w, h = bbox
        if self._inline_entry:
            self._inline_entry.destroy()
            self._inline_entry = None

        ent = ttk.Entry(self.tree, font=("Segoe UI", 9, "bold"), justify=tk.RIGHT)
        ent.place(x=x, y=y, width=max(w, 82), height=h)
        ent.insert(0, ze.format_rate_3dec(r.get("rate_rub", 0.0)))
        ent.select_range(0, tk.END)
        ent.focus_set()
        self._inline_entry = ent

        def _commit(_e=None):
            if not self._inline_entry:
                return
            txt = self._inline_entry.get().strip()
            self._inline_entry.destroy()
            self._inline_entry = None
            val = max(0.0, round(ze._to_float(txt, 0.0), 3))
            r["rate_rub"] = val
            self._dirty_codes.add(iid)
            self._render_tree(select_code=iid)

        def _cancel(_e=None):
            if self._inline_entry:
                self._inline_entry.destroy()
                self._inline_entry = None

        ent.bind("<Return>", _commit)
        ent.bind("<FocusOut>", _commit)
        ent.bind("<Escape>", _cancel)

    def _save_all(self):
        if self.read_only:
            return
        self._apply_form_to_row()
        to_save = [self.rates_by_code[c] for c in self._dirty_codes if c in self.rates_by_code]
        if not to_save:
            to_save = list(self.rates_by_code.values())
        try:
            ze.save_zp_now_rates_batch(to_save)
        except Exception as e:
            messagebox.showerror("Ошибка сохранения расценок", str(e), parent=self)
            return
        self._dirty_codes.clear()
        self._render_tree(select_code=self.var_code.get().strip() or None)
        if self.on_saved:
            self.on_saved()
        messagebox.showinfo("Расценки сохранены", f"Сохранено расценок: {len(to_save)}.\nТаблица «ЗП сейчас» пересчитана.", parent=self)

    def _reset_defaults(self):
        if self.read_only:
            return
        if not messagebox.askyesno("Сброс расценок", "Восстановить актуальные расценки «ЗП сейчас» по умолчанию?", parent=self):
            return
        try:
            ze.reset_zp_now_rates_to_defaults()
        except Exception as e:
            messagebox.showerror("Ошибка сброса", str(e), parent=self)
            return
        self._reload()
        if self.on_saved:
            self.on_saved()


ZP_NOW_FILTERABLE_COLS = {"ZP_NUM", "ZAKNUM", "DATE_ZAY", "DATE_SHIP", "COLOR"}
ZP_NOW_DATE_FILTER_COLS = {"DATE_ZAY", "DATE_SHIP"}
ZP_NOW_TOTAL_IID = "zp_now_total_row"


class ZPNowTab(ttk.Frame):
    """Вкладка 2: «ЗП сейчас» — расчёт ЗП по действующим расценкам (23 опции + ИТОГО) из CCALC.ZP."""

    def __init__(self, parent, on_back_to_vybor=None, orders_provider=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.orders_provider = orders_provider

        self.orders_dates_map = {}
        self.orders_ship_map = {}
        self.orders_zay_map = {}
        self.rates_map = {}
        self.raw_zp_rows = []
        self.rows_all = []
        self.rows_displayed = []
        self.row_by_iid = {}
        self.context_selected_zaknums = []

        self.display_mode = "RUB"   # "RUB" (₽ Суммы) | "QTY" (Кол-во)
        self.column_filters = {}
        self._filter_popup = None

        self.sort_col = "DATE_ZAY"
        self.sort_desc = True
        self._busy = False
        self._loaded_once = False
        self._syncing_x = False
        self._read_only = False
        self._drag_anchor_iid = None
        self._empty_checked_zaks = set()

        self._build_ui()

    @staticmethod
    def _bind_tooltip(widget, text):
        tip = ToolTip(widget)
        widget.bind("<Enter>", lambda e: tip.show_at(text, e.x_root, e.y_root))
        widget.bind("<Leave>", lambda _e: tip.hide())

    def _build_ui(self):
        top = ttk.Frame(self, padding=(8, 6, 8, 4))
        top.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            btn_back = ttk.Button(top, text="← Заказы", command=self.on_back_to_vybor)
            btn_back.pack(side=tk.LEFT, padx=(0, 6))
            self._bind_tooltip(btn_back, "Вернуться на экран «Заказы»")

        ttk.Label(top, text="ЗП №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_assign_zp = tk.StringVar(value="")
        ent_assign = ttk.Entry(top, textvariable=self.var_assign_zp, width=8, font=("Segoe UI", 9, "bold"))
        ent_assign.pack(side=tk.LEFT, padx=(3, 2))
        ent_assign.bind("<Return>", lambda _e: self.assign_zp_num_to_selected())

        btn_next = ttk.Button(top, text="➕", width=3, command=self.fill_next_zp_num)
        btn_next.pack(side=tk.LEFT, padx=1)
        self._bind_tooltip(btn_next, "Подставить следующий свободный ЗП №")

        self.btn_assign_zp = tk.Button(
            top, text="🏷 Присвоить",
            bg="#7c3aed", fg="#ffffff", activebackground="#6d28d9", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.assign_zp_num_to_selected,
        )
        self.btn_assign_zp.pack(side=tk.LEFT, padx=(3, 2))
        self._bind_tooltip(self.btn_assign_zp, "Присвоить ЗП № выделенным конструкциям в CCALC.ZP")

        self.btn_clr_zp = ttk.Button(top, text="🧹 Снять ЗП №", command=self.clear_zp_num_from_selected)
        self.btn_clr_zp.pack(side=tk.LEFT, padx=2)

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        self.btn_calc_sel = tk.Button(
            top, text="⚡ Пересчитать",
            bg="#2563eb", fg="#ffffff", activebackground="#1d4ed8", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.recalculate_selected_orders,
        )
        self.btn_calc_sel.pack(side=tk.LEFT, padx=2)
        self._bind_tooltip(self.btn_calc_sel, "Пересчитать выделенные заказы в CCALC.ZP")

        self.btn_calc_all = tk.Button(
            top, text="⚡ Все",
            bg="#0f766e", fg="#ffffff", activebackground="#115e59", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=8, pady=3, cursor="hand2",
            command=self.recalculate_all_orders,
        )
        self.btn_calc_all.pack(side=tk.LEFT, padx=2)

        ttk.Separator(top, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        btn_ref = ttk.Button(top, text="🔄", width=3, command=self._on_manual_refresh)
        btn_ref.pack(side=tk.LEFT, padx=1)
        self._bind_tooltip(btn_ref, "Обновить данные из CCALC.ZP и расценки")

        ttk.Button(top, text="✕ Фильтры", command=self._reset_filters).pack(side=tk.LEFT, padx=2)

        self.btn_mode = tk.Button(
            top, text="₽ Суммы",
            bg="#334155", fg="#ffffff", activebackground="#1e293b", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self._toggle_display_mode,
        )
        self.btn_mode.pack(side=tk.LEFT, padx=(6, 2))
        self._bind_tooltip(self.btn_mode, "Переключить отображение ячеек опций: «₽ Суммы» ↔ «Кол-во (м², м, шт)»")

        # Правый блок: Excel, По ЗП №, Расценки
        btn_exp = tk.Button(
            top, text="📊 Excel",
            bg="#15803d", fg="#ffffff", activebackground="#166534", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.export_excel,
        )
        btn_exp.pack(side=tk.RIGHT, padx=2)
        self._bind_tooltip(btn_exp, "Выгрузить отфильтрованные строки «ЗП сейчас» в Excel (3 листа)")

        btn_exp_zp = tk.Button(
            top, text="📊 По ЗП №",
            bg="#0369a1", fg="#ffffff", activebackground="#075985", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=9, pady=3, cursor="hand2",
            command=self.export_by_zp_num,
        )
        btn_exp_zp.pack(side=tk.RIGHT, padx=2)
        self._bind_tooltip(btn_exp_zp, "Выгрузить ведомость «ЗП сейчас» по выбранному ЗП № в Excel")

        btn_rates = tk.Button(
            top, text="💰 Расценки",
            bg="#b45309", fg="#ffffff", activebackground="#92400e", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=3, cursor="hand2",
            command=self._open_rates,
        )
        btn_rates.pack(side=tk.RIGHT, padx=3)
        self._bind_tooltip(btn_rates, "Открыть и редактировать таблицу «Расценки» (CCALC.ZP_NOW_RATES)")

        # Подсказка и активные фильтры
        hint = ttk.Frame(self, padding=(10, 1))
        hint.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(
            hint,
            text="ПКМ по ячейке — меню Access (чертёж, фильтры, сортировка)  |  ЛКМ по шапке — сортировка  |  2×клик по дате — день  |  Ctrl+A — все",
            foreground="#475569",
            font=("Segoe UI", 8, "italic"),
        ).pack(side=tk.LEFT)

        self.lbl_active_filters = ttk.Label(hint, text="", foreground="#1d4ed8", font=("Segoe UI", 8, "bold"))
        self.lbl_active_filters.pack(side=tk.RIGHT, padx=(8, 0))

        # Нижние статусные панели (до таблицы)
        self.lbl_status = ttk.Label(
            self, text="ЗП сейчас готов к работе",
            font=("Segoe UI", 9, "bold"), foreground="#1d4ed8", padding=(10, 3),
        )
        self.lbl_status.pack(side=tk.BOTTOM, fill=tk.X)

        self.lbl_totals = tk.Label(
            self, text="ИТОГО (0 констр.)",
            bg="#e2e8f0", fg="#0f172a", font=("Segoe UI", 9, "bold"),
            anchor="w", padx=10, pady=5,
        )
        self.lbl_totals.pack(side=tk.BOTTOM, fill=tk.X)

        # Таблица + закреплённая внизу строка «СУММА»
        table_box = ttk.Frame(self, padding=(8, 4))
        table_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        col_ids = [c[0] for c in ze.ZP_NOW_DISPLAY_COLUMNS]

        self.sb_x = ttk.Scrollbar(table_box, orient=tk.HORIZONTAL, command=self._on_hscroll)
        self.sb_x.pack(side=tk.BOTTOM, fill=tk.X)

        totals_wrap = ttk.Frame(table_box)
        totals_wrap.pack(side=tk.BOTTOM, fill=tk.X)

        self.tree_totals = ttk.Treeview(
            totals_wrap, columns=col_ids, show="", height=1, selectmode="none", takefocus=0
        )
        self.tree_totals.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._totals_spacer = ttk.Frame(totals_wrap, width=17)
        self._totals_spacer.pack(side=tk.RIGHT, fill=tk.Y)

        main_wrap = ttk.Frame(table_box)
        main_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(main_wrap, columns=col_ids, show="headings", selectmode="extended")
        self.sb_y = ttk.Scrollbar(main_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=self.sb_y.set, xscrollcommand=self._on_tree_xscroll)
        self.tree_totals.configure(xscrollcommand=self._on_totals_xscroll)

        self.sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        for cid, title, w, fmt in ze.ZP_NOW_DISPLAY_COLUMNS:
            anc = tk.E if fmt in ("int", "f2", "f3") else (tk.CENTER if fmt in ("date", "zpnum") else tk.W)
            self.tree.heading(cid, text=title, command=lambda col=cid: self._sort_by(col))
            self.tree.column(cid, width=w, minwidth=46, anchor=anc, stretch=False)
            self.tree_totals.column(cid, width=w, minwidth=46, anchor=anc, stretch=False)

        self.tree_totals.tag_configure("total_row", background="#dbeafe", foreground="#0f172a", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.tag_configure("numbered", background="#dcfce7")

        self.tree.bind("<ButtonPress-1>", self._on_tree_button_press, add="+")
        self.tree.bind("<B1-Motion>", self._on_tree_drag_select, add="+")
        self.tree.bind("<ButtonRelease-1>", self._on_tree_button_release, add="+")
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.winfo_toplevel().bind("<Control-KeyPress>", self._on_global_ctrl_key, add="+")
        self.sb_y.bind("<Configure>", self._sync_totals_spacer, add="+")
        self.tree_totals.bind("<Button-1>", lambda _e: "break")

    # ================== СИНХРОНИЗАЦИЯ СТРОКИ «СУММА» ==================
    def _on_hscroll(self, *args):
        self.tree.xview(*args)
        self.tree_totals.xview(*args)

    def _on_tree_xscroll(self, first, last):
        self.sb_x.set(first, last)
        if not self._syncing_x:
            self._syncing_x = True
            try:
                self.tree_totals.xview_moveto(first)
            finally:
                self._syncing_x = False

    def _on_totals_xscroll(self, first, last):
        if not self._syncing_x:
            self._syncing_x = True
            try:
                self.sb_x.set(first, last)
                self.tree.xview_moveto(first)
            finally:
                self._syncing_x = False

    def _sync_totals_column_widths(self, _event=None):
        try:
            for cid, _t, _w, _fmt in ze.ZP_NOW_DISPLAY_COLUMNS:
                cur_w = self.tree.column(cid, option="width")
                if self.tree_totals.column(cid, option="width") != cur_w:
                    self.tree_totals.column(cid, width=cur_w)
            first, _last = self.tree.xview()
            self.tree_totals.xview_moveto(first)
        except tk.TclError:
            pass

    def _sync_totals_spacer(self, event=None):
        try:
            w = event.width if (event and event.width > 1) else self.sb_y.winfo_width()
            if w > 1:
                self._totals_spacer.configure(width=w)
        except tk.TclError:
            pass

    def set_readonly(self, read_only: bool):
        self._read_only = bool(read_only)
        st = tk.DISABLED if self._read_only else tk.NORMAL
        self.btn_assign_zp.configure(state=st)
        self.btn_clr_zp.configure(state=st)
        self.btn_calc_sel.configure(state=st)
        self.btn_calc_all.configure(state=st)

    def _toggle_display_mode(self):
        self.display_mode = "QTY" if self.display_mode == "RUB" else "RUB"
        if self.display_mode == "RUB":
            self.btn_mode.configure(text="₽ Суммы", bg="#334155")
        else:
            self.btn_mode.configure(text="🔢 Кол-во", bg="#0369a1")
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    # ================== ЗАГРУЗКА ИЗ CCALC.ZP + РАСЦЕНКИ ==================
    def _resolve_orders_map(self, orders_source=None):
        raw_orders = orders_source
        if raw_orders is None and callable(self.orders_provider):
            try:
                raw_orders = self.orders_provider()
            except Exception:
                raw_orders = None

        dates_map = {}
        if raw_orders:
            for item in raw_orders:
                if isinstance(item, dict):
                    zk = clean_str(item.get("zaknum") or item.get("ZAKNUM"))
                    if not zk:
                        continue
                    dt_ship = item.get("date_ship_obj")
                    if dt_ship is None and item.get("date_ship"):
                        dt_ship = parse_db_date(item.get("date_ship"))
                    dt_zay = item.get("date_zay_obj")
                    if dt_zay is None and item.get("date_zay"):
                        dt_zay = parse_db_date(item.get("date_zay"))
                    dates_map[zk] = {"date_ship": dt_ship, "date_zay": dt_zay}
                elif isinstance(item, str) and clean_str(item):
                    dates_map[clean_str(item)] = {"date_ship": None, "date_zay": None}
            if dates_map:
                return dates_map
        return ze.fetch_orders_like_zakazy()

    def _set_orders_maps(self, dates_map):
        self.orders_dates_map = dict(dates_map or {})
        self.orders_ship_map = {zk: info.get("date_ship") for zk, info in self.orders_dates_map.items()}
        self.orders_zay_map = {zk: info.get("date_zay") for zk, info in self.orders_dates_map.items()}

    def on_activate(self, selected_zaknums=None, orders_source=None):
        self.context_selected_zaknums = list(selected_zaknums or [])
        self._loaded_once = True
        self.reload_table(orders_source=orders_source, auto_calc_new=True, highlight_zaknums=self.context_selected_zaknums)
        if not self.var_assign_zp.get().strip():
            self.fill_next_zp_num(silent=True)

    def refresh_if_idle(self, remote_notice=""):
        if not self._loaded_once or self._busy:
            return
        self.reload_table(auto_calc_new=True)
        if remote_notice:
            self.lbl_status.configure(text=remote_notice, foreground="#1d4ed8")

    def _on_manual_refresh(self):
        if self._busy:
            return
        self._empty_checked_zaks.clear()
        self.reload_table(auto_calc_new=True)

    def _reset_filters(self):
        self.column_filters.clear()
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def reload_table(self, preserve_selection_ids=None, orders_source=None,
                     auto_calc_new=False, highlight_zaknums=None):
        try:
            self._set_orders_maps(self._resolve_orders_map(orders_source=orders_source))
            self.rates_map = ze.load_zp_now_rates()
        except Exception as e:
            messagebox.showerror("Ошибка загрузки «ЗП сейчас»", str(e), parent=self)
            return

        order_zaks = list(self.orders_dates_map.keys())
        if order_zaks and not self._read_only:
            try:
                ze.sync_order_dates(self.orders_dates_map)
            except Exception:
                pass

        try:
            self.raw_zp_rows = ze.fetch_zp_rows_for_zaknums(order_zaks)
        except Exception as e:
            messagebox.showerror("Ошибка чтения CCALC.ZP", str(e), parent=self)
            return

        for r in self.raw_zp_rows:
            if r.get("DATE_ZAY") is None:
                zk = clean_str(r.get("ZAKNUM"))
                if zk in self.orders_zay_map and self.orders_zay_map[zk] is not None:
                    r["DATE_ZAY"] = self.orders_zay_map[zk]

        self.rows_all = [ze.compute_zp_now_row(r, self.rates_map) for r in self.raw_zp_rows]
        self._render_rows(preserve_selection_ids=preserve_selection_ids, highlight_zaknums=highlight_zaknums)

        existing_zaks_low = {clean_str(r.get("ZAKNUM")).lower() for r in self.rows_all if clean_str(r.get("ZAKNUM"))}
        new_zaks = [
            zk for zk in order_zaks
            if zk.lower() not in existing_zaks_low and zk.lower() not in self._empty_checked_zaks
        ]
        if auto_calc_new and new_zaks and not self._busy and not self._read_only:
            self._run_calc_async(
                sorted(new_zaks),
                date_ship_map={zk: self.orders_ship_map.get(zk) for zk in new_zaks},
                date_zay_map={zk: self.orders_zay_map.get(zk) for zk in new_zaks},
                is_auto_new=True,
                highlight_zaknums=highlight_zaknums,
            )
            return

        self.lbl_status.configure(
            text=(
                f"ЗП сейчас: заказов {len(existing_zaks_low)}/{len(order_zaks)}  |  "
                f"Конструкций: {len(self.rows_all)}"
                + (f"  |  Показано: {len(self.rows_displayed)}" if self.column_filters else "")
            ),
            foreground="#15803d",
        )

    def _selected_data_rows(self):
        return [self.row_by_iid[iid] for iid in self.tree.selection() if iid in self.row_by_iid]

    # ================== КАСКАДНЫЕ ФИЛЬТРЫ И СОРТИРОВКА ==================
    @staticmethod
    def _natural_key(val):
        s = clean_str(val)
        if not s:
            return (1, [])
        return (0, [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r'(\d+)', s)])

    def _row_matches_filters(self, row, exclude_col=None) -> bool:
        fmt_map = {c[0]: c[3] for c in ze.ZP_NOW_DISPLAY_COLUMNS}
        for col_id, flt in self.column_filters.items():
            if col_id == exclude_col:
                continue
            if col_id in ZP_NOW_DATE_FILTER_COLS:
                if not eval_column_filter(row.get(col_id), flt, col_type="date"):
                    return False
            elif col_id in ze.ZP_NOW_OPT_SET:
                val_key = f"QTY_{col_id}" if self.display_mode == "QTY" else col_id
                if not eval_column_filter(row.get(val_key), flt, col_type="number"):
                    return False
            elif fmt_map.get(col_id) in ("int", "f2", "f3"):
                if not eval_column_filter(row.get(col_id), flt, col_type="number"):
                    return False
            else:
                if not eval_column_filter(row.get(col_id), flt, col_type="text"):
                    return False
        return True

    def _get_rows_for_filter_choices(self, exclude_col):
        return [r for r in self.rows_all if self._row_matches_filters(r, exclude_col=exclude_col)]

    def _clear_column_filter(self, col_id):
        self.column_filters.pop(col_id, None)
        self._render_rows()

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
        source_rows = self._get_rows_for_filter_choices(col_id)

        container = ttk.Frame(dlg, padding=10)
        container.pack(fill=tk.BOTH, expand=True)
        ttk.Label(container, text=f"Фильтр по столбцу «{col_title}»", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 6))

        apply_fn = None

        if col_id in ZP_NOW_DATE_FILTER_COLS:
            has_empty = any(parse_db_date(r.get(col_id)) is None for r in source_rows)
            date_objs = sorted({parse_db_date(r.get(col_id)) for r in source_rows if parse_db_date(r.get(col_id)) is not None}, reverse=True)
            date_strs = [format_date_obj(d) for d in date_objs]
            list_keys = ([""] if has_empty else []) + date_strs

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
            init_op = cur_flt["op"] if (cur_flt and cur_flt["op"] in op_to_lbl) else "in"
            var_mode = tk.StringVar(value=op_to_lbl.get(init_op, "Выбор из списка"))

            mode_row = ttk.Frame(container)
            mode_row.pack(fill=tk.X, pady=(0, 6))
            ttk.Label(mode_row, text="Условие:").pack(side=tk.LEFT)
            cmb_mode = ttk.Combobox(mode_row, textvariable=var_mode, values=[m[0] for m in mode_map], state="readonly", width=20)
            cmb_mode.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            body = ttk.Frame(container)
            body.pack(fill=tk.BOTH, expand=True)

            list_panel = ttk.Frame(body)
            check_vars = {}
            pre_sel = cur_flt["value"] if (cur_flt and cur_flt["op"] == "in") else None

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
                disp = EMPTY_FILTER_LBL if ds == "" else ds
                bv = tk.BooleanVar(value=(True if pre_sel is None else (ds in pre_sel)))
                check_vars[ds] = bv
                ttk.Checkbutton(inner, text=disp, variable=bv).pack(anchor=tk.W, padx=4, pady=1)

            input_panel = ttk.Frame(body)
            try:
                from tkcalendar import DateEntry
                has_cal = True
            except ImportError:
                has_cal = False

            def _mk_dw(pf, init_s):
                if has_cal:
                    w = DateEntry(pf, width=14, date_pattern="dd.mm.yyyy", font=("Segoe UI", 9))
                    di = parse_db_date(init_s)
                    if di:
                        w.set_date(di)
                    return w
                return ttk.Combobox(pf, textvariable=tk.StringVar(value=init_s), values=date_strs, width=16)

            init_d1 = init_d2 = ""
            if cur_flt and cur_flt["op"] == "between":
                init_d1, init_d2 = format_date_obj(cur_flt["value"][0]), format_date_obj(cur_flt["value"][1])
            elif cur_flt and cur_flt["op"] in ("eq", "ne", "lt", "gt"):
                init_d1 = format_date_obj(cur_flt["value"])
            elif date_strs:
                init_d1 = init_d2 = date_strs[0]

            row_d1 = ttk.Frame(input_panel)
            row_d1.pack(fill=tk.X, pady=4)
            lbl_d1 = ttk.Label(row_d1, text="Дата:", width=8)
            lbl_d1.pack(side=tk.LEFT)
            w_d1 = _mk_dw(row_d1, init_d1)
            w_d1.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

            row_d2 = ttk.Frame(input_panel)
            ttk.Label(row_d2, text="По:", width=8).pack(side=tk.LEFT)
            w_d2 = _mk_dw(row_d2, init_d2)
            w_d2.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

            def _toggle_dm(_e=None):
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

            cmb_mode.bind("<<ComboboxSelected>>", _toggle_dm)
            _toggle_dm()

            def _apply_date():
                op = lbl_to_op.get(var_mode.get(), "in")
                if op == "in":
                    picked = {k for k, v in check_vars.items() if v.get()}
                    if not picked or len(picked) == len(check_vars):
                        self.column_filters.pop(col_id, None)
                    else:
                        disp_p = [EMPTY_FILTER_LBL if k == "" else k for k in sorted(picked)]
                        self.column_filters[col_id] = merge_column_filter(
                            self.column_filters.get(col_id),
                            {
                                "op": "in", "value": picked,
                                "raw": ", ".join(disp_p[:3]) + ("..." if len(disp_p) > 3 else ""), "label": "Выбрано",
                            },
                            replace_same_in=True,
                        )
                elif op == "between":
                    d1, d2 = parse_db_date(w_d1.get().strip()), parse_db_date(w_d2.get().strip())
                    if not d1 or not d2:
                        messagebox.showwarning("Дата", "Укажите корректные даты.", parent=dlg)
                        return
                    if d1 > d2:
                        d1, d2 = d2, d1
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {
                            "op": "between", "value": (d1, d2),
                            "raw": f"{format_date_obj(d1)}..{format_date_obj(d2)}", "label": "Период",
                        },
                    )
                else:
                    d1 = parse_db_date(w_d1.get().strip())
                    if not d1:
                        messagebox.showwarning("Дата", "Некорректная дата.", parent=dlg)
                        return
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": op, "value": d1, "raw": format_date_obj(d1), "label": var_mode.get()},
                    )
                self._render_rows()
                dlg.destroy()
                self.tree.focus_set()

            apply_fn = _apply_date
            win_w, win_h = 315, 330

        else:
            raw_vals = sorted({clean_str(r.get(col_id)) for r in source_rows}, key=lambda s: (s != "", self._natural_key(s)))
            display_vals = [EMPTY_FILTER_LBL if v == "" else v for v in raw_vals]

            if col_id == "ZP_NUM":
                pr = ttk.Frame(container)
                pr.pack(fill=tk.X, pady=(0, 6))

                def _ap_zp(op_n, lbl_t):
                    self.column_filters[col_id] = {"op": op_n, "value": None, "raw": lbl_t, "label": ""}
                    self._render_rows()
                    dlg.destroy()
                    self.tree.focus_set()

                ttk.Button(pr, text="Только без ЗП №", command=lambda: _ap_zp("empty", "Без ЗП №")).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))
                ttk.Button(pr, text="Только с ЗП №", command=lambda: _ap_zp("nonempty", "С ЗП №")).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

            var_q = tk.StringVar(value=cur_flt["raw"] if (cur_flt and cur_flt["op"] == "contains") else "")
            row_q = ttk.Frame(container)
            row_q.pack(fill=tk.X, pady=(0, 6))
            ttk.Label(row_q, text="Поиск:").pack(side=tk.LEFT)
            ent_q = ttk.Entry(row_q, textvariable=var_q)
            ent_q.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            pre_sel = None
            if cur_flt:
                if cur_flt["op"] == "in":
                    pre_sel = cur_flt["value"]
                elif cur_flt["op"] == "empty":
                    pre_sel = {""}
                elif cur_flt["op"] == "nonempty":
                    pre_sel = {v for v in raw_vals if v != ""}

            check_vars = {v: tk.BooleanVar(value=(True if pre_sel is None else (v in pre_sel))) for v in raw_vals}
            btns_sel = ttk.Frame(container)
            btns_sel.pack(fill=tk.X, pady=(0, 4))

            cv = tk.Canvas(container, bg="#ffffff", highlightthickness=1, highlightbackground="#cbd5e1", height=195)
            sb = ttk.Scrollbar(container, orient=tk.VERTICAL, command=cv.yview)
            cv.configure(yscrollcommand=sb.set)
            sb.pack(side=tk.RIGHT, fill=tk.Y)
            cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            inner = ttk.Frame(cv)
            cv.create_window((0, 0), window=inner, anchor="nw")
            inner.bind("<Configure>", lambda _e: cv.configure(scrollregion=cv.bbox("all")))
            cv.bind("<MouseWheel>", lambda e: cv.yview_scroll(int(-1 * (e.delta / 120)), "units"))

            visible_keys = []

            def _rebuild(*_a):
                ql = var_q.get().strip().lower()
                for w in inner.winfo_children():
                    w.destroy()
                visible_keys.clear()
                for rv, dv in zip(raw_vals, display_vals):
                    if ql and ql not in dv.lower():
                        continue
                    visible_keys.append(rv)
                    ttk.Checkbutton(inner, text=dv, variable=check_vars[rv]).pack(anchor=tk.W, padx=4, pady=1)

            ttk.Button(btns_sel, text="Выбрать все", command=lambda: [check_vars[k].set(True) for k in visible_keys]).pack(side=tk.LEFT)
            ttk.Button(btns_sel, text="Снять все", command=lambda: [check_vars[k].set(False) for k in visible_keys]).pack(side=tk.LEFT, padx=4)
            var_q.trace_add("write", _rebuild)
            _rebuild()
            ent_q.focus_set()

            def _apply_txt():
                picked = {k for k in visible_keys if check_vars[k].get()}
                qt = var_q.get().strip()
                if len(picked) == len(raw_vals) and not qt:
                    self.column_filters.pop(col_id, None)
                elif picked:
                    disp_p = [EMPTY_FILTER_LBL if k == "" else k for k in sorted(picked, key=self._natural_key)]
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {
                            "op": "in", "value": picked,
                            "raw": ", ".join(disp_p[:3]) + ("..." if len(disp_p) > 3 else ""), "label": "Выбрано",
                        },
                        replace_same_in=True,
                    )
                elif qt:
                    self.column_filters[col_id] = merge_column_filter(
                        self.column_filters.get(col_id),
                        {"op": "contains", "value": qt.lower(), "raw": qt, "label": "Содержит"},
                    )
                else:
                    self.column_filters.pop(col_id, None)
                self._render_rows()
                dlg.destroy()
                self.tree.focus_set()

            ent_q.bind("<Return>", lambda _e: _apply_txt())
            apply_fn = _apply_txt
            win_w, win_h = 330, 385 if col_id == "ZP_NUM" else 340

        btn_bar = ttk.Frame(dlg, padding=(10, 6))
        btn_bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(btn_bar, text="✅ Применить", command=apply_fn).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(btn_bar, text="Сбросить", command=lambda: (self._clear_column_filter(col_id), dlg.destroy())).pack(side=tk.LEFT)
        if self.column_filters:
            ttk.Button(btn_bar, text="Сбросить всё", command=lambda: (self._reset_filters(), dlg.destroy())).pack(side=tk.LEFT, padx=4)

        scr_w, scr_h = self.winfo_screenwidth(), self.winfo_screenheight()
        dlg.geometry(f"{win_w}x{win_h}+{max(10, min(x_root, scr_w - win_w - 20))}+{max(10, min(y_root, scr_h - win_h - 45))}")

    def _sort_by(self, col_id):
        if self.sort_col == col_id:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col_id
            self.sort_desc = False
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def _sort_by_dir(self, col_id, descending=False):
        self.sort_col = col_id
        self.sort_desc = bool(descending)
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    def _apply_access_filter(self, col_id, flt_dict):
        self.column_filters[col_id] = merge_column_filter(self.column_filters.get(col_id), flt_dict)
        self._render_rows()

    def _render_rows(self, preserve_selection_ids=None, highlight_zaknums=None):
        fmt_by_col = {c[0]: c[3] for c in ze.ZP_NOW_DISPLAY_COLUMNS}
        title_by_col = {c[0]: c[1] for c in ze.ZP_NOW_DISPLAY_COLUMNS}

        for cid, base_title, _w, _fmt in ze.ZP_NOW_DISPLAY_COLUMNS:
            flt_mark = "🔽 " if cid in self.column_filters else ""
            arrow = (" ▼" if self.sort_desc else " ▲") if cid == self.sort_col else ""
            self.tree.heading(cid, text=flt_mark + base_title + arrow)

        if self.column_filters:
            flt_parts = [f"{title_by_col.get(cid, cid)}: {format_filter_short(flt)}" for cid, flt in self.column_filters.items()]
            self.lbl_active_filters.configure(text="Фильтры: " + "  |  ".join(flt_parts))
        else:
            self.lbl_active_filters.configure(text="")

        rows = [r for r in self.rows_all if self._row_matches_filters(r)]

        sort_key_col = f"QTY_{self.sort_col}" if (self.display_mode == "QTY" and self.sort_col in ze.ZP_NOW_OPT_SET) else self.sort_col
        fmt_sort = fmt_by_col.get(self.sort_col, "str")
        if fmt_sort in ("int", "f2", "f3"):
            rows.sort(key=lambda r: ze._to_float(r.get(sort_key_col), 0.0), reverse=self.sort_desc)
        elif fmt_sort == "date":
            rows.sort(key=lambda r: parse_db_date(r.get(self.sort_col)) or date.min, reverse=self.sort_desc)
        elif fmt_sort == "zpnum":
            rows.sort(key=lambda r: self._natural_key(r.get(self.sort_col)), reverse=self.sort_desc)
        else:
            rows.sort(key=lambda r: clean_str(r.get(self.sort_col)).lower(), reverse=self.sort_desc)

        self.rows_displayed = rows
        self.row_by_iid.clear()
        self.tree.delete(*self.tree.get_children())
        self.tree_totals.delete(*self.tree_totals.get_children())

        sums_disp = {c[0]: 0.0 for c in ze.ZP_NOW_DISPLAY_COLUMNS if c[3] in ("int", "f2", "f3")}
        tot_pvh = tot_dop = tot_sp = tot_all = 0.0
        white_m2 = color_m2 = 0.0
        restore_iids = []
        hl_set = {clean_str(z).lower() for z in (highlight_zaknums or []) if clean_str(z)}

        for idx, r in enumerate(rows):
            iid = f"zpn_{r['id']}"
            self.row_by_iid[iid] = r

            tot_pvh += ze._to_float(r.get("TOTAL_PVH"), 0.0)
            tot_dop += ze._to_float(r.get("TOTAL_DOP"), 0.0)
            tot_sp += ze._to_float(r.get("TOTAL_SP"), 0.0)
            tot_all += ze._to_float(r.get("TOTAL_RUB"), 0.0)
            white_m2 += ze._to_float(r.get("QTY_OKNO_WHITE"), 0.0)
            color_m2 += ze._to_float(r.get("QTY_OKNO_COLOR"), 0.0)

            vals = []
            for cid, _t, _w, fmt in ze.ZP_NOW_DISPLAY_COLUMNS:
                if cid in ze.ZP_NOW_OPT_SET and self.display_mode == "QTY":
                    q_fmt = ze.ZP_NOW_QTY_FMT_MAP.get(cid, "f3")
                    qv = ze._to_float(r.get(f"QTY_{cid}"), 0.0)
                    sums_disp[cid] += qv
                    if q_fmt == "int":
                        iv = int(round(qv))
                        vals.append("" if iv == 0 else str(iv))
                    else:
                        vals.append("" if abs(qv) < 1e-6 else f"{qv:.3f}")
                elif fmt == "int":
                    iv = int(round(ze._to_float(r.get(cid), 0.0)))
                    sums_disp[cid] += iv
                    vals.append("" if (iv == 0 and cid not in ("KONNUM", "KOLVO_KON")) else str(iv))
                elif fmt == "f2":
                    fv = ze._to_float(r.get(cid), 0.0)
                    sums_disp[cid] += fv
                    vals.append("" if abs(fv) < 1e-6 else f"{fv:.2f}")
                elif fmt == "date":
                    vals.append(format_date_obj(parse_db_date(r.get(cid))) if r.get(cid) else "")
                else:
                    vals.append(clean_str(r.get(cid)))

            tag = "numbered" if clean_str(r.get("ZP_NUM")) else ("even" if idx % 2 == 0 else "odd")
            self.tree.insert("", tk.END, iid=iid, values=vals, tags=(tag,))
            if preserve_selection_ids and r['id'] in preserve_selection_ids:
                restore_iids.append(iid)
            elif not preserve_selection_ids and hl_set and clean_str(r.get("ZAKNUM")).lower() in hl_set:
                restore_iids.append(iid)

        total_vals = []
        for cid, _t, _w, fmt in ze.ZP_NOW_DISPLAY_COLUMNS:
            if cid == "ZP_NUM":
                total_vals.append("СУММА")
            elif cid == "ZAKNUM":
                total_vals.append(f"Констр.: {len(rows)}")
            elif cid == "KOLVO_KON":
                total_vals.append(str(int(round(sums_disp[cid]))))
            elif cid in ze.ZP_NOW_OPT_SET and self.display_mode == "QTY":
                q_fmt = ze.ZP_NOW_QTY_FMT_MAP.get(cid, "f3")
                sv = sums_disp[cid]
                if q_fmt == "int":
                    iv = int(round(sv))
                    total_vals.append("" if iv == 0 else str(iv))
                else:
                    total_vals.append("" if abs(sv) < 1e-6 else f"{sv:.3f}")
            elif cid in ze.ZP_NOW_OPT_SET or cid == "TOTAL_RUB":
                sv = sums_disp[cid]
                total_vals.append("" if abs(sv) < 1e-6 else f"{sv:.2f}")
            else:
                total_vals.append("")

        self.tree_totals.insert("", tk.END, iid=ZP_NOW_TOTAL_IID, values=total_vals, tags=("total_row",))
        self._sync_totals_column_widths()

        if restore_iids:
            self.tree.selection_set(restore_iids)
            self.tree.see(restore_iids[0])

        uniq_ord = len({clean_str(r.get("ZAKNUM")) for r in rows if clean_str(r.get("ZAKNUM"))})
        mode_tag = "₽" if self.display_mode == "RUB" else "Кол-во"
        self.lbl_totals.configure(
            text=(
                f"ЗП СЕЙЧАС [{mode_tag}] ({uniq_ord} зак. / {len(rows)} констр. | Бел: {white_m2:.2f} м² • Цв: {color_m2:.2f} м²)  ||  "
                f"ПВХ: {tot_pvh:,.2f} ₽ • Допы/МС: {tot_dop:,.2f} ₽ • СП/ШПР: {tot_sp:,.2f} ₽  ==>  "
                f"ИТОГО: {tot_all:,.2f} ₽"
            ).replace(",", " ")
        )

    # ================== НУМЕРАЦИЯ ЗП №, ПЕРЕСЧЁТ И ЭКСПОРТ ==================
    def fill_next_zp_num(self, silent=False):
        try:
            nxt = ze.get_next_zp_num()
            self.var_assign_zp.set(nxt)
            if not silent:
                self.lbl_status.configure(text=f"Предложен следующий свободный номер ЗП №: {nxt}", foreground="#1d4ed8")
        except Exception as e:
            if not silent:
                messagebox.showerror("Ошибка БД", str(e), parent=self)

    def assign_zp_num_to_selected(self):
        if self._read_only:
            return
        selected_rows = self._selected_data_rows()
        if not selected_rows:
            messagebox.showwarning("Присвоение ЗП №", "Сначала выделите строки в таблице.", parent=self)
            return
        new_zp = self.var_assign_zp.get().strip()
        if not new_zp:
            messagebox.showwarning("Присвоение ЗП №", "Укажите номер в поле «ЗП №» (или нажмите «➕»).", parent=self)
            return

        already = [r for r in selected_rows if clean_str(r.get('ZP_NUM'))]
        unnumbered = [r for r in selected_rows if not clean_str(r.get('ZP_NUM'))]
        target_rows = selected_rows

        if already:
            ans = messagebox.askyesnocancel(
                "Уже пронумерованные строки",
                f"Среди выделенных уже есть {len(already)} строк с присвоенным ЗП №.\n"
                f"Присваиваемый номер: ЗП № {new_zp}\n\n"
                f"• «Да» — перезаписать ЗП № у ВСЕХ выделенных ({len(selected_rows)} стр.)\n"
                f"• «Нет» — присвоить ТОЛЬКО непронумерованным ({len(unnumbered)} стр.)\n"
                f"• «Отмена» — отменить",
                parent=self,
            )
            if ans is None:
                return
            if ans is False:
                if not unnumbered:
                    return
                target_rows = unnumbered

        try:
            ze.assign_zp_num_to_rows([r['id'] for r in target_rows], new_zp)
        except Exception as e:
            messagebox.showerror("Ошибка записи ЗП №", str(e), parent=self)
            return

        self.reload_table(preserve_selection_ids={r['id'] for r in selected_rows})
        self.lbl_status.configure(text=f"✅ Присвоен ЗП № «{new_zp}» для {len(target_rows)} конструкций", foreground="#15803d")

    def clear_zp_num_from_selected(self):
        if self._read_only:
            return
        selected_rows = self._selected_data_rows()
        numbered = [r for r in selected_rows if clean_str(r.get('ZP_NUM'))]
        if not numbered:
            messagebox.showinfo("Снятие ЗП №", "У выделенных строк ЗП № не заполнен.", parent=self)
            return
        if not messagebox.askyesno("Снятие ЗП №", f"Очистить «ЗП №» у {len(numbered)} выделенных строк?", parent=self):
            return
        try:
            ze.assign_zp_num_to_rows([r['id'] for r in numbered], "")
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e), parent=self)
            return
        self.reload_table(preserve_selection_ids={r['id'] for r in selected_rows})

    def _set_busy(self, busy, status_text=None):
        self._busy = busy
        st = tk.DISABLED if (busy or self._read_only) else tk.NORMAL
        self.btn_calc_sel.configure(state=st)
        self.btn_calc_all.configure(state=st)
        if status_text:
            self.lbl_status.configure(text=status_text, foreground="#b45309" if busy else "#15803d")

    def _confirm_recalc_with_zp_warning(self, zaks, bulk_mode=False):
        clean_zaks = sorted({clean_str(z) for z in zaks if clean_str(z)})
        if not clean_zaks:
            return []
        try:
            db_info = ze.check_orders_in_zp_db(clean_zaks)
        except Exception:
            db_info = {}

        numbered = [(zk, (db_info.get(zk.lower()) or {}).get("zp_nums") or []) for zk in clean_zaks if (db_info.get(zk.lower()) or {}).get("zp_nums")]
        unnumbered = [zk for zk in clean_zaks if not ((db_info.get(zk.lower()) or {}).get("zp_nums"))]

        if not numbered:
            if bulk_mode:
                return unnumbered if messagebox.askyesno("Пересчёт ЗП", f"Пересчитать {len(unnumbered)} заказов без ЗП №?", parent=self) else []
            return unnumbered

        prev = "\n".join(f"• {zk} — ЗП № {', '.join(zps)}" for zk, zps in numbered[:10])
        if len(numbered) > 10:
            prev += f"\n... и ещё {len(numbered) - 10} заказов."

        if not unnumbered:
            ok = messagebox.askyesno(
                "⚠ Предупреждение: есть ЗП №",
                f"У выбранных заказов ({len(numbered)} шт.) уже присвоен ЗП №:\n\n{prev}\n\nПересчитать их?",
                parent=self,
            )
            return clean_zaks if ok else []

        if bulk_mode:
            ans = messagebox.askyesnocancel(
                "⚠ Предупреждение: есть заказы с ЗП №",
                f"Всего заказов: {len(clean_zaks)} (без ЗП №: {len(unnumbered)}, с ЗП №: {len(numbered)}).\n\n{prev}\n\n"
                f"• «Да» — пересчитать ТОЛЬКО без ЗП № ({len(unnumbered)} шт.)\n"
                f"• «Нет» — пересчитать ВСЕ включая с ЗП № ({len(clean_zaks)} шт.)\n"
                f"• «Отмена» — отменить",
                parent=self,
            )
            if ans is None:
                return []
            return unnumbered if ans else clean_zaks

        ans = messagebox.askyesnocancel(
            "⚠ Предупреждение: есть заказы с ЗП №",
            f"Среди выбранных есть заказы с ЗП № ({len(numbered)} шт.):\n\n{prev}\n\n"
            f"• «Да» — пересчитать ВСЕ выбранные ({len(clean_zaks)} шт.)\n"
            f"• «Нет» — пересчитать ТОЛЬКО без ЗП № ({len(unnumbered)} шт.)\n"
            f"• «Отмена» — отменить",
            parent=self,
        )
        if ans is None:
            return []
        return clean_zaks if ans else unnumbered

    def recalculate_selected_orders(self):
        if self._busy or self._read_only:
            return
        zaks = {clean_str(r['ZAKNUM']) for r in self._selected_data_rows() if r.get('ZAKNUM')}
        if not zaks and self.context_selected_zaknums:
            zaks.update(self.context_selected_zaknums)
        if not zaks:
            messagebox.showwarning("Пересчёт ЗП", "Выделите нужные строки в таблице «ЗП сейчас» (мышью или Ctrl+A).", parent=self)
            return
        target = self._confirm_recalc_with_zp_warning(zaks, bulk_mode=False)
        if not target:
            return
        self._run_calc_async(
            target,
            date_ship_map={zk: self.orders_ship_map.get(zk) for zk in target if zk in self.orders_ship_map},
            date_zay_map={zk: self.orders_zay_map.get(zk) for zk in target if zk in self.orders_zay_map},
        )

    def recalculate_all_orders(self):
        if self._busy or self._read_only:
            return
        try:
            self._set_orders_maps(self._resolve_orders_map())
        except Exception as e:
            messagebox.showerror("Ошибка списка заказов", str(e), parent=self)
            return
        all_zaks = sorted(self.orders_dates_map.keys())
        if not all_zaks:
            return
        target = self._confirm_recalc_with_zp_warning(all_zaks, bulk_mode=True)
        if not target:
            return
        self._empty_checked_zaks.clear()
        self._run_calc_async(
            target,
            date_ship_map={zk: self.orders_ship_map.get(zk) for zk in target},
            date_zay_map={zk: self.orders_zay_map.get(zk) for zk in target},
        )

    def _run_calc_async(self, zaknums, date_ship_map=None, date_zay_map=None, is_auto_new=False, highlight_zaknums=None):
        prefix = "Автопересчёт новых заказов" if is_auto_new else "Пересчёт ЗП"
        self._set_busy(True, f"{prefix}: {len(zaknums)} зак....")
        req_zaks = list(zaknums)

        def _worker():
            try:
                def _prog(msg):
                    self.after(0, lambda m=msg: self.lbl_status.configure(text=m, foreground="#b45309") if self.winfo_exists() else None)
                stats = ze.calculate_and_save_zp(
                    req_zaks, date_ship_map=date_ship_map, date_zay_map=date_zay_map, progress_cb=_prog
                )
                self.after(0, lambda s=stats: self._on_calc_done(s, None, is_auto_new, req_zaks, highlight_zaknums))
            except Exception as e:
                self.after(0, lambda err=e: self._on_calc_done(None, err, is_auto_new, req_zaks, None))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_calc_done(self, stats, err, is_auto_new=False, req_zaks=None, highlight_zaknums=None):
        self._set_busy(False)
        if not self.winfo_exists():
            return
        if err is not None:
            self.lbl_status.configure(text=f"⚠ Ошибка пересчёта: {err}", foreground="#b91c1c")
            if not is_auto_new:
                messagebox.showerror("Ошибка расчёта ЗП", str(err), parent=self)
            return

        self.reload_table(auto_calc_new=False, highlight_zaknums=highlight_zaknums)
        if req_zaks:
            present = {clean_str(r.get("ZAKNUM")).lower() for r in self.rows_all}
            for zk in req_zaks:
                if clean_str(zk).lower() not in present:
                    self._empty_checked_zaks.add(clean_str(zk).lower())

        lbl_act = "Автопересчёт новых" if is_auto_new else "Пересчитано"
        self.lbl_status.configure(
            text=f"✅ {lbl_act}: заказов {stats['orders']}, конструкций {stats['saved']}  |  Показано: {len(self.rows_displayed)}",
            foreground="#15803d",
        )

    # ================== МЫШЬ, CTRL+A, ДВОЙНОЙ КЛИК (ДАТА / РУЧНОЙ ВВОД), ПКМ ==================
    def _on_tree_button_press(self, event):
        if self.tree.identify_region(event.x, event.y) in ("cell", "tree"):
            self._drag_anchor_iid = self.tree.identify_row(event.y) or None
            self.tree.focus_set()
        else:
            self._drag_anchor_iid = None

    def _on_tree_drag_select(self, event):
        self._sync_totals_column_widths(event)
        if not self._drag_anchor_iid or (event.state & 0x0004) or (event.state & 0x0001):
            return
        cur_iid = self.tree.identify_row(event.y)
        if not cur_iid or not self.tree.exists(self._drag_anchor_iid):
            return
        children = self.tree.get_children()
        try:
            i1, i2 = children.index(self._drag_anchor_iid), children.index(cur_iid)
        except ValueError:
            return
        lo, hi = (i1, i2) if i1 <= i2 else (i2, i1)
        self.tree.selection_set(children[lo:hi + 1])
        self.tree.focus(cur_iid)

    def _on_tree_button_release(self, event):
        self._drag_anchor_iid = None
        self._sync_totals_column_widths(event)

    def _select_all_visible(self):
        children = self.tree.get_children()
        if not children:
            return
        self.tree.selection_set(children)
        self.tree.focus(children[0])
        self.tree.focus_set()
        self.lbl_status.configure(text=f"✅ Выделены все отображаемые строки: {len(children)} шт.", foreground="#1d4ed8")

    @staticmethod
    def _is_ctrl_a_event(event) -> bool:
        ks = (getattr(event, "keysym", "") or "").lower()
        kc = getattr(event, "keycode", 0)
        return ks in ("a", "cyrillic_ef") or (ks == "??" and kc == 65)

    def _on_ctrl_key(self, event):
        if not self._is_ctrl_a_event(event) or isinstance(event.widget, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox)):
            return
        self._select_all_visible()
        return "break"

    def _on_global_ctrl_key(self, event):
        if not self.winfo_exists() or not self.winfo_ismapped():
            return
        if not self._is_ctrl_a_event(event) or isinstance(event.widget, (tk.Entry, ttk.Entry, tk.Text, ttk.Combobox)):
            return
        try:
            if event.widget.winfo_toplevel() != self.winfo_toplevel():
                return
        except Exception:
            return
        self._select_all_visible()
        return "break"

    def _on_double_click(self, event):
        if self.tree.identify("region", event.x, event.y) != "cell":
            return
        iid = self.tree.identify_row(event.y)
        col_ident = self.tree.identify_column(event.x)
        if not iid or not col_ident:
            return
        col_idx = int(col_ident.lstrip("#")) - 1
        if not (0 <= col_idx < len(ze.ZP_NOW_DISPLAY_COLUMNS)):
            return
        col_key, col_title = ze.ZP_NOW_DISPLAY_COLUMNS[col_idx][0], ze.ZP_NOW_DISPLAY_COLUMNS[col_idx][1]

        row = self.row_by_iid.get(iid)
        if not row:
            return

        # 1. Двойной щелчок по дате — фильтр дня
        if col_key in ZP_NOW_DATE_FILTER_COLS:
            target_dt = parse_db_date(row.get(col_key))
            target_str = format_date_obj(target_dt) if target_dt else ""
            disp_lbl = target_str if target_str else EMPTY_FILTER_LBL
            cur_flt = self.column_filters.get(col_key)
            is_same = bool(
                cur_flt
                and (
                    (cur_flt.get("op") == "in" and cur_flt.get("value") == {target_str})
                    or (cur_flt.get("op") == "eq" and target_dt is not None and cur_flt.get("value") == target_dt)
                    or (cur_flt.get("op") == "empty" and target_dt is None)
                )
            )
            if is_same:
                self.column_filters.pop(col_key, None)
                self._render_rows()
                self.tree.focus_set()
                self.lbl_status.configure(text=f"✕ Снят фильтр «{col_title}» — показано {len(self.rows_displayed)} констр.", foreground="#15803d")
            else:
                new_day_flt = (
                    {"op": "eq", "value": target_dt, "raw": disp_lbl, "label": "="}
                    if target_dt is not None
                    else {"op": "empty", "value": None, "raw": disp_lbl, "label": ""}
                )
                self.column_filters[col_key] = merge_column_filter(cur_flt, new_day_flt)
                self._render_rows()
                self.tree.focus_set()
                self.lbl_status.configure(text=f"🔍 Фильтр «{col_title}» = {disp_lbl}: показано {len(self.rows_displayed)} констр. (мышь / Ctrl+A)", foreground="#1d4ed8")
            return

        # 2. Двойной щелчок по ручным полям (Нестандарт/Переделка ПВХ/СП) — ввод кол-ва в штуках
        if col_key in ze.ZP_NOW_MANUAL_TO_ZP_COL and not self._read_only:
            cur_qty = int(round(ze._to_float(row.get(f"QTY_{col_key}"), 0.0)))
            new_val = simpledialog.askinteger(
                f"Ручная правка: {col_title}",
                f"Заказ: {row['ZAKNUM']} | Констр.: К{row['KONNUM']}\n"
                f"Введите количество (шт.) для «{col_title}»:",
                initialvalue=cur_qty,
                minvalue=0,
                maxvalue=999,
                parent=self,
            )
            if new_val is None or new_val == cur_qty:
                return
            try:
                ze.update_zp_manual_field(row['id'], ze.ZP_NOW_MANUAL_TO_ZP_COL[col_key], new_val)
            except Exception as e:
                messagebox.showerror("Ошибка записи", str(e), parent=self)
                return
            self.reload_table(preserve_selection_ids={row['id']}, auto_calc_new=False)
            self.lbl_status.configure(
                text=f"✅ Обновлено «{col_title}» = {new_val} шт. для {row['ZAKNUM']} К{row['KONNUM']}",
                foreground="#15803d",
            )

    def _open_construction_drawing(self, row):
        if ConstructionCanvas is None or not row:
            return
        zaknum = clean_str(row.get('ZAKNUM'))
        konid = int(row.get('KONID') or 0)
        konnum = int(row.get('KONNUM') or 0)
        target_id = konid if konid > 0 else konnum

        dlg = tk.Toplevel(self)
        dlg.title(f"Чертёж — {zaknum} К{konnum}")
        dlg.geometry("760x760")
        dlg.transient(self)
        cv = ConstructionCanvas(dlg, compact=False)
        cv.pack(fill=tk.BOTH, expand=True)

        matched = None
        if fetch_order_constructions_geometry is not None:
            try:
                items = fetch_order_constructions_geometry(zaknum)
                if konid > 0:
                    matched = next((it for it in items if int(it.get('konid') or 0) == konid), None)
                if matched is None and konnum > 0:
                    matched = next((it for it in items if int(it.get('konnum') or 0) == konnum), None)
            except Exception:
                matched = None
        if matched is not None:
            cv.set_data(matched)
        else:
            cv.load_construction(zaknum, target_id)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())

    def _on_right_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region == "heading":
            return "break"

        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        row = self.row_by_iid.get(iid)
        if not row:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
            self.tree.focus(iid)

        col_ident = self.tree.identify_column(event.x)
        try:
            col_idx = int(col_ident.lstrip("#")) - 1
        except Exception:
            col_idx = 0
        if not (0 <= col_idx < len(ze.ZP_NOW_DISPLAY_COLUMNS)):
            col_idx = 0

        col_id, col_title, _w, fmt = ze.ZP_NOW_DISPLAY_COLUMNS[col_idx]
        vals = self.tree.item(iid, "values") or ()
        cell_disp = clean_str(vals[col_idx] if col_idx < len(vals) else "")
        cell_d = parse_db_date(row.get(col_id)) if col_id in ZP_NOW_DATE_FILTER_COLS else None
        if col_id in ZP_NOW_DATE_FILTER_COLS:
            col_type = "date"
            cell_disp = format_date_obj(cell_d) if cell_d else ""
        elif fmt in ("int", "f2", "f3"):
            col_type = "number"
        else:
            col_type = "text"

        zaknum = clean_str(row.get('ZAKNUM'))
        konnum = int(row.get('KONNUM') or 0)

        extra = None
        if col_id in ze.ZP_NOW_MANUAL_TO_ZP_COL and not self._read_only:
            def _edit_manual(r=row, ck=col_id, ct=col_title):
                cur_q = int(round(ze._to_float(r.get(f"QTY_{ck}"), 0.0)))
                nv = simpledialog.askinteger(
                    f"Ручная правка: {ct}",
                    f"Заказ: {r['ZAKNUM']} | Констр.: К{r['KONNUM']}\nВведите количество (шт.) для «{ct}»:",
                    initialvalue=cur_q, minvalue=0, maxvalue=999, parent=self,
                )
                if nv is None or nv == cur_q:
                    return
                try:
                    ze.update_zp_manual_field(r['id'], ze.ZP_NOW_MANUAL_TO_ZP_COL[ck], nv)
                except Exception as e:
                    messagebox.showerror("Ошибка записи", str(e), parent=self)
                    return
                self.reload_table(preserve_selection_ids={r['id']}, auto_calc_new=False)
                self.lbl_status.configure(text=f"✅ Обновлено «{ct}» = {nv} шт. для {r['ZAKNUM']} К{r['KONNUM']}", foreground="#15803d")
            extra = [(f"✎ Изменить «{col_title}» вручную (шт.)...", _edit_manual)]

        show_access_cell_menu(
            self, event.x_root, event.y_root,
            col_id=col_id,
            col_title=col_title,
            col_type=col_type,
            cell_display=cell_disp,
            cell_date_obj=cell_d,
            has_col_filter=(col_id in self.column_filters),
            has_any_filter=bool(self.column_filters),
            on_sort=self._sort_by_dir,
            on_apply_filter=self._apply_access_filter,
            on_clear_col_filter=self._clear_column_filter,
            on_clear_all_filters=self._reset_filters,
            on_open_list_filter=(self._open_column_filter_popup if col_id in ZP_NOW_FILTERABLE_COLS else None),
            preview_label=f"🖼 Показать чертёж ({zaknum} К{konnum})",
            on_preview=(lambda r=row: self._open_construction_drawing(r)) if ConstructionCanvas is not None else None,
            materials_label=(f"🧾 Показать материал конструкции ({zaknum} К{konnum})" if zaknum else None),
            on_show_materials=(
                lambda r=row: show_base3_materials_dialog(
                    self,
                    clean_str(r.get('ZAKNUM')),
                    konnum=int(r.get('KONNUM') or 0),
                    konid=int(r.get('KONID') or 0),
                )
            ) if zaknum else None,
            extra_actions=extra,
            copy_order_value=zaknum,
        )
        return "break"

    def _open_rates(self):
        ZPNowRatesDialog(
            self,
            read_only=self._read_only,
            on_saved=lambda: self.reload_table(preserve_selection_ids={r['id'] for r in self._selected_data_rows()}, auto_calc_new=False),
        )

    def export_by_zp_num(self):
        try:
            items = ze.fetch_distinct_zp_nums()
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e), parent=self)
            return
        if not items:
            messagebox.showinfo("Выгрузка по ЗП №", "В базе пока нет конструкций с присвоенным ЗП №.", parent=self)
            return
        init_zp = ""
        sel = self._selected_data_rows()
        if sel and clean_str(sel[0].get("ZP_NUM")):
            init_zp = clean_str(sel[0].get("ZP_NUM"))
        ExportByZpNumDialog(self, items, initial_zp_num=init_zp, on_export=self._do_export_zp_num)

    def _do_export_zp_num(self, zp_num):
        safe_zp = re.sub(r"[^A-Za-zА-Яа-я0-9_-]", "_", zp_num)
        dst = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"ZP_Now_N{safe_zp}_{date.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not dst:
            return
        try:
            cnt = ze.export_zp_now_num_to_excel(zp_num, dst)
            self.lbl_status.configure(text=f"✅ Выгружено «ЗП сейчас» по ЗП № {zp_num} ({cnt} констр.) → {dst}", foreground="#15803d")
        except Exception as e:
            messagebox.showerror("Ошибка экспорта Excel", str(e), parent=self)

    def export_excel(self):
        rows_out = self.rows_displayed if self.rows_displayed else self.rows_all
        if not rows_out:
            messagebox.showwarning("Экспорт Excel", "Нет данных для выгрузки.", parent=self)
            return
        dst = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"ZP_Now_{date.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not dst:
            return
        try:
            ze.export_zp_now_to_excel(rows_out, dst, self.rates_map)
            self.lbl_status.configure(text=f"✅ Выгружено «ЗП сейчас» ({len(rows_out)} констр., 3 листа): {dst}", foreground="#15803d")
        except Exception as e:
            messagebox.showerror("Ошибка экспорта Excel", str(e), parent=self)


# ==============================================================================
# ГЛАВНЫЙ КОНТЕЙНЕР РАЗДЕЛА «ЗП»: 3 ВКЛАДКИ («ЗП КОНСТРУКЦИИ», «ЗП СЕЙЧАС», «ЗП ИЗДЕЛИЯ»)
# ==============================================================================
class ZPFrame(ttk.Frame):
    """Встраиваемый экран раздела «ЗП» с 3 вкладками: «ЗП Конструкции», «ЗП сейчас» и «ЗП Изделия»."""

    def __init__(self, parent, on_back_to_vybor=None, orders_provider=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.orders_provider = orders_provider
        self._last_selected_zaknums = []
        self._last_orders_source = None

        style = ttk.Style(self)
        style.configure("ZP.TNotebook.Tab", font=("Segoe UI", 10, "bold"), padding=[14, 6])

        self.notebook = ttk.Notebook(self, style="ZP.TNotebook")
        self.notebook.pack(fill=tk.BOTH, expand=True)

        self.tab_constructions = ZPConstructionsTab(
            self.notebook,
            on_back_to_vybor=on_back_to_vybor,
            orders_provider=orders_provider,
        )
        self.tab_now = ZPNowTab(
            self.notebook,
            on_back_to_vybor=on_back_to_vybor,
            orders_provider=orders_provider,
        )
        self.tab_izdel = ZPIzdelTab(
            self.notebook,
            on_back_to_vybor=on_back_to_vybor,
            orders_provider=orders_provider,
        )

        self.notebook.add(self.tab_constructions, text="  ЗП Конструкции  ")
        self.notebook.add(self.tab_now, text="  ЗП сейчас  ")
        self.notebook.add(self.tab_izdel, text="  ЗП Изделия  ")
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

    def set_readonly(self, read_only: bool):
        self.tab_constructions.set_readonly(read_only)
        self.tab_now.set_readonly(read_only)
        self.tab_izdel.set_readonly(read_only)

    def _active_tab(self):
        try:
            idx = self.notebook.index(self.notebook.select())
        except Exception:
            idx = 0
        if idx == 1:
            return self.tab_now
        if idx == 2:
            return self.tab_izdel
        return self.tab_constructions

    def _on_tab_changed(self, _event=None):
        tab = self._active_tab()
        if tab is self.tab_now:
            if not self.tab_now._loaded_once:
                self.tab_now.on_activate(
                    selected_zaknums=self._last_selected_zaknums,
                    orders_source=self._last_orders_source,
                )
            elif not self.tab_now._busy:
                # Синхронизируем изменения ЗП № / ручной правки из «ЗП Конструкции»
                self.tab_now.reload_table(auto_calc_new=False)
        elif tab is self.tab_constructions and self.tab_constructions._loaded_once and not self.tab_constructions._busy:
            self.tab_constructions.reload_table(auto_calc_new=False)
        elif tab is self.tab_izdel:
            if not self.tab_izdel._loaded_once:
                self.tab_izdel.on_activate(
                    selected_zaknums=self._last_selected_zaknums,
                    orders_source=self._last_orders_source,
                )
            elif not self.tab_izdel._busy:
                # Синхронизируем актуальные ЗП № из «ЗП сейчас» для вкладки «Все цеха»
                sel_ids = {r['id'] for r in self.tab_izdel._selected_data_rows()}
                self.tab_izdel.reload_table(preserve_selection_ids=sel_ids, auto_calc_new=False, sync_workshop=False)

    def on_activate(self, selected_zaknums=None, orders_source=None):
        self._last_selected_zaknums = list(selected_zaknums or [])
        self._last_orders_source = orders_source
        self._active_tab().on_activate(
            selected_zaknums=self._last_selected_zaknums,
            orders_source=orders_source,
        )

    def refresh_if_idle(self, remote_notice=""):
        self._active_tab().refresh_if_idle(remote_notice=remote_notice)


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Расчёт ЗП (Конструкции / ЗП сейчас / Изделия)")
    root.geometry("1580x860")
    app = ZPFrame(root)
    app.pack(fill=tk.BOTH, expand=True)
    app.on_activate()
    root.mainloop()
