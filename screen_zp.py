# -*- coding: utf-8 -*-
"""
Модуль 25: screen_zp.py (Версия 2.1 — столбец «Дата заявки», фильтр двойным щелчком по датам, выделение мышью и Ctrl+A)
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
from tkinter import ttk, messagebox, filedialog

from config_db import MIN_SHIP_DATE, parse_db_date, format_date_obj, clean_str, ToolTip
import zp_engine as ze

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


class ZPFrame(ttk.Frame):
    """Встраиваемый экран раздела «ЗП» для main_erp.py."""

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

        self.sort_col = "DATE_SHIP"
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
            text="ПКМ по заголовку «ЗП № / Заказ / Дата заявки / Отгрузка» — фильтр  |  2×клик по дате — фильтр по дню  |  Мышь / Ctrl+A — выделить  |  2×клик «Нест./Перед.» — правка  |  ПКМ — чертёж",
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
        for col_id, flt in self.column_filters.items():
            if col_id == exclude_col:
                continue
            op = flt["op"]
            target = flt["value"]

            if col_id in DATE_FILTER_COLS:
                d_val = parse_db_date(row.get(col_id))
                d_str = format_date_obj(d_val) if d_val else ""
                if op == "in":
                    if d_str not in target:
                        return False
                    continue
                if d_val is None:
                    if op != "ne":
                        return False
                    continue
                if op == "eq" and d_val != target:
                    return False
                if op == "ne" and d_val == target:
                    return False
                if op == "lt" and not (d_val < target):
                    return False
                if op == "gt" and not (d_val > target):
                    return False
                if op == "between" and not (target[0] <= d_val <= target[1]):
                    return False
                continue

            raw_s = clean_str(row.get(col_id))
            if op == "in":
                if raw_s not in target:
                    return False
            elif op == "contains":
                if target not in raw_s.lower():
                    return False
            elif op == "empty":
                if raw_s != "":
                    return False
            elif op == "nonempty":
                if raw_s == "":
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
                        self.column_filters[col_id] = {"op": "in", "value": picked, "raw": raw_lbl, "label": "Выбрано"}
                elif op == "between":
                    d1 = parse_db_date(w_d1.get().strip())
                    d2 = parse_db_date(w_d2.get().strip())
                    if not d1 or not d2:
                        messagebox.showwarning("Дата", "Укажите корректные даты периода.", parent=dlg)
                        return
                    if d1 > d2:
                        d1, d2 = d2, d1
                    self.column_filters[col_id] = {
                        "op": "between", "value": (d1, d2),
                        "raw": f"{format_date_obj(d1)}..{format_date_obj(d2)}", "label": "Период",
                    }
                else:
                    d1 = parse_db_date(w_d1.get().strip())
                    if not d1:
                        messagebox.showwarning("Дата", "Некорректный формат даты.", parent=dlg)
                        return
                    self.column_filters[col_id] = {
                        "op": op, "value": d1, "raw": format_date_obj(d1), "label": var_mode.get(),
                    }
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
                    self.column_filters[col_id] = {"op": "in", "value": picked, "raw": raw_lbl, "label": "Выбрано"}
                elif q_txt:
                    self.column_filters[col_id] = {"op": "contains", "value": q_txt.lower(), "raw": q_txt, "label": "Содержит"}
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
                f"{title_by_col.get(cid, cid)}: {flt.get('raw') or flt.get('label', '')}"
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
            self.column_filters[col_key] = {
                "op": "in",
                "value": {target_str},
                "raw": disp_lbl,
                "label": "Выбрано",
            }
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

    # ================== ПКМ: ФИЛЬТР ПО ЗАГОЛОВКУ ИЛИ ЧЕРТЁЖ ПО СТРОКЕ ==================
    def _on_right_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region == "heading":
            col_ident = self.tree.identify_column(event.x)
            if not col_ident or not col_ident.startswith("#"):
                return "break"
            col_idx = int(col_ident.lstrip("#")) - 1
            if 0 <= col_idx < len(ze.ZP_DISPLAY_COLUMNS):
                col_id, col_title = ze.ZP_DISPLAY_COLUMNS[col_idx][0], ze.ZP_DISPLAY_COLUMNS[col_idx][1]
                if col_id in FILTERABLE_COLS:
                    self._open_column_filter_popup(col_id, col_title, event.x_root, event.y_root)
            return "break"

        if ConstructionCanvas is None:
            return
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        row = self.row_by_iid.get(iid)
        if not row:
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


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Расчёт ЗП (CCALC.ZP)")
    root.geometry("1520x820")
    app = ZPFrame(root)
    app.pack(fill=tk.BOTH, expand=True)
    app.on_activate()
    root.mainloop()
