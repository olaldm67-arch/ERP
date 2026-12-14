# -*- coding: utf-8 -*-
"""
Модуль 25: screen_zp.py (Версия 1.6 — интегрирован в ERP)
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

from config_db import MIN_SHIP_DATE, parse_db_date, format_date_obj, clean_str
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


class ZPFrame(ttk.Frame):
    """Встраиваемый экран раздела «ЗП» для main_erp.py."""

    def __init__(self, parent, on_back_to_vybor=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor

        self.rows_all = []
        self.row_by_iid = {}
        self.context_selected_zaknums = []
        self.sort_col = "DATE_SHIP"
        self.sort_desc = True
        self._busy = False
        self._inline_entry = None
        self._loaded_once = False
        self._pending_excel_orders = None
        self._syncing_x = False
        self._read_only = False

        self._build_ui()

    def _build_ui(self):
        # 1. Верхняя панель: фильтры + выгрузки Excel + правила
        top1 = ttk.Frame(self, padding=(8, 6, 8, 2))
        top1.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            ttk.Button(top1, text="← К Заказам", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(top1, text="Отгрузка с:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_dfrom = tk.StringVar(value=format_date_obj(MIN_SHIP_DATE))
        ttk.Entry(top1, textvariable=self.var_dfrom, width=11).pack(side=tk.LEFT, padx=(3, 6))

        ttk.Label(top1, text="по:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_dto = tk.StringVar(value="")
        ttk.Entry(top1, textvariable=self.var_dto, width=11).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Label(top1, text="Заказ:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_zak = tk.StringVar(value="")
        ent_z = ttk.Entry(top1, textvariable=self.var_zak, width=15)
        ent_z.pack(side=tk.LEFT, padx=(3, 8))
        ent_z.bind("<Return>", lambda _e: self.reload_table())

        ttk.Label(top1, text="ЗП №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_zp_filter = tk.StringVar(value="")
        ent_zp_flt = ttk.Entry(top1, textvariable=self.var_zp_filter, width=8)
        ent_zp_flt.pack(side=tk.LEFT, padx=(3, 6))
        ent_zp_flt.bind("<Return>", lambda _e: self.reload_table())

        self.var_only_unnumbered = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            top1, text="Только без ЗП №",
            variable=self.var_only_unnumbered,
            command=self.reload_table,
        ).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(top1, text="🔍 Показать", command=self.reload_table).pack(side=tk.LEFT, padx=2)
        ttk.Button(top1, text="✕ Сброс", width=8, command=self._reset_filters).pack(side=tk.LEFT, padx=2)

        ttk.Button(top1, text="⚙ Правила", command=self._open_rules).pack(side=tk.RIGHT, padx=2)
        ttk.Button(top1, text="📊 Экспорт таблицы", command=self.export_excel).pack(side=tk.RIGHT, padx=2)
        tk.Button(
            top1, text="📊 Выгрузка по ЗП №",
            bg="#15803d", fg="#ffffff", activebackground="#166534", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=3, cursor="hand2",
            command=self.export_by_zp_num,
        ).pack(side=tk.RIGHT, padx=3)

        # 2. Вторая панель: нумерация ЗП, выделение из Excel и пересчёт
        top2 = ttk.Frame(self, padding=(8, 4, 8, 4))
        top2.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(top2, text="Присвоить ЗП №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_assign_zp = tk.StringVar(value="")
        ent_assign = ttk.Entry(top2, textvariable=self.var_assign_zp, width=10, font=("Segoe UI", 9, "bold"))
        ent_assign.pack(side=tk.LEFT, padx=(4, 2))
        ent_assign.bind("<Return>", lambda _e: self.assign_zp_num_to_selected())

        ttk.Button(top2, text="➕ След. №", width=9, command=self.fill_next_zp_num).pack(side=tk.LEFT, padx=2)

        tk.Button(
            top2, text="🏷 Присвоить ЗП № выделенным",
            bg="#7c3aed", fg="#ffffff", activebackground="#6d28d9", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=3, cursor="hand2",
            command=self.assign_zp_num_to_selected,
        ).pack(side=tk.LEFT, padx=(3, 2))

        ttk.Button(top2, text="🧹 Снять ЗП №", command=self.clear_zp_num_from_selected).pack(side=tk.LEFT, padx=2)

        ttk.Separator(top2, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)

        tk.Button(
            top2, text="📑 Выделить из Excel",
            bg="#0284c7", fg="#ffffff", activebackground="#0369a1", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=3, cursor="hand2",
            command=self.select_orders_from_excel,
        ).pack(side=tk.LEFT, padx=2)

        ttk.Separator(top2, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=8)

        self.btn_calc_sel = tk.Button(
            top2, text="⚡ Пересчитать заказ(ы)",
            bg="#2563eb", fg="#ffffff", activebackground="#1d4ed8", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=3, cursor="hand2",
            command=self.recalculate_selected_orders,
        )
        self.btn_calc_sel.pack(side=tk.LEFT, padx=2)

        self.btn_calc_period = tk.Button(
            top2, text="⚡ Пересчитать период (LIST11)",
            bg="#0f766e", fg="#ffffff", activebackground="#115e59", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=10, pady=3, cursor="hand2",
            command=self.recalculate_period_from_list11,
        )
        self.btn_calc_period.pack(side=tk.LEFT, padx=4)

        self.lbl_sel_count = ttk.Label(top2, text="Выделено: 0 стр. (0 зак.)", font=("Segoe UI", 9, "bold"), foreground="#334155")
        self.lbl_sel_count.pack(side=tk.RIGHT, padx=6)

        hint = ttk.Frame(self, padding=(10, 1))
        hint.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(
            hint,
            text="Двойной клик по «Нест. ПВХ шт / Перед. ПВХ шт / Нест. СП шт / Перед. СП шт» — ручная правка (MANUAL_LOCK=1)  |  ПКМ по строке — эскиз конструкции",
            foreground="#475569",
            font=("Segoe UI", 8, "italic"),
        ).pack(side=tk.LEFT)

        # 3. Нижние информационные панели упаковываем ДО таблицы
        self.lbl_status = ttk.Label(
            self, text="Модуль расчёта ЗП (v1.6) готов к работе",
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

        # Горизонтальный скроллбар — управляет обеими таблицами синхронно
        self.sb_x = ttk.Scrollbar(table_box, orient=tk.HORIZONTAL, command=self._on_hscroll)
        self.sb_x.pack(side=tk.BOTTOM, fill=tk.X)

        # Закреплённая строка «СУММА» строго внизу (над горизонтальным скроллбаром)
        totals_wrap = ttk.Frame(table_box)
        totals_wrap.pack(side=tk.BOTTOM, fill=tk.X)

        self.tree_totals = ttk.Treeview(
            totals_wrap, columns=col_ids, show="", height=1, selectmode="none", takefocus=0
        )
        self.tree_totals.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._totals_spacer = ttk.Frame(totals_wrap, width=17)
        self._totals_spacer.pack(side=tk.RIGHT, fill=tk.Y)

        # Основная прокручиваемая таблица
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

        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<<TreeviewSelect>>", self._on_selection_change)
        self.tree.bind("<ButtonRelease-1>", self._sync_totals_column_widths, add="+")
        self.tree.bind("<B1-Motion>", self._sync_totals_column_widths, add="+")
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

    # ================== АКТИВАЦИЯ И ЗАГРУЗКА ==================
    def on_activate(self, selected_zaknums=None):
        self.context_selected_zaknums = list(selected_zaknums or [])
        if len(self.context_selected_zaknums) == 1:
            self.var_zak.set(self.context_selected_zaknums[0])
        if not self._loaded_once or self.context_selected_zaknums:
            self._loaded_once = True
            self.reload_table()
        if not self.var_assign_zp.get().strip():
            self.fill_next_zp_num(silent=True)

    def _parse_ui_date(self, txt):
        s = clean_str(txt)
        if not s:
            return None
        for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                pass
        return None

    def _reset_filters(self):
        self.var_dfrom.set(format_date_obj(MIN_SHIP_DATE))
        self.var_dto.set("")
        self.var_zak.set("")
        self.var_zp_filter.set("")
        self.var_only_unnumbered.set(False)
        self.reload_table()

    def reload_table(self, preserve_selection_ids=None):
        d_from = self._parse_ui_date(self.var_dfrom.get())
        d_to = self._parse_ui_date(self.var_dto.get())
        z_flt = self.var_zak.get().strip()
        zp_flt = self.var_zp_filter.get().strip()
        only_un = bool(self.var_only_unnumbered.get())

        try:
            self.rows_all = ze.fetch_zp_rows(
                date_from=d_from,
                date_to=d_to,
                zaknum_filter=z_flt,
                zp_num_filter=zp_flt,
                only_unnumbered=only_un,
            )
        except Exception as e:
            messagebox.showerror("Ошибка чтения CCALC.ZP", str(e))
            return

        self._render_rows(preserve_selection_ids=preserve_selection_ids)
        self.lbl_status.configure(
            text=f"Загружено из CCALC.ZP: {len(self.rows_all)} конструкций",
            foreground="#15803d",
        )

    def _selected_data_rows(self):
        return [
            self.row_by_iid[iid]
            for iid in self.tree.selection()
            if iid in self.row_by_iid
        ]

    def _sort_by(self, col_id):
        if self.sort_col == col_id:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col_id
            self.sort_desc = False
        sel_ids = {r['id'] for r in self._selected_data_rows()}
        self._render_rows(preserve_selection_ids=sel_ids)

    @staticmethod
    def _natural_zp_key(val):
        s = clean_str(val)
        if not s:
            return (1, [])
        parts = [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r'(\d+)', s)]
        return (0, parts)

    def _render_rows(self, preserve_selection_ids=None):
        if self._inline_entry:
            try:
                self._inline_entry.destroy()
            except tk.TclError:
                pass
            self._inline_entry = None

        fmt_by_col = {c[0]: c[3] for c in ze.ZP_DISPLAY_COLUMNS}
        for cid, base_title, _w, _fmt in ze.ZP_DISPLAY_COLUMNS:
            arrow = (" ▼" if self.sort_desc else " ▲") if cid == self.sort_col else ""
            self.tree.heading(cid, text=base_title + arrow)

        fmt_sort = fmt_by_col.get(self.sort_col, "str")
        rows = list(self.rows_all)
        if fmt_sort in ("int", "f2", "f3"):
            rows.sort(key=lambda r: ze._to_float(r.get(self.sort_col), 0.0), reverse=self.sort_desc)
        elif fmt_sort == "date":
            rows.sort(key=lambda r: parse_db_date(r.get(self.sort_col)) or date.min, reverse=self.sort_desc)
        elif fmt_sort == "zpnum":
            rows.sort(key=lambda r: self._natural_zp_key(r.get(self.sort_col)), reverse=self.sort_desc)
        else:
            rows.sort(key=lambda r: clean_str(r.get(self.sort_col)).lower(), reverse=self.sort_desc)

        self.row_by_iid.clear()
        self.tree.delete(*self.tree.get_children())
        self.tree_totals.delete(*self.tree_totals.get_children())

        sums = {c[0]: 0.0 for c in ze.ZP_DISPLAY_COLUMNS if c[3] in ("int", "f2", "f3")}
        restore_iids = []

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

        # Заполняем закреплённую нижнюю строку «СУММА» (все столбцы начиная с «Окна шт»)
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
        self._on_selection_change()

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

    def _on_selection_change(self, _event=None):
        rows = self._selected_data_rows()
        zaks = {clean_str(r['ZAKNUM']) for r in rows}
        self.lbl_sel_count.configure(text=f"Выделено: {len(rows)} стр. ({len(zaks)} зак.)")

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
            messagebox.showwarning("Присвоение ЗП №", "Укажите номер расчёта в поле «Присвоить ЗП №» (или нажмите «➕ След. №»).")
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
        self._on_selection_change()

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
        self.var_dfrom.set("")
        self.var_dto.set("")
        self.var_zak.set("")
        self.var_zp_filter.set("")
        self.var_only_unnumbered.set(False)
        self.reload_table()
        if self._pending_excel_orders:
            excel_orders, filename, col_label = self._pending_excel_orders
            self._apply_excel_selection(excel_orders, filename=filename, col_label=col_label)

    # ================== ПЕРЕСЧЁТ В ФОНОВОМ ПОТОКЕ ==================
    def _set_busy(self, busy, status_text=None):
        self._busy = busy
        state = tk.DISABLED if busy else tk.NORMAL
        self.btn_calc_sel.configure(state=state)
        self.btn_calc_period.configure(state=state)
        if status_text:
            self.lbl_status.configure(text=status_text, foreground="#b45309" if busy else "#15803d")

    def recalculate_selected_orders(self):
        if self._busy:
            return
        zaks = {clean_str(r['ZAKNUM']) for r in self._selected_data_rows() if r.get('ZAKNUM')}
        if not zaks and self.var_zak.get().strip():
            zaks.add(self.var_zak.get().strip())
        if not zaks and self.context_selected_zaknums:
            zaks.update(self.context_selected_zaknums)

        if not zaks:
            messagebox.showwarning(
                "Пересчёт ЗП",
                "Укажите номер заказа в поле «Заказ», выделите строки в таблице ЗП "
                "или выделите нужные заказы на вкладке «Выбор»."
            )
            return

        self._run_calc_async(sorted(zaks), date_ship_map=None)

    def recalculate_period_from_list11(self):
        if self._busy:
            return
        d_from = self._parse_ui_date(self.var_dfrom.get()) or MIN_SHIP_DATE
        d_to = self._parse_ui_date(self.var_dto.get())
        try:
            ship_map = ze.fetch_eligible_orders_from_list11(date_from=d_from, date_to=d_to)
        except Exception as e:
            messagebox.showerror("Ошибка LIST11", f"Не удалось получить список заказов из LIST11:\n{e}")
            return

        if not ship_map:
            messagebox.showinfo("Пересчёт периода", "В LIST11 нет ПВХ-заказов за указанный период.")
            return

        if not messagebox.askyesno(
            "Подтверждение пересчёта",
            f"Найдено заказов в LIST11: {len(ship_map)} шт.\n"
            f"Пересчитать и обновить данные в CCALC.ZP?\n"
            f"(Присвоенные ЗП № и ручные правки MANUAL_LOCK=1 сохранятся)"
        ):
            return

        self._run_calc_async(sorted(ship_map.keys()), date_ship_map=ship_map)

    def _run_calc_async(self, zaknums, date_ship_map=None, reselect_excel_after=False):
        self._set_busy(True, f"Запуск расчёта ЗП по {len(zaknums)} заказам...")

        def _worker():
            try:
                def _prog(msg):
                    self.after(0, lambda m=msg: self.lbl_status.configure(text=m, foreground="#b45309"))

                stats = ze.calculate_and_save_zp(zaknums, date_ship_map=date_ship_map, progress_cb=_prog)
                self.after(0, lambda s=stats: self._on_calc_done(s, None, reselect_excel_after))
            except Exception as e:
                self.after(0, lambda err=e: self._on_calc_done(None, err, False))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_calc_done(self, stats, err, reselect_excel_after=False):
        self._set_busy(False)
        if err is not None:
            self.lbl_status.configure(text=f"⚠ Ошибка расчёта ЗП: {err}", foreground="#b91c1c")
            messagebox.showerror("Ошибка расчёта ЗП", str(err))
            return
        self.reload_table()
        missing = stats.get('missing_formulas') or []
        if missing:
            sample = ", ".join(missing[:3]) + ("…" if len(missing) > 3 else "")
            self.lbl_status.configure(
                text=f"✅ Пересчитано: заказов {stats['orders']}, констр. {stats['saved']}  |  ⚠ Нет в GLASS_FORMULAS ({len(missing)}): {sample}",
                foreground="#b45309",
            )
        else:
            self.lbl_status.configure(
                text=f"✅ Пересчитано: заказов {stats['orders']}, конструкций {stats['saved']}",
                foreground="#15803d",
            )

        if reselect_excel_after and self._pending_excel_orders:
            excel_orders, filename, col_label = self._pending_excel_orders
            self._apply_excel_selection(excel_orders, filename=filename, col_label=col_label)

    # ================== INLINE-ПРАВКА, ПКМ-ЭСКИЗ, ПРАВИЛА, ЭКСПОРТ ==================
    def _on_double_click(self, event):
        if self._read_only:
            return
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

    def _on_right_click(self, event):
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
                "Сначала выделите нужные заказы и нажмите «🏷 Присвоить ЗП № выделенным»."
            )
            return

        init_zp = ""
        sel_rows = self._selected_data_rows()
        if sel_rows and clean_str(sel_rows[0].get("ZP_NUM")):
            init_zp = clean_str(sel_rows[0].get("ZP_NUM"))
        elif self.var_zp_filter.get().strip():
            init_zp = self.var_zp_filter.get().strip()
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
        if not self.rows_all:
            messagebox.showwarning("Экспорт Excel", "Нет данных для выгрузки. Сначала загрузите или пересчитайте ЗП.")
            return
        zp_flt = self.var_zp_filter.get().strip() or None
        dst = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=f"ZP_export_{date.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not dst:
            return
        try:
            ze.export_zp_to_excel(self.rows_all, dst, zp_num=zp_flt)
            self.lbl_status.configure(text=f"✅ Выгружено в Excel: {dst}", foreground="#15803d")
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