# -*- coding: utf-8 -*-
"""
Модуль 22: screen_svodnaya.py (v1.7 — накопительная фильтрация по столбцам и датам во всех таблицах Сводной)
Экран раздела «Сводная»:
  - Вкладки «Очередь (999)» и «Состав сводной» используют единую таблицу `SvodOrdersTable`
    с колонками, сортировками (ЛКМ по шапке), меню MS Access (ПКМ по ячейке: эскизы, фильтры, сортировка) и
    закреплённой строкой итогов, как в окне «Заказы» (без столбцов «Статус», «Заявка», «Производитель»).
  - Учитывает настройки точности вывода чисел из `erp_settings.json` (`Площадь`, `Вес`, `Пл. пак.`).
  - В окне «Настройка пакетиков (NOM.PACET)» снято ограничение в 1500 строк и добавлен
    фильтр: выводятся только позиции, у которых наименование (`MATNAME`) начинается с «*».
  - 6 вкладок ведомостей: «Длинномер», «Штучка», «Пакетики», «Москитные сетки»,
    «Дверные петли», «Штапик» с печатью A4 (ч/б PDF), сохранением PDF и экспортом в Excel.
"""

import json
import os
import re
import tempfile
import threading
import uuid
from datetime import date
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from access_table_menu import eval_column_filter, format_filter_short, merge_column_filter, show_access_cell_menu, show_base3_materials_dialog
import config_db
from config_db import (
    clean_str,
    parse_db_date,
    format_date_obj,
    ToolTip,
)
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


def _load_precision_settings() -> dict:
    """Читает точность вывода чисел из erp_settings.json (синхронно с меню «Настройки» в main_erp.py)."""
    res = {"precision_plosh": 2, "precision_ves": 1, "precision_plosh_sp": 2}
    try:
        path = config_db.get_app_path("erp_settings.json")
        if os.path.isfile(path):
            with open(path, "r", encoding="utf-8-sig") as f:
                raw = json.load(f)
            if isinstance(raw, dict):
                for k, d in res.items():
                    if k in raw and raw[k] is not None:
                        res[k] = max(0, min(4, int(raw[k])))
    except Exception:
        pass
    return res


def _natural_key(text):
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", str(text or ""))]


def _num_sort_key(val):
    s = str(val or "").replace("\u00a0", "").replace(" ", "").replace(",", ".").strip()
    if not s:
        return (1, 0.0)
    try:
        return (0, float(s))
    except ValueError:
        return (2, 0.0)


# ================= ДИАЛОГ НАСТРОЙКИ СПРАВОЧНИКА ПАКЕТИКОВ (NOM.PACET) =================
class PacetNomEditorDialog(tk.Toplevel):
    COLS = [
        ("pacet",   "Пакетик",                 78, tk.CENTER, False),
        ("matart",  "MATART",                 135, tk.W,      False),
        ("matname", "Наименование (MATNAME)", 360, tk.W,      True),
        ("edizm",   "Ед.",                     55, tk.CENTER, False),
        ("color",   "Цвет",                   110, tk.W,      False),
        ("art1c",   "Артикул 1С",             130, tk.W,      False),
    ]

    def __init__(self, parent, on_changed=None):
        super().__init__(parent)
        self.on_changed = on_changed
        self.title("Настройка пакетиков — справочник CCALC.NOM (столбец PACET)")
        self.geometry("940x640")
        self.minsize(720, 460)
        self.transient(parent)
        self.grab_set()

        self.all_rows = []
        self.rows_by_art = {}
        self.changed = False
        self.sort_col = "pacet"
        self.sort_desc = True
        self.column_filters = {}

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
            text="💡 Показываются все позиции CCALC.NOM, у которых наименование начинается с «*» (без лимита строк). "
                 "Двойной клик/Пробел — переключить  |  ЛКМ по шапке — сортировка  |  ПКМ по ячейке — меню Access.",
            font=("Segoe UI", 8, "italic"), padding=(10, 2)
        )
        hint.pack(side=tk.TOP, fill=tk.X)

        body = ttk.Frame(self, padding=(10, 4))
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        col_ids = [c[0] for c in self.COLS]
        self.tree = ttk.Treeview(body, columns=col_ids, show="headings", selectmode="browse")
        for cid, ctitle, cw, canchor, cstretch in self.COLS:
            self.tree.heading(cid, text=ctitle, command=lambda c=cid: self._sort_by(c))
            self.tree.column(cid, width=cw, anchor=canchor, stretch=cstretch)

        sb_y = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb_y.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.tag_configure("on",  background="#dcfce7", foreground="#14532d")
        self.tree.tag_configure("off", background="#ffffff", foreground="#0f172a")
        self.tree.bind("<Double-1>", lambda _e: self._toggle_selected())
        self.tree.bind("<space>",    lambda _e: self._toggle_selected())
        self.tree.bind("<Button-3>", self._on_right_click)

        bot = ttk.Frame(self, padding=(10, 6))
        bot.pack(side=tk.BOTTOM, fill=tk.X)
        self.lbl_info = ttk.Label(bot, text="", font=("Segoe UI", 9, "bold"), foreground="#475569")
        self.lbl_info.pack(side=tk.LEFT)
        ttk.Button(bot, text="Закрыть", command=self._on_close).pack(side=tk.RIGHT)
        ttk.Button(bot, text="✓ Переключить выбранный", command=self._toggle_selected).pack(side=tk.RIGHT, padx=6)

    def _reset_search(self):
        self.var_search.set("")
        self.var_only_on.set(False)
        self.column_filters.clear()
        self._reload()

    def _sort_by_dir(self, col_id, descending=False):
        self.sort_col = col_id
        self.sort_desc = bool(descending)
        self._render_tree()

    def _apply_access_filter(self, col_id, flt_dict):
        self.column_filters[col_id] = merge_column_filter(self.column_filters.get(col_id), flt_dict)
        self._render_tree()

    def _clear_col_filter(self, col_id):
        self.column_filters.pop(col_id, None)
        self._render_tree()

    def _clear_all_col_filters(self):
        self.column_filters.clear()
        self._render_tree()

    def _on_right_click(self, event):
        region = self.tree.identify("region", event.x, event.y)
        if region == "heading":
            return "break"
        if region not in ("cell", "tree"):
            return
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
            self.tree.focus(iid)
        col_ident = self.tree.identify_column(event.x)
        try:
            c_idx = int(col_ident.lstrip("#")) - 1
        except Exception:
            c_idx = 0
        if not (0 <= c_idx < len(self.COLS)):
            c_idx = 0
        col_id, col_title = self.COLS[c_idx][0], self.COLS[c_idx][1]
        vals = self.tree.item(iid, "values") or ()
        cell_disp = clean_str(vals[c_idx] if c_idx < len(vals) else "")

        show_access_cell_menu(
            self, event.x_root, event.y_root,
            col_id=col_id,
            col_title=col_title,
            col_type="text",
            cell_display=cell_disp,
            has_col_filter=(col_id in self.column_filters),
            has_any_filter=bool(self.column_filters),
            on_sort=self._sort_by_dir,
            on_apply_filter=self._apply_access_filter,
            on_clear_col_filter=self._clear_col_filter,
            on_clear_all_filters=self._clear_all_col_filters,
            extra_actions=[("✓ Переключить «Пакетик» (Да/Нет)", self._toggle_selected)],
        )
        return "break"

    def _sort_by(self, col_id):
        if self.sort_col == col_id:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col_id
            self.sort_desc = (col_id == "pacet")
        self._render_tree()

    def _reload(self):
        try:
            rows = fetch_nom_for_pacet_editor(
                search_text=self.var_search.get().strip(),
                only_checked=self.var_only_on.get(),
                limit=None,
            )
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить CCALC.NOM:\n{e}", parent=self)
            return

        self.all_rows = []
        self.rows_by_art.clear()
        seen = set()
        for r in rows:
            art = clean_str(r.get("MATART"))
            mname = clean_str(r.get("MATNAME"))
            if not art or not mname.startswith("*"):
                continue
            if art in seen:
                continue
            seen.add(art)
            is_on = bool(int(r.get("PACET") or 0))
            self.rows_by_art[art] = is_on
            self.all_rows.append({
                "pacet": is_on,
                "matart": art,
                "matname": mname,
                "edizm": clean_str(r.get("EDIZM")),
                "color": clean_str(r.get("COLOR")),
                "art1c": clean_str(r.get("ART_1C")),
            })
        self._render_tree()

    def _render_tree(self):
        for cid, base_title, _, _, _ in self.COLS:
            mark = " ⧩" if cid in self.column_filters else ""
            arrow = (" ▼" if self.sort_desc else " ▲") if cid == self.sort_col else ""
            self.tree.heading(cid, text=base_title + mark + arrow)

        filtered = []
        for r in self.all_rows:
            art = r["matart"]
            is_on = self.rows_by_art.get(art, False)
            ok = True
            for fcol, flt in self.column_filters.items():
                val = ("✓ Да" if is_on else "— Нет") if fcol == "pacet" else r.get(fcol, "")
                if not eval_column_filter(val, flt, col_type="text"):
                    ok = False
                    break
            if ok:
                filtered.append(r)

        if self.sort_col == "pacet":
            ordered = sorted(
                filtered,
                key=lambda x: (1 if self.rows_by_art.get(x["matart"], False) else 0, _natural_key(x["matname"])),
                reverse=self.sort_desc,
            )
        else:
            ordered = sorted(
                filtered,
                key=lambda x: _natural_key(x.get(self.sort_col)),
                reverse=self.sort_desc,
            )

        self.tree.delete(*self.tree.get_children())
        for r in ordered:
            art = r["matart"]
            is_on = self.rows_by_art.get(art, False)
            self.tree.insert(
                "", tk.END, iid=art,
                values=(
                    "✓ Да" if is_on else "— Нет",
                    art,
                    r["matname"],
                    r["edizm"],
                    r["color"],
                    r["art1c"],
                ),
                tags=("on" if is_on else "off",),
            )
        on_cnt = sum(1 for v in self.rows_by_art.values() if v)
        flt_info = f" из {len(self.all_rows)}" if self.column_filters else ""
        self.lbl_info.configure(
            text=f"Показано позиций (MATNAME на «*»): {len(ordered)}{flt_info}  |  Отмечено для пакетиков: {on_cnt}"
        )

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
        self.lbl_info.configure(
            text=f"Показано позиций (MATNAME на «*»): {len(self.rows_by_art)}  |  Отмечено для пакетиков: {on_cnt}"
        )

    def _on_close(self):
        if self.changed and self.on_changed:
            try:
                self.on_changed()
            except Exception:
                pass
        self.destroy()


# ================= ТАБЛИЦА ЗАКАЗОВ КАК В «ЗАКАЗЫ» (БЕЗ СТАТУС, ЗАЯВКА, ПРОИЗВОДИТЕЛЬ) =================
class SvodOrdersTable(ttk.Frame):
    """
    Таблица заказов с колонками, сортировками (ЛКМ по шапке), меню MS Access (ПКМ по ячейке: эскизы, фильтры, сортировка)
    и закреплённой строкой итогов, как в окне «Заказы», без столбцов «Статус», «Заявка», «Производитель».
    """
    DATE_FILTER_COLS = {"date_zay", "date_ship"}
    NUM_FILTER_COLS = {"konstr", "izdel", "plosh", "ves", "sp_1k", "sp_2k", "plosh_sp"}
    FLAG_FILTER_COLS = {"shpros", "arka", "nepryamoe", "dver", "plenka", "shtulp"}

    COLUMNS = [
        ("zaknum",    "№Заказа",       115, tk.W,      "№ Заказа (LIST11 / LIST1.Заказчи)"),
        ("date_zay",  "Дата",           82, tk.CENTER, "Дата заявки (LIST11 / LIST1.дата заявки)"),
        ("date_ship", "Дата отгрузки",  95, tk.CENTER, "Дата отгрузки (LIST11.Дата отгрузки)"),
        ("konstr",    "Констр",         58, tk.CENTER, "Общее количество конструкций в заказе (SUM BASE4.KOLVO)"),
        ("izdel",     "Издел",          56, tk.CENTER, "Количество изделий в заказе (BASE7: рамы или створки без рамы)"),
        ("plosh",     "Площадь",        68, tk.E,      "Площадь заказа, м² (LIST11 / LIST1.мкв / BASE4)"),
        ("ves",       "Вес",            68, tk.E,      "Общий вес заказа, кг (BASE4.VES)"),
        ("sp_1k",     "1К",             44, tk.CENTER, "Количество однокамерных стеклопакетов (BASE6)"),
        ("sp_2k",     "2К",             44, tk.CENTER, "Количество двухкамерных стеклопакетов (BASE6)"),
        ("shpros",    "ШП",             32, tk.CENTER, "Наличие шпросов в заказе (BASE7 / BASE6)"),
        ("plosh_sp",  "Пл. пак.",       68, tk.E,      "Площадь стеклопакетов, м² (BASE4.PLMKVSTEKL)"),
        ("seriya",    "Серия",         100, tk.W,      "Серия профиля (LIST11 / BASE1.SERIES)"),
        ("color",     "Цвет",          110, tk.W,      "Цвет профиля (LIST11 / BASE1.COLORNAME)"),
        ("arka",      "А",              28, tk.CENTER, "Арка"),
        ("nepryamoe", "Н",              28, tk.CENTER, "Непрямое"),
        ("dver",      "Д",              28, tk.CENTER, "Дверь"),
        ("plenka",    "П",              28, tk.CENTER, "Пленка"),
        ("shtulp",    "Ш",              28, tk.CENTER, "Штульп"),
        ("prim",      "Примечание",    180, tk.W,      "Примечание (LIST11 / LIST1.комент)"),
    ]

    def __init__(
        self,
        parent,
        on_row_right_click=None,
        on_selection_changed=None,
        on_refresh_done=None,
        external_filter_fn=None,
        highlight_unchecked=False,
    ):
        super().__init__(parent)
        self.on_row_right_click = on_row_right_click
        self.on_selection_changed = on_selection_changed
        self.on_refresh_done = on_refresh_done
        self.external_filter_fn = external_filter_fn
        self.highlight_unchecked = highlight_unchecked

        self.all_orders = []
        self.order_by_zaknum = {}
        self.filtered_orders = []

        self.sort_col = "date_zay"
        self.sort_desc = True
        self.column_filters = {}
        self._filter_popup = None
        self._summary_sync_pending = False
        self._precision = _load_precision_settings()

        self._build_ui()

    def _build_ui(self):
        col_ids = [c[0] for c in self.COLUMNS]

        main_tree_frame = ttk.Frame(self)
        main_tree_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(
            main_tree_frame,
            columns=col_ids,
            show="headings",
            selectmode="extended",
        )

        summary_frame = ttk.Frame(self)
        summary_frame.pack(side=tk.TOP, fill=tk.X)

        self.tree_summary = ttk.Treeview(
            summary_frame,
            columns=col_ids,
            show="tree",
            height=1,
            selectmode="none",
        )
        self.tree_summary.column("#0", width=0, minwidth=0, stretch=False)

        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd",  background="#f8fafc")
        self.tree.tag_configure("warn", background="#fef3c7")
        self.tree_summary.tag_configure(
            "summary",
            background="#e2e8f0",
            foreground="#0f172a",
            font=("Segoe UI", 9, "bold"),
        )

        self.col_titles = {}
        self.col_tooltips = {}
        for idx, (c_id, c_title, c_width, c_anchor, c_tip) in enumerate(self.COLUMNS, start=1):
            self.col_titles[c_id] = c_title
            self.col_tooltips[f"#{idx}"] = c_tip + "\n(ЛКМ — сортировка | ПКМ по ячейке — меню Access)"
            self.tree.heading(c_id, text=c_title, command=lambda col=c_id: self.sort_by_column(col))
            is_narrow_flag = c_id in self.FLAG_FILTER_COLS
            min_w = 24 if is_narrow_flag else 40
            self.tree.column(c_id, width=c_width, minwidth=min_w, anchor=c_anchor, stretch=not is_narrow_flag)
            self.tree_summary.column(c_id, width=c_width, minwidth=1, anchor=c_anchor, stretch=False)

        self.sb_y = ttk.Scrollbar(main_tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.summary_sb_spacer = ttk.Frame(summary_frame, width=17)
        self.summary_sb_spacer.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_summary.pack(side=tk.LEFT, fill=tk.X, expand=True)

        def _sync_xscroll(*args):
            self.tree.xview(*args)
            self.tree_summary.xview(*args)

        def _on_xscroll(first, last):
            sb_x.set(first, last)
            self.tree_summary.xview_moveto(first)

        sb_x = ttk.Scrollbar(self, orient=tk.HORIZONTAL, command=_sync_xscroll)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)

        self.tree.configure(yscrollcommand=self.sb_y.set, xscrollcommand=_on_xscroll)
        self.tree.bind("<ButtonRelease-1>", self._schedule_sync_summary_widths, add="+")
        self.tree.bind("<B1-Motion>", self._on_drag_resize, add="+")
        self.tree.bind("<Configure>", self._schedule_sync_summary_widths, add="+")
        self.sb_y.bind("<Configure>", self._schedule_sync_summary_widths, add="+")

        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        self.header_tooltip = ToolTip(self.tree)
        self.tree.bind("<Motion>", self._on_mouse_motion)
        self.tree.bind("<Leave>", lambda _e: self.header_tooltip.hide())

    def _on_drag_resize(self, event):
        if self.tree.identify_region(event.x, event.y) == "separator":
            self._schedule_sync_summary_widths()

    def _schedule_sync_summary_widths(self, _event=None):
        if self._summary_sync_pending:
            return
        self._summary_sync_pending = True
        self.after_idle(self._sync_summary_widths)

    def _sync_summary_widths(self):
        self._summary_sync_pending = False
        if not self.tree_summary.winfo_exists():
            return
        try:
            sb_w = self.sb_y.winfo_width()
            if sb_w > 1:
                self.summary_sb_spacer.configure(width=sb_w)
            self.tree_summary.column("#0", width=0, minwidth=0, stretch=False)
            for c_id, _, _, _, _ in self.COLUMNS:
                w = int(self.tree.column(c_id, "width"))
                self.tree_summary.column(c_id, width=w, minwidth=1, stretch=False)
            self.tree_summary.xview_moveto(self.tree.xview()[0])
        except tk.TclError:
            pass

    def _on_mouse_motion(self, event):
        if self.tree.identify("region", event.x, event.y) == "heading":
            col_ident = self.tree.identify_column(event.x)
            tip = self.col_tooltips.get(col_ident, "")
            if tip:
                self.header_tooltip.show_at(tip, event.x_root, event.y_root)
                return
        self.header_tooltip.hide()

    def _on_select(self, _event=None):
        if self.on_selection_changed:
            self.on_selection_changed()

    def _fmt_float_col(self, val, prec_key, default_digits):
        f = _to_float(val, 0.0)
        if abs(f) < 1e-9:
            return ""
        digits = self._precision.get(prec_key, default_digits)
        return f"{f:.{digits}f}"

    def _prepare_order_row(self, raw_o: dict) -> dict:
        item = dict(raw_o)
        konstr_v = int(round(_to_float(item.get("konstr"), 0.0)))
        izdel_v = int(round(_to_float(item.get("izdel"), 0.0)))
        sp1_v = int(round(_to_float(item.get("sp_1k"), 0.0)))
        sp2_v = int(round(_to_float(item.get("sp_2k"), 0.0)))

        plosh_v = _to_float(item.get("plosh_val", item.get("plosh")), 0.0)
        ves_v = _to_float(item.get("ves_val", item.get("ves")), 0.0)
        pl_sp_v = _to_float(item.get("plosh_sp_val", item.get("plosh_sp")), 0.0)

        item["konstr_num"] = konstr_v
        item["izdel_num"] = izdel_v
        item["sp_1k_num"] = sp1_v
        item["sp_2k_num"] = sp2_v
        item["plosh_val"] = plosh_v
        item["ves_val"] = ves_v
        item["plosh_sp_val"] = pl_sp_v

        item["konstr_disp"] = str(konstr_v) if konstr_v > 0 else ""
        item["izdel_disp"] = str(izdel_v) if izdel_v > 0 else ""
        item["plosh_disp"] = self._fmt_float_col(plosh_v, "precision_plosh", 2)
        item["ves_disp"] = self._fmt_float_col(ves_v, "precision_ves", 1)
        item["sp_1k_disp"] = str(sp1_v) if sp1_v > 0 else ""
        item["sp_2k_disp"] = str(sp2_v) if sp2_v > 0 else ""
        item["plosh_sp_disp"] = self._fmt_float_col(pl_sp_v, "precision_plosh_sp", 2)
        return item

    def _disp_value(self, item: dict, col_id: str) -> str:
        if col_id in ("konstr", "izdel", "plosh", "ves", "sp_1k", "sp_2k", "plosh_sp"):
            return str(item.get(f"{col_id}_disp") or "")
        return str(item.get(col_id) or "")

    def set_orders(self, orders, preserve_selection=False, preserve_scroll=False):
        self._precision = _load_precision_settings()
        prev_sel = list(self.tree.selection()) if preserve_selection else []
        prev_y = self.tree.yview()[0] if preserve_scroll else None
        prev_x = self.tree.xview()[0] if preserve_scroll else None

        self.all_orders = [self._prepare_order_row(o) for o in (orders or [])]
        self.order_by_zaknum = {o["zaknum"]: o for o in self.all_orders}
        self.refresh(restore_selection=prev_sel if preserve_selection else None)

        if prev_y is not None:
            try:
                self.tree.yview_moveto(prev_y)
            except Exception:
                pass
        if prev_x is not None:
            try:
                self.tree.xview_moveto(prev_x)
                self.tree_summary.xview_moveto(prev_x)
            except Exception:
                pass

    def clear(self):
        self.all_orders.clear()
        self.order_by_zaknum.clear()
        self.filtered_orders.clear()
        self.tree.delete(*self.tree.get_children())
        self.tree_summary.delete(*self.tree_summary.get_children())

    def reset_column_filters(self):
        self.column_filters.clear()
        self.refresh()

    def get_selected_zaknums(self):
        return list(self.tree.selection())

    def select_zaknums(self, zaknums):
        target = {clean_str(z) for z in (zaknums or []) if clean_str(z)}
        iids = [iid for iid in self.tree.get_children() if iid in target]
        if iids:
            self.tree.selection_set(iids)
            self.tree.see(iids[0])
            if self.on_selection_changed:
                self.on_selection_changed()

    def select_all_visible(self):
        ch = self.tree.get_children()
        if ch:
            self.tree.selection_set(ch)
            if self.on_selection_changed:
                self.on_selection_changed()

    def is_filter_popup_open(self) -> bool:
        if self._filter_popup is not None:
            try:
                return bool(self._filter_popup.winfo_exists())
            except tk.TclError:
                return False
        return False

    def sort_by_column(self, col_id):
        if self.sort_col == col_id:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col_id
            self.sort_desc = False
        self.refresh(restore_selection=list(self.tree.selection()))

    def sort_by_column_dir(self, col_id, descending=False):
        self.sort_col = col_id
        self.sort_desc = bool(descending)
        self.refresh(restore_selection=list(self.tree.selection()))

    def _apply_access_filter(self, col_id, flt_dict):
        self.column_filters[col_id] = merge_column_filter(self.column_filters.get(col_id), flt_dict)
        self.refresh()

    # ---------- ПКМ ПО ЯЧЕЙКЕ (МЕНЮ MS ACCESS: ЭСКИЗЫ, ФИЛЬТРЫ, СОРТИРОВКА) ----------
    def _on_right_click(self, event):
        region = self.tree.identify("region", event.x, event.y)
        if region == "heading":
            return "break"
        if region not in ("cell", "tree"):
            return
        iid = self.tree.identify_row(event.y)
        if not iid or iid not in self.order_by_zaknum:
            return

        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
            self.tree.focus(iid)

        item = self.order_by_zaknum[iid]
        zaknum = clean_str(item.get("zaknum"))

        col_ident = self.tree.identify_column(event.x)
        try:
            c_idx = int(col_ident.lstrip("#")) - 1
        except Exception:
            c_idx = 0
        if not (0 <= c_idx < len(self.COLUMNS)):
            c_idx = 0

        col_id, col_title = self.COLUMNS[c_idx][0], self.COLUMNS[c_idx][1]
        cell_disp = self._disp_value(item, col_id)
        cell_d = None
        if col_id in self.DATE_FILTER_COLS:
            col_type = "date"
            cell_d = item.get(f"{col_id}_obj")
        elif col_id in self.NUM_FILTER_COLS:
            col_type = "number"
        elif col_id in self.FLAG_FILTER_COLS:
            col_type = "flag"
        else:
            col_type = "text"

        show_access_cell_menu(
            self,
            event.x_root,
            event.y_root,
            col_id=col_id,
            col_title=col_title,
            col_type=col_type,
            cell_display=cell_disp,
            cell_date_obj=cell_d,
            has_col_filter=(col_id in self.column_filters),
            has_any_filter=bool(self.column_filters),
            on_sort=self.sort_by_column_dir,
            on_apply_filter=self._apply_access_filter,
            on_clear_col_filter=self._clear_column_filter,
            on_clear_all_filters=self._clear_all_column_filters,
            on_open_list_filter=self._open_column_filter_popup,
            preview_label=f"🖼 Показать эскизы заказа ({zaknum})",
            on_preview=(lambda z=zaknum, info=item: self.on_row_right_click(z, info)) if self.on_row_right_click else None,
            materials_label=(f"🧾 Показать материал заказа ({zaknum})" if zaknum else None),
            on_show_materials=((lambda z=zaknum: show_base3_materials_dialog(self, z)) if zaknum else None),
            copy_order_value=zaknum,
        )
        return "break"

    def _get_orders_for_filter_choices(self, exclude_col_id):
        res = []
        for item in self.all_orders:
            if self.external_filter_fn and not self.external_filter_fn(item):
                continue
            if self._matches_column_filters(item, exclude_col=exclude_col_id):
                res.append(item)
        return res

    def _clear_column_filter(self, col_id):
        if col_id in self.column_filters:
            del self.column_filters[col_id]
            self.refresh()

    def _clear_all_column_filters(self):
        self.column_filters.clear()
        self.refresh()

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
        dlg.transient(self.winfo_toplevel())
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

        # 1. ФЛАГИ
        if col_id in self.FLAG_FILTER_COLS:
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
                self.refresh()
                dlg.destroy()

            apply_fn = _apply_flag
            win_w, win_h = 260, 175

        # 2. ДАТЫ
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
                self.refresh()
                dlg.destroy()

            apply_fn = _apply_date
            win_w, win_h = 310, 320

        # 3. ЧИСЛА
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
                    self.refresh()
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
                self.refresh()
                dlg.destroy()

            ent_v1.bind("<Return>", lambda _e: _apply_num())
            ent_v2.bind("<Return>", lambda _e: _apply_num())
            apply_fn = _apply_num
            win_w, win_h = 300, 210

        # 4. ТЕКСТ
        else:
            EMPTY_LABEL = "(Пусто)"
            raw_vals = sorted(
                {str(it.get(col_id) or "").strip() for it in source_orders},
                key=lambda s: (s == "", _natural_key(s)),
            )
            display_vals = [EMPTY_LABEL if v == "" else v for v in raw_vals]

            var_q = tk.StringVar(value=cur_flt["raw"] if (cur_flt and cur_flt["op"] == "contains") else "")
            row_q = ttk.Frame(container)
            row_q.pack(fill=tk.X, pady=(0, 6))
            ttk.Label(row_q, text="Поиск:").pack(side=tk.LEFT)
            ent_q = ttk.Entry(row_q, textvariable=var_q)
            ent_q.pack(side=tk.LEFT, padx=(6, 0), fill=tk.X, expand=True)

            pre_selected = cur_flt["value"] if (cur_flt and cur_flt["op"] == "in") else None
            check_vars = {v: tk.BooleanVar(value=(True if pre_selected is None else (v in pre_selected))) for v in raw_vals}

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
                    disp_picked = [EMPTY_LABEL if k == "" else k for k in sorted(picked, key=_natural_key)]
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
                self.refresh()
                dlg.destroy()

            ent_q.bind("<Return>", lambda _e: _apply_text())
            apply_fn = _apply_text
            win_w, win_h = 320, 350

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
            if col_id in self.DATE_FILTER_COLS:
                if not eval_column_filter(item.get(col_id), flt, col_type="date", date_obj=item.get(f"{col_id}_obj")):
                    return False
            elif col_id in self.NUM_FILTER_COLS:
                if not eval_column_filter(self._disp_value(item, col_id), flt, col_type="number"):
                    return False
            elif col_id in self.FLAG_FILTER_COLS:
                if not eval_column_filter(item.get(col_id), flt, col_type="flag"):
                    return False
            else:
                if not eval_column_filter(item.get(col_id), flt, col_type="text"):
                    return False
        return True

    @staticmethod
    def _numeric_value(item: dict, col_id: str) -> float:
        if col_id in ("plosh", "ves", "plosh_sp"):
            return float(item.get(f"{col_id}_val") or 0.0)
        if col_id in ("konstr", "izdel", "sp_1k", "sp_2k"):
            return float(item.get(f"{col_id}_num") or 0)
        return _to_float(item.get(col_id), 0.0)

    def refresh(self, restore_selection=None):
        for c_id, base_title, _, _, _ in self.COLUMNS:
            mark = " ⧩" if c_id in self.column_filters else ""
            arrow = (" ▼" if self.sort_desc else " ▲") if c_id == self.sort_col else ""
            self.tree.heading(c_id, text=base_title + mark + arrow)

        filtered = []
        for item in self.all_orders:
            if self.external_filter_fn and not self.external_filter_fn(item):
                continue
            if self.column_filters and not self._matches_column_filters(item):
                continue
            filtered.append(item)

        if self.sort_col == "date_zay":
            filtered.sort(key=lambda x: (x.get("date_zay_obj") or date.min, x["zaknum"]), reverse=self.sort_desc)
        elif self.sort_col == "date_ship":
            filtered.sort(key=lambda x: (x.get("date_ship_obj") or date.min, x["zaknum"]), reverse=self.sort_desc)
        elif self.sort_col in self.NUM_FILTER_COLS:
            filtered.sort(key=lambda x: self._numeric_value(x, self.sort_col), reverse=self.sort_desc)
        else:
            filtered.sort(key=lambda x: _natural_key(x.get(self.sort_col)), reverse=self.sort_desc)

        self.filtered_orders = filtered
        self.tree.delete(*self.tree.get_children())

        for idx, item in enumerate(filtered):
            tag = "even" if idx % 2 == 0 else "odd"
            if self.highlight_unchecked and not item.get("checked"):
                tag = "warn"
            vals = tuple(self._disp_value(item, c[0]) for c in self.COLUMNS)
            self.tree.insert("", tk.END, iid=item["zaknum"], values=vals, tags=(tag,))

        # Строка итогов (выровнена по столбцам, без подписей СУММА слева)
        sum_konstr = sum(item["konstr_num"] for item in filtered)
        sum_izdel = sum(item["izdel_num"] for item in filtered)
        sum_plosh = sum(item["plosh_val"] for item in filtered)
        sum_ves = sum(item["ves_val"] for item in filtered)
        sum_sp1 = sum(item["sp_1k_num"] for item in filtered)
        sum_sp2 = sum(item["sp_2k_num"] for item in filtered)
        sum_shpros = sum(1 for item in filtered if item.get("shpros"))
        sum_plosh_sp = sum(item["plosh_sp_val"] for item in filtered)
        sum_arka = sum(1 for item in filtered if item.get("arka"))
        sum_nepr = sum(1 for item in filtered if item.get("nepryamoe"))
        sum_dver = sum(1 for item in filtered if item.get("dver"))
        sum_plenka = sum(1 for item in filtered if item.get("plenka"))
        sum_shtulp = sum(1 for item in filtered if item.get("shtulp"))

        summary_map = {
            "konstr":    str(sum_konstr) if sum_konstr else "",
            "izdel":     str(sum_izdel) if sum_izdel else "",
            "plosh":     self._fmt_float_col(sum_plosh, "precision_plosh", 2),
            "ves":       self._fmt_float_col(sum_ves, "precision_ves", 1),
            "sp_1k":     str(sum_sp1) if sum_sp1 else "",
            "sp_2k":     str(sum_sp2) if sum_sp2 else "",
            "shpros":    str(sum_shpros) if sum_shpros else "",
            "plosh_sp":  self._fmt_float_col(sum_plosh_sp, "precision_plosh_sp", 2),
            "arka":      str(sum_arka) if sum_arka else "",
            "nepryamoe": str(sum_nepr) if sum_nepr else "",
            "dver":      str(sum_dver) if sum_dver else "",
            "plenka":    str(sum_plenka) if sum_plenka else "",
            "shtulp":    str(sum_shtulp) if sum_shtulp else "",
        }
        summary_vals = tuple(summary_map.get(c[0], "") for c in self.COLUMNS)
        self.tree_summary.delete(*self.tree_summary.get_children())
        self.tree_summary.insert("", tk.END, iid="__SUMMARY__", text="", values=summary_vals, tags=("summary",))
        self._schedule_sync_summary_widths()
        self.after(35, self._sync_summary_widths)

        if restore_selection:
            still_here = [z for z in restore_selection if self.tree.exists(z)]
            if still_here:
                self.tree.selection_set(still_here)

        if self.on_refresh_done:
            self.on_refresh_done()

    def active_filters_description(self) -> str:
        if not self.column_filters:
            return ""
        return ", ".join(
            f"{self.col_titles.get(c, c)} ({format_filter_short(f)})"
            for c, f in self.column_filters.items()
        )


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
        self._report_tables = {}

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

        ttk.Separator(top2, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)
        ttk.Button(top2, text="📦 Проверить наличие", command=self._on_check_availability).pack(side=tk.LEFT, padx=2)
        ttk.Button(top2, text="✅ Списать в цех", command=self._on_writeoff_to_shop).pack(side=tk.LEFT, padx=2)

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

    def _make_tree(self, parent, cols_spec, selectmode="extended", table_key=None, num_cols=(), zak_col_id=None):
        frame = ttk.Frame(parent)
        frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        col_ids = [c[0] for c in cols_spec]
        tree = ttk.Treeview(frame, columns=col_ids, show="headings", selectmode=selectmode)
        for cid, title, w, anchor, stretch in cols_spec:
            if table_key:
                tree.heading(cid, text=title, command=lambda tk_k=table_key, c=cid: self._sort_report_table(tk_k, c))
            else:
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
        tree.tag_configure("deficit", background="#fee2e2", foreground="#991b1b")
        if table_key:
            self._report_tables[table_key] = {
                "tree": tree,
                "cols_spec": list(cols_spec),
                "col_ids": col_ids,
                "num_cols": set(num_cols),
                "zak_col_id": zak_col_id,
                "footer_lbl": None,
                "rows": [],
                "filters": {},
                "sort_col": None,
                "sort_desc": False,
                "base_footer": "",
            }
            tree.bind("<Button-3>", lambda e, tk_k=table_key: self._on_report_right_click(tk_k, e))
        return tree

    def _register_report_footer(self, table_key, lbl):
        if table_key in self._report_tables:
            self._report_tables[table_key]["footer_lbl"] = lbl

    def _set_report_rows(self, table_key, rows_list, base_footer_text):
        st = self._report_tables.get(table_key)
        if not st:
            return
        st["rows"] = rows_list
        st["base_footer"] = base_footer_text
        self._render_report_table(table_key)

    def _sort_report_table(self, table_key, col_id):
        st = self._report_tables.get(table_key)
        if not st:
            return
        if st["sort_col"] == col_id:
            st["sort_desc"] = not st["sort_desc"]
        else:
            st["sort_col"] = col_id
            st["sort_desc"] = False
        self._render_report_table(table_key)

    def _sort_report_table_dir(self, table_key, col_id, descending=False):
        st = self._report_tables.get(table_key)
        if not st:
            return
        st["sort_col"] = col_id
        st["sort_desc"] = bool(descending)
        self._render_report_table(table_key)

    def _render_report_table(self, table_key):
        st = self._report_tables.get(table_key)
        if not st:
            return
        tree = st["tree"]
        cols_spec = st["cols_spec"]
        col_ids = st["col_ids"]
        num_cols = st["num_cols"]
        filters = st["filters"]

        for cid, base_title, _w, _anc, _str in cols_spec:
            mark = " ⧩" if cid in filters else ""
            arrow = (" ▼" if st["sort_desc"] else " ▲") if cid == st["sort_col"] else ""
            tree.heading(cid, text=base_title + mark + arrow)

        col_idx_map = {cid: i for i, cid in enumerate(col_ids)}
        filtered = []
        for r in st["rows"]:
            vals = r["vals"]
            ok = True
            for fcol, flt in filters.items():
                ci = col_idx_map.get(fcol)
                if ci is None or ci >= len(vals):
                    continue
                ctype = "number" if fcol in num_cols else "text"
                if not eval_column_filter(vals[ci], flt, col_type=ctype):
                    ok = False
                    break
            if ok:
                filtered.append(r)

        if st["sort_col"] in col_idx_map:
            si = col_idx_map[st["sort_col"]]
            if st["sort_col"] in num_cols:
                filtered.sort(key=lambda r: _num_sort_key(r["vals"][si]), reverse=st["sort_desc"])
            else:
                filtered.sort(key=lambda r: _natural_key(r["vals"][si]), reverse=st["sort_desc"])

        tree.delete(*tree.get_children())
        for idx, r in enumerate(filtered):
            r_tag = r["tag"] if r.get("tag") == "deficit" else ("even" if idx % 2 == 0 else "odd")
            tree.insert("", tk.END, values=r["vals"], tags=(r_tag,))

        lbl = st.get("footer_lbl")
        if lbl is not None:
            txt = st.get("base_footer", "")
            if filters:
                title_map = {c[0]: c[1] for c in cols_spec}
                f_parts = [f"{title_map.get(c, c)}: {format_filter_short(f)}" for c, f in filters.items()]
                txt = f"{txt}  |  Показано: {len(filtered)} из {len(st['rows'])}  |  Фильтры: {', '.join(f_parts)}"
            lbl.configure(text=txt)

    def _on_report_right_click(self, table_key, event):
        st = self._report_tables.get(table_key)
        if not st:
            return
        tree = st["tree"]
        region = tree.identify("region", event.x, event.y)
        if region == "heading":
            return "break"
        if region not in ("cell", "tree"):
            return
        iid = tree.identify_row(event.y)
        if not iid:
            return
        if iid not in tree.selection():
            tree.selection_set(iid)
            tree.focus(iid)

        col_ident = tree.identify_column(event.x)
        try:
            c_idx = int(col_ident.lstrip("#")) - 1
        except Exception:
            c_idx = 0
        cols_spec = st["cols_spec"]
        if not (0 <= c_idx < len(cols_spec)):
            c_idx = 0

        col_id, col_title = cols_spec[c_idx][0], cols_spec[c_idx][1]
        vals = tree.item(iid, "values") or ()
        cell_disp = clean_str(vals[c_idx] if c_idx < len(vals) else "")
        col_type = "number" if col_id in st["num_cols"] else "text"

        zaknum = ""
        if st["zak_col_id"] and st["zak_col_id"] in st["col_ids"]:
            zi = st["col_ids"].index(st["zak_col_id"])
            if zi < len(vals):
                zaknum = clean_str(vals[zi])

        def _apply_f(cid, flt):
            st["filters"][cid] = merge_column_filter(st["filters"].get(cid), flt)
            self._render_report_table(table_key)

        def _clear_f(cid):
            st["filters"].pop(cid, None)
            self._render_report_table(table_key)

        def _clear_all():
            st["filters"].clear()
            self._render_report_table(table_key)

        kon_num = 0
        if table_key == "moskitki" and "konid" in st["col_ids"]:
            ki = st["col_ids"].index("konid")
            if ki < len(vals):
                ks = clean_str(vals[ki])
                if ks.isdigit() and int(ks) > 0:
                    kon_num = int(ks)

        mat_lbl = None
        mat_cb = None
        if zaknum:
            if kon_num > 0:
                mat_lbl = f"🧾 Показать материал конструкции ({zaknum} К{kon_num})"
                mat_cb = lambda z=zaknum, kn=kon_num: show_base3_materials_dialog(self, z, konnum=kn)
            else:
                mat_lbl = f"🧾 Показать материал заказа ({zaknum})"
                mat_cb = lambda z=zaknum: show_base3_materials_dialog(self, z)

        order_info = self.tbl_svod_orders.order_by_zaknum.get(zaknum, {"zaknum": zaknum}) if zaknum else None

        show_access_cell_menu(
            self, event.x_root, event.y_root,
            col_id=col_id,
            col_title=col_title,
            col_type=col_type,
            cell_display=cell_disp,
            has_col_filter=(col_id in st["filters"]),
            has_any_filter=bool(st["filters"]),
            on_sort=lambda cid, desc, tk_k=table_key: self._sort_report_table_dir(tk_k, cid, desc),
            on_apply_filter=_apply_f,
            on_clear_col_filter=_clear_f,
            on_clear_all_filters=_clear_all,
            preview_label=(f"🖼 Показать эскизы заказа ({zaknum})" if zaknum else None),
            on_preview=((lambda z=zaknum, oi=order_info: self._open_preview(z, oi)) if zaknum else None),
            materials_label=mat_lbl,
            on_show_materials=mat_cb,
            copy_order_value=(zaknum or None),
        )
        return "break"

    # ---------- ВКЛАДКА 0: ОЧЕРЕДЬ (999) ----------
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

        ttk.Label(flt, text="Отгрузка:").pack(side=tk.LEFT, padx=(10, 4))
        self.var_q_ship = tk.StringVar(value="Все")
        self.cmb_q_ship = ttk.Combobox(flt, textvariable=self.var_q_ship, state="readonly", width=12)
        self.cmb_q_ship.pack(side=tk.LEFT)
        self.cmb_q_ship.bind("<<ComboboxSelected>>", lambda _e: self._refresh_queue_tree())

        ttk.Label(flt, text="Машина:").pack(side=tk.LEFT, padx=(8, 4))
        self.var_q_car = tk.StringVar(value="Все")
        self.cmb_q_car = ttk.Combobox(flt, textvariable=self.var_q_car, state="readonly", width=9)
        self.cmb_q_car.pack(side=tk.LEFT)
        self.cmb_q_car.bind("<<ComboboxSelected>>", lambda _e: self._refresh_queue_tree())

        ttk.Label(flt, text="Искать в:").pack(side=tk.LEFT, padx=(10, 4))
        self.var_q_col = tk.StringVar(value="ВСЕ СТОЛБЦЫ")
        q_col_names = ["ВСЕ СТОЛБЦЫ"] + [c[1] for c in SvodOrdersTable.COLUMNS]
        self.cmb_q_col = ttk.Combobox(flt, textvariable=self.var_q_col, values=q_col_names, state="readonly", width=14)
        self.cmb_q_col.pack(side=tk.LEFT)
        self.cmb_q_col.bind("<<ComboboxSelected>>", lambda _e: self._refresh_queue_tree())

        ttk.Label(flt, text="Поиск:").pack(side=tk.LEFT, padx=(8, 4))
        self.var_q_search = tk.StringVar()
        self.var_q_search.trace_add("write", lambda *_: self._refresh_queue_tree())
        ttk.Entry(flt, textvariable=self.var_q_search, width=18).pack(side=tk.LEFT)

        ttk.Button(flt, text="Выделить все видимые", command=self._select_all_queue).pack(side=tk.RIGHT, padx=2)
        ttk.Button(flt, text="✕ Сброс", width=8, command=self._reset_queue_filters).pack(side=tk.RIGHT, padx=4)

        self.tbl_queue = SvodOrdersTable(
            tab,
            on_row_right_click=self._open_preview,
            on_selection_changed=self._update_queue_footer,
            on_refresh_done=self._update_queue_footer,
            external_filter_fn=self._queue_external_filter,
            highlight_unchecked=True,
        )
        self.tbl_queue.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.lbl_queue_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_queue_footer.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- ВКЛАДКА 1: СОСТАВ СВОДНОЙ ----------
    def _build_tab_svod_orders(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 📦 Состав сводной ")

        flt = ttk.Frame(tab)
        flt.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        ttk.Label(flt, text="Искать в:").pack(side=tk.LEFT)
        self.var_so_col = tk.StringVar(value="ВСЕ СТОЛБЦЫ")
        so_col_names = ["ВСЕ СТОЛБЦЫ"] + [c[1] for c in SvodOrdersTable.COLUMNS]
        self.cmb_so_col = ttk.Combobox(flt, textvariable=self.var_so_col, values=so_col_names, state="readonly", width=15)
        self.cmb_so_col.pack(side=tk.LEFT, padx=(4, 8))
        self.cmb_so_col.bind("<<ComboboxSelected>>", lambda _e: self.tbl_svod_orders.refresh())

        ttk.Label(flt, text="Поиск:").pack(side=tk.LEFT)
        self.var_so_search = tk.StringVar()
        self.var_so_search.trace_add("write", lambda *_: self.tbl_svod_orders.refresh())
        ttk.Entry(flt, textvariable=self.var_so_search, width=22).pack(side=tk.LEFT, padx=(4, 6))

        ttk.Button(flt, text="✕ Сброс", width=8, command=self._reset_svod_orders_filters).pack(side=tk.LEFT)

        self.tbl_svod_orders = SvodOrdersTable(
            tab,
            on_row_right_click=self._open_preview,
            on_refresh_done=self._update_svod_orders_footer,
            external_filter_fn=self._svod_orders_external_filter,
            highlight_unchecked=False,
        )
        self.tbl_svod_orders.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.lbl_svod_orders_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_svod_orders_footer.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- ВКЛАДКИ 2..7: ВЕДОМОСТИ ----------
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
        self.tree_dlin = self._make_tree(tab, cols, selectmode="browse", table_key="dlinnomer", num_cols=("kolvo", "ostatok"))
        self.lbl_dlin_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_dlin_footer.pack(side=tk.BOTTOM, fill=tk.X)
        self._register_report_footer("dlinnomer", self.lbl_dlin_footer)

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
        self.tree_sht = self._make_tree(tab, cols, selectmode="browse", table_key="shtuchka", num_cols=("svod_num", "kolvo", "ostatok"))
        self.lbl_sht_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_sht_footer.pack(side=tk.BOTTOM, fill=tk.X)
        self._register_report_footer("shtuchka", self.lbl_sht_footer)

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
        self.tree_packets = self._make_tree(tab, cols, selectmode="browse", table_key="packets", num_cols=("kolvo",), zak_col_id="zaknum")
        self.lbl_packets_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_packets_footer.pack(side=tk.BOTTOM, fill=tk.X)
        self._register_report_footer("packets", self.lbl_packets_footer)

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
        self.tree_ms = self._make_tree(tab, cols, selectmode="browse", table_key="moskitki", num_cols=("konid", "l", "h", "kolvo", "l_cut", "h_cut", "deduct"), zak_col_id="zaknum")
        self.lbl_ms_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_ms_footer.pack(side=tk.BOTTOM, fill=tk.X)
        self._register_report_footer("moskitki", self.lbl_ms_footer)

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
        self.tree_petli = self._make_tree(tab, cols, selectmode="browse", table_key="petli", num_cols=("kolvo",), zak_col_id="zaknum")
        self.lbl_petli_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_petli_footer.pack(side=tk.BOTTOM, fill=tk.X)
        self._register_report_footer("petli", self.lbl_petli_footer)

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
        self.tree_shtapik = self._make_tree(tab, cols, selectmode="browse", table_key="shtapik", num_cols=("kolvo",), zak_col_id="zaknum")
        self.lbl_shtapik_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(4, 4))
        self.lbl_shtapik_footer.pack(side=tk.BOTTOM, fill=tk.X)
        self._register_report_footer("shtapik", self.lbl_shtapik_footer)

    # ================= ВНЕШНИЕ ФИЛЬТРЫ ДЛЯ ТАБЛИЦ ОЧЕРЕДИ И СОСТАВА =================
    @staticmethod
    def _matches_search_query(item: dict, col_title: str, query: str) -> bool:
        if not query:
            return True
        title_to_cid = {c[1]: c[0] for c in SvodOrdersTable.COLUMNS}
        target_cid = title_to_cid.get(col_title)
        if target_cid:
            if target_cid in SvodOrdersTable.FLAG_FILTER_COLS and query in ("1", "да", "+"):
                return bool(item.get(target_cid))
            val_str = str(item.get(f"{target_cid}_disp", item.get(target_cid)) or "").lower()
            return query in val_str
        return any(
            query in str(item.get(f"{c[0]}_disp", item.get(c[0])) or "").lower()
            for c in SvodOrdersTable.COLUMNS
        )

    def _queue_external_filter(self, item: dict) -> bool:
        if self.var_q_only_checked.get() and not item.get("checked"):
            return False
        f_ship = self.var_q_ship.get()
        if f_ship == "(Пусто)" and item.get("date_ship"):
            return False
        elif f_ship not in ("Все", "(Пусто)") and item.get("date_ship") != f_ship:
            return False
        f_car = self.var_q_car.get()
        if f_car == "(Пусто)" and item.get("machine"):
            return False
        elif f_car not in ("Все", "(Пусто)") and item.get("machine") != f_car:
            return False
        q = self.var_q_search.get().strip().lower()
        return self._matches_search_query(item, self.var_q_col.get(), q)

    def _svod_orders_external_filter(self, item: dict) -> bool:
        q = self.var_so_search.get().strip().lower()
        return self._matches_search_query(item, self.var_so_col.get(), q)

    # ================= АКТИВАЦИЯ И ЗАГРУЗКА ДАННЫХ =================
    def on_activate(self, select_svod_num=None, preselect_zaknums=None):
        try:
            ensure_svod_schema()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось инициализировать схему Сводной:\n{e}", parent=self)
            return

        self.refresh_all(select_svod_num=select_svod_num)

        if preselect_zaknums:
            self.notebook.select(0)
            self.tbl_queue.select_zaknums(preselect_zaknums)

    def refresh_if_idle(self, remote_notice: str = ""):
        """Тихое обновление от шины sync_bus с сохранением выделения и прокрутки."""
        if self._busy_sync:
            return
        if self.tbl_queue.is_filter_popup_open() or self.tbl_svod_orders.is_filter_popup_open():
            return
        if self._pacet_dlg is not None:
            try:
                if self._pacet_dlg.winfo_exists():
                    return
            except tk.TclError:
                pass
        self.refresh_all(
            select_svod_num=self.current_svod_num,
            silent_errors=True,
            preserve_view=True,
        )
        if remote_notice:
            self.lbl_status.configure(text=remote_notice)

    def refresh_all(self, select_svod_num=None, silent_errors=False, preserve_view=False):
        target_num = select_svod_num if select_svod_num is not None else self.current_svod_num
        try:
            next_num = get_next_svod_num()
            self.btn_create_svod.configure(text=f"➕ Сформировать сводную № {next_num}")

            self.queue_orders = fetch_orders_by_zayavka(UNASSIGNED_ZAYAVKA, include_empty_as_999=True)
            self.queue_by_zak = {o["zaknum"]: o for o in self.queue_orders}
            self._populate_queue_filter_lists()
            self.tbl_queue.set_orders(
                self.queue_orders,
                preserve_selection=preserve_view,
                preserve_scroll=preserve_view,
            )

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
                self._load_svod_bundle(self.svod_label_to_num[picked_lbl], preserve_view=preserve_view)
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
        self.var_q_col.set("ВСЕ СТОЛБЦЫ")
        self.var_q_search.set("")
        self.tbl_queue.reset_column_filters()

    def _reset_svod_orders_filters(self):
        self.var_so_col.set("ВСЕ СТОЛБЦЫ")
        self.var_so_search.set("")
        self.tbl_svod_orders.reset_column_filters()

    def _select_all_queue(self):
        self.tbl_queue.select_all_visible()

    def _refresh_queue_tree(self):
        self.tbl_queue.refresh(restore_selection=self.tbl_queue.get_selected_zaknums())

    def _update_queue_footer(self):
        vis = self.tbl_queue.filtered_orders
        sel = self.tbl_queue.get_selected_zaknums()
        sel_k = sum(self.queue_by_zak[z].get("konstr", 0) for z in sel if z in self.queue_by_zak)
        sel_i = sum(self.queue_by_zak[z].get("izdel", 0) for z in sel if z in self.queue_by_zak)
        sel_p = sum(_to_float(self.queue_by_zak[z].get("plosh_val", self.queue_by_zak[z].get("plosh")), 0.0)
                    for z in sel if z in self.queue_by_zak)
        flt_txt = self.tbl_queue.active_filters_description()
        flt_part = f"  |  Фильтры: {flt_txt}" if flt_txt else ""
        self.lbl_queue_footer.configure(
            text=f"В очереди (999) показано: {len(vis)} из {len(self.queue_orders)}  |  "
                 f"Выделено: {len(sel)} зак., {sel_k} констр., {sel_i} издел., {_fmt_num(sel_p, 2)} м²{flt_part}"
        )

    def _update_svod_orders_footer(self):
        vis = self.tbl_svod_orders.filtered_orders
        tot_all = len(self.tbl_svod_orders.all_orders)
        tot_k = sum(o.get("konstr_num", 0) for o in vis)
        tot_i = sum(o.get("izdel_num", 0) for o in vis)
        tot_p = sum(o.get("plosh_val", 0.0) for o in vis)
        flt_txt = self.tbl_svod_orders.active_filters_description()
        flt_part = f"  |  Фильтры: {flt_txt}" if flt_txt else ""
        sv_lbl = f"Сводная № {self.current_svod_num}: " if self.current_svod_num is not None else ""
        self.lbl_svod_orders_footer.configure(
            text=f"{sv_lbl}заказов {len(vis)} из {tot_all}, конструкций {tot_k}, изделий {tot_i}, "
                 f"площадь {_fmt_num(tot_p, 2)} м²{flt_part}"
        )

    def _on_svod_selected(self):
        lbl = self.var_svod_choice.get()
        num = self.svod_label_to_num.get(lbl)
        if num is not None:
            self._load_svod_bundle(num)

    def _clear_svod_tabs(self):
        self.tbl_svod_orders.clear()
        for st in self._report_tables.values():
            st["rows"] = []
            st["base_footer"] = ""
            st["tree"].delete(*st["tree"].get_children())
        for lb in (
            self.lbl_svod_orders_footer, self.lbl_dlin_footer, self.lbl_sht_footer,
            self.lbl_packets_footer, self.lbl_ms_footer, self.lbl_petli_footer, self.lbl_shtapik_footer
        ):
            lb.configure(text="")

    def _load_svod_bundle(self, svod_num, preserve_view=False):
        self.current_svod_num = int(svod_num)
        try:
            bundle = fetch_svod_bundle(self.current_svod_num)
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить сводную № {svod_num}:\n{e}", parent=self)
            return

        self.current_bundle = bundle
        self._clear_svod_tabs()

        # 1. Состав сводной
        orders = bundle.get("orders") or []
        self.tbl_svod_orders.set_orders(
            orders,
            preserve_selection=preserve_view,
            preserve_scroll=preserve_view,
        )

        # 2. Длинномер
        dlin = bundle.get("dlinnomer") or []
        dlin_rows = []
        for r in dlin:
            ost_v = r.get("OSTATOK_1C")
            is_def = (ost_v is not None) and (_to_float(ost_v) + 1e-6 < _to_float(r.get("KOLVO")))
            dlin_rows.append({
                "vals": (
                    clean_str(r.get("MATART")),
                    clean_str(r.get("MATNAME")),
                    _fmt_num(r.get("KOLVO"), 2),
                    clean_str(r.get("EDIZM")),
                    clean_str(r.get("MATCOLOR")),
                    _fmt_num(ost_v, 2) if ost_v is not None else "",
                ),
                "tag": "deficit" if is_def else "",
            })
        self._set_report_rows("dlinnomer", dlin_rows, f"Длинномер (м/п., м.кв.): {len(dlin)} поз.")

        # 3. Штучка
        sht = bundle.get("shtuchka") or []
        sht_rows = []
        for r in sht:
            ost_v = r.get("OSTATOK_1C")
            is_def = (ost_v is not None) and (_to_float(ost_v) + 1e-6 < _to_float(r.get("KOLVO")))
            sht_rows.append({
                "vals": (
                    str(svod_num),
                    clean_str(r.get("MATART")),
                    clean_str(r.get("MATNAME")),
                    _fmt_num(r.get("KOLVO"), 2),
                    clean_str(r.get("EDIZM")),
                    clean_str(r.get("ART_1C")),
                    _fmt_num(ost_v, 2) if ost_v is not None else "",
                ),
                "tag": "deficit" if is_def else "",
            })
        self._set_report_rows("shtuchka", sht_rows, f"Штучка (склад штучных материалов): {len(sht)} поз.")

        # 4. Пакетики
        pkts = bundle.get("packets") or []
        pkt_rows = []
        for pkt in pkts:
            for it in pkt["items"]:
                kol = _to_float(it.get("KOLVO"), 0.0)
                k_str = _fmt_num(kol, 0 if abs(kol - round(kol)) < 1e-4 else 2)
                pkt_rows.append({
                    "vals": (
                        pkt["zaknum"], pkt.get("ship_car", ""),
                        it["MATART"], it["MATNAME"], it["EDIZM"], k_str, it["MATCOLOR"],
                    ),
                    "tag": "",
                })
        self._set_report_rows("packets", pkt_rows, f"Пакетики (NOM.PACET = Да): заказов {len(pkts)}, позиций {len(pkt_rows)}")

        # 5. Москитные сетки
        ms_list = bundle.get("moskitki") or []
        ms_rows = [
            {
                "vals": (
                    r.get("SHIP_CAR", ""), r.get("ZAKNUM", ""), r.get("KONID", ""),
                    r.get("MATNAME", ""), _fmt_dim(r.get("L")), _fmt_dim(r.get("H")),
                    str(r.get("KOLVO", 1)), _fmt_dim(r.get("L_CUT")), _fmt_dim(r.get("H_CUT")),
                    str(r.get("DEDUCT", 64)), r.get("COLORNAME", ""),
                ),
                "tag": "",
            }
            for r in ms_list
        ]
        tot_ms = sum(int(r.get("KOLVO") or 0) for r in ms_list)
        self._set_report_rows("moskitki", ms_rows, f"Москитные сетки (BASE10): {len(ms_list)} строк, всего {tot_ms} шт.")

        # 6. Дверные петли
        petli = bundle.get("petli") or []
        pet_rows = [
            {
                "vals": (
                    r.get("SHIP_CAR", ""), r.get("ZAKNUM", ""),
                    r.get("MATART", ""), r.get("MATNAME", ""),
                    r.get("MATCOLOR", ""), _fmt_num(r.get("KOLVO"), 0),
                ),
                "tag": "",
            }
            for r in petli
        ]
        tot_pet = sum(_to_float(r.get("KOLVO"), 0.0) for r in petli)
        self._set_report_rows("petli", pet_rows, f"Дверные петли (правило ЗП): {len(petli)} строк, всего {_fmt_num(tot_pet, 0)} шт.")

        # 7. Штапик
        shtap = bundle.get("shtapik") or []
        sh_rows = [
            {
                "vals": (
                    r.get("SHIP_CAR", ""), r.get("ZAKNUM", ""),
                    r.get("MATART", ""), r.get("MATNAME", ""),
                    r.get("MATCOLOR", ""), _fmt_num(r.get("KOLVO"), 2),
                ),
                "tag": "",
            }
            for r in shtap
        ]
        tot_sh = sum(_to_float(r.get("KOLVO"), 0.0) for r in shtap)
        self._set_report_rows("shtapik", sh_rows, f"Штапик: {len(shtap)} строк, всего {_fmt_num(tot_sh, 2)} м/п.")

        self.lbl_status.configure(
            text=f"Открыта сводная № {svod_num}  |  Заказов: {len(orders)}  |  "
                 f"Длинномер: {len(dlin)}  |  Штучка: {len(sht)}  |  Пакетики: {len(pkts)} зак."
        )

    # ================= ДЕЙСТВИЯ ПОЛЬЗОВАТЕЛЯ =================
    def _on_create_svod_from_queue(self):
        sel = self.tbl_queue.get_selected_zaknums()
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

    def _on_check_availability(self):
        if self.current_svod_num is None:
            messagebox.showinfo("Наличие", "Сначала выберите сводную в списке.", parent=self)
            return
        try:
            import uchet_engine
            res = uchet_engine.check_svod_availability(self.current_svod_num, mark_stage2=False)
        except Exception as e:
            messagebox.showerror("Ошибка проверки наличия", str(e), parent=self)
            return

        self._load_svod_bundle(self.current_svod_num)
        def_cnt = res["deficit_cnt"]
        if def_cnt == 0:
            uchet_engine.check_svod_availability(self.current_svod_num, mark_stage2=True)
            if self.on_svod_changed:
                try:
                    self.on_svod_changed()
                except Exception:
                    pass
            messagebox.showinfo(
                "Наличие подтверждено",
                f"✅ По Сводной № {self.current_svod_num} все {res['total_items']} позиций есть на складе.\n"
                f"Этап [3] Наличие отмечен зелёным.",
                parent=self,
            )
        else:
            lines = [
                f"• {d['matart']} ({d['matname'][:40]}): нужно {d['need']}, остаток {d['stock']} (не хватает {d['shortage']} {d['edizm']})"
                for d in res["deficit_items"][:10]
            ]
            if def_cnt > 10:
                lines.append(f"... и ещё {def_cnt - 10} поз.")
            mark = messagebox.askyesno(
                f"Проверка наличия — дефицит по {def_cnt} поз.",
                f"Остатки из «Учета» загружены в Сводную № {self.current_svod_num} (дефицит подсвечен красным):\n\n"
                + "\n".join(lines)
                + "\n\nВсё равно отметить этап [3] Наличие как проверенный?",
                parent=self,
            )
            if mark:
                uchet_engine.check_svod_availability(self.current_svod_num, mark_stage2=True)
                if self.on_svod_changed:
                    try:
                        self.on_svod_changed()
                    except Exception:
                        pass

    def _on_writeoff_to_shop(self):
        if self.current_svod_num is None:
            messagebox.showinfo("Списание", "Сначала выберите сводную в списке.", parent=self)
            return
        if not messagebox.askyesno(
            "Списание сводной в цех",
            f"Создать и провести накладную списания «9-{self.current_svod_num} / 0» в модуле «Учет»\n"
            f"по всем позициям Сводной № {self.current_svod_num} и отметить этап [4] Списан?",
            parent=self,
        ):
            return
        try:
            import uchet_engine
            res = uchet_engine.writeoff_svod_to_shop(self.current_svod_num)
        except Exception as e:
            messagebox.showerror("Ошибка списания в цех", str(e), parent=self)
            return
        self._load_svod_bundle(self.current_svod_num)
        if self.on_svod_changed:
            try:
                self.on_svod_changed()
            except Exception:
                pass
        messagebox.showinfo(
            "Сводная списана в цех",
            f"✅ Проведена накладная {res['doc_num']} в модуле «Учет».\n"
            f"Позиций списано: {res['items_cnt']}\n"
            f"Этап [4] Списан в таблице «Заказы» переведён в зелёный.",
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
            return self.tbl_queue.get_selected_zaknums()
        if tab_idx == 1:
            return self.tbl_svod_orders.get_selected_zaknums()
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
