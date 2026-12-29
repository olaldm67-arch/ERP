# -*- coding: utf-8 -*-
"""
Временный модуль тестирования раздела «Печать» (бывш. «Задания в цех»)
и Редактора печатных форм: test_print_forms.py (v2.3)

Изменения v2.0:
  - Полностью убраны демо-данные (работа строго по реальным заказам и заявкам из БД MySQL).
  - Расширенный выбор заказов из CCALC.LIST1 (+ LIST11 / BASE1):
      * диалог «Выбрать из LIST1…» с живым поиском, фильтром по Заявке №, фильтром по дате отгрузки,
        мультивыбором заказов и кнопкой «Выбрать всю заявку»;
      * быстрые режимы: «Заказ(ы) из LIST1», «Заявка № (LIST1)» и «Раскрой № (RASKROI)».
  - Эскизы конструкций (IZDCUR) в PDF строятся как уменьшенные векторные чертежи из construction_preview.py.
  - Интерактивное визуальное редактирование прямо на предпросмотре PDF:
      * клик по элементу на листе выделяет его в дереве и инспекторе свойств;
      * перетаскивание мышью перемещает элемент с шагом сетки (0.5 / 1 / 2 мм);
      * перетаскивание правого нижнего маркера изменяет ширину и высоту (для надписей, чертежей, рисунков, линий);
      * двойной клик по надписи на листе сразу открывает «Редактор текста ($Переменные)»;
      * история отмены Ctrl+Z (до 40 шагов).

Запуск из папки ERP:
    python test_print_forms.py
"""

import copy
import json
import os
import shutil
import sys
import tempfile
import uuid
from pathlib import Path
from typing import Any, Callable, Optional

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

import print_forms_engine as pfe

try:
    import fitz  # PyMuPDF
    HAS_FITZ = True
except Exception:
    fitz = None
    HAS_FITZ = False

try:
    import pypdfium2
    HAS_PDFIUM = True
except Exception:
    pypdfium2 = None
    HAS_PDFIUM = False

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except Exception:
    Image = None
    ImageTk = None
    HAS_PIL = False


def _summarize_element(elem: dict[str, Any]) -> str:
    et = elem.get("type", "")
    if et == "label":
        return str(elem.get("text") or "").replace("\n", " ")[:64]
    if et == "spacer":
        return f"Высота: {elem.get('height', 3)} мм"
    if et == "line":
        return f"x={elem.get('x', 0)}, шир={elem.get('width', 196)} мм"
    if et == "set_font":
        st = []
        if elem.get("bold"):
            st.append("Ж")
        if elem.get("italic"):
            st.append("К")
        return f"{elem.get('font_name', 'Arial')} {elem.get('font_size', 9)} pt {' '.join(st)}".strip()
    if et == "drawable":
        dv = elem.get("var_name", "IZDCUR")
        return f"{dv} ({elem.get('width', 84)}×{elem.get('height', 68)} мм)"
    if et == "table":
        src = elem.get("source", "")
        cols_n = len(elem.get("columns") or [])
        return f"{src} ({cols_n} кол.)"
    if et == "image":
        p = str(elem.get("path") or "")
        return Path(p).name if p else "(файл не выбран)"
    if et in ("cycle_start", "cycle_end"):
        c_code = elem.get("cycle", "CONSTRUCTIONS")
        extra = ""
        if et == "cycle_start" and elem.get("grid_h"):
            extra = f" [сетка ×{elem.get('grid_h_count', 2)}]"
        if et == "cycle_end" and elem.get("new_page_each"):
            extra = " [новая стр.]"
        return f"{c_code} — {pfe.CYCLE_TYPE_LABELS.get(c_code, '')}{extra}"
    return ""


def _snap_mm(val: float, step: float) -> float:
    if step <= 0:
        return round(val, 1)
    return round(round(val / step) * step, 2)


# ================== ДИАЛОГ РАСШИРЕННОГО ВЫБОРА ЗАКАЗОВ ИЗ LIST1 ==================
class List1OrderPickerDialog(tk.Toplevel):
    """Окно выбора одного или нескольких заказов из CCALC.LIST1 (с поиском, фильтром по заявке и дате)."""

    def __init__(
        self,
        parent: tk.Misc,
        orders: list[dict[str, Any]],
        zayavki: list[str],
        selected_zaknums: list[str],
        on_apply: Callable[[list[str], str], None],
    ):
        super().__init__(parent)
        self.orders = orders
        self.zayavki = zayavki
        self.on_apply = on_apply
        self._selected_init = set(selected_zaknums or [])

        self.title(f"Выбор заказа из CCALC.LIST1 (всего загружено: {len(orders)})")
        self.geometry("1040x600")
        self.minsize(820, 440)
        self.transient(parent)
        self.grab_set()

        # Фильтры
        flt = ttk.Frame(self, padding=(10, 8))
        flt.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(flt, text="Поиск (Заказ / Цвет / Комментарий):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_q = tk.StringVar()
        ent_q = ttk.Entry(flt, textvariable=self.var_q, width=28)
        ent_q.pack(side=tk.LEFT, padx=(4, 12))
        ent_q.bind("<KeyRelease>", lambda _e: self._populate())

        ttk.Label(flt, text="Заявка №:").pack(side=tk.LEFT)
        self.var_zay = tk.StringVar(value="Все")
        cmb_z = ttk.Combobox(flt, textvariable=self.var_zay, values=["Все"] + list(zayavki), width=12)
        cmb_z.pack(side=tk.LEFT, padx=(4, 12))
        cmb_z.bind("<<ComboboxSelected>>", lambda _e: self._populate())
        cmb_z.bind("<KeyRelease>", lambda _e: self._populate())

        ttk.Label(flt, text="Отгрузка (содерж.):").pack(side=tk.LEFT)
        self.var_ship = tk.StringVar()
        ent_sh = ttk.Entry(flt, textvariable=self.var_ship, width=12)
        ent_sh.pack(side=tk.LEFT, padx=(4, 10))
        ent_sh.bind("<KeyRelease>", lambda _e: self._populate())

        ttk.Button(flt, text="Сброс", command=self._reset_filters).pack(side=tk.LEFT)

        # Таблица заказов
        body = ttk.Frame(self, padding=(10, 2))
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols = ("zaknum", "zayavka", "date_zay", "date_ship", "car", "prof", "color", "plosh", "comment")
        self.tree = ttk.Treeview(body, columns=cols, show="headings", selectmode="extended")
        hdrs = [
            ("zaknum",    "№ Заказа",     125, tk.W),
            ("zayavka",   "Заявка №",      76, tk.CENTER),
            ("date_zay",  "Дата заявки",   86, tk.CENTER),
            ("date_ship", "Отгрузка",      86, tk.CENTER),
            ("car",       "Маш.",          46, tk.CENTER),
            ("prof",      "Профиль/Серия",130, tk.W),
            ("color",     "Цвет",         145, tk.W),
            ("plosh",     "м²",            58, tk.E),
            ("comment",   "Комментарий",  240, tk.W),
        ]
        for cid, title, w, anc in hdrs:
            self.tree.heading(cid, text=title)
            self.tree.column(cid, width=w, anchor=anc, stretch=(cid in ("comment", "color")))

        sb_y = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Double-1>", lambda _e: self._apply_selected())
        self.bind("<Escape>", lambda _e: self.destroy())

        # Нижняя панель
        foot = ttk.Frame(self, padding=(10, 8))
        foot.pack(side=tk.BOTTOM, fill=tk.X)

        self.lbl_cnt = ttk.Label(foot, text="", foreground="#475569")
        self.lbl_cnt.pack(side=tk.LEFT)

        ttk.Button(foot, text="Отмена", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(foot, text="✅ Загрузить выбранные заказы", command=self._apply_selected).pack(side=tk.RIGHT, padx=4)
        ttk.Button(foot, text="📦 Загрузить всю заявку выбранной строки", command=self._apply_whole_zayavka).pack(side=tk.RIGHT, padx=4)

        self._populate()
        ent_q.focus_set()

    def _reset_filters(self):
        self.var_q.set("")
        self.var_zay.set("Все")
        self.var_ship.set("")
        self._populate()

    def _populate(self):
        self.tree.delete(*self.tree.get_children())
        q = self.var_q.get().strip().lower()
        zay_f = self.var_zay.get().strip()
        ship_f = self.var_ship.get().strip().lower()

        shown = 0
        sel_iids = []
        for o in self.orders:
            if zay_f and zay_f != "Все" and o["zayavka"] != zay_f:
                continue
            if ship_f and ship_f not in o["date_ship"].lower():
                continue
            if q:
                hay = f"{o['zaknum']} {o['zayavka']} {o['proizvod']} {o['series']} {o['color']} {o['comment']}".lower()
                if q not in hay:
                    continue
            prof_s = " ".join(x for x in (o["proizvod"], o["series"]) if x)
            pl_s = f"{o['plosh']:.2f}" if o["plosh"] > 0 else ""
            iid = o["zaknum"]
            self.tree.insert("", tk.END, iid=iid, values=(
                o["zaknum"], o["zayavka"], o["date_zay"], o["date_ship"], o["car_num"],
                prof_s, o["color"], pl_s, o["comment"],
            ))
            shown += 1
            if iid in self._selected_init:
                sel_iids.append(iid)

        if sel_iids:
            self.tree.selection_set(sel_iids)
            self.tree.see(sel_iids[0])
        self.lbl_cnt.configure(text=f"Показано заказов: {shown} из {len(self.orders)} (выбор нескольких: Ctrl / Shift)")

    def _apply_selected(self):
        sel = list(self.tree.selection())
        if not sel:
            messagebox.showwarning("Выбор заказа", "Выделите хотя бы один заказ в таблице.", parent=self)
            return
        self.on_apply(sel, "")
        self.destroy()

    def _apply_whole_zayavka(self):
        sel = list(self.tree.selection())
        zay = ""
        if sel:
            vals = self.tree.item(sel[0], "values")
            zay = str(vals[1] or "").strip() if len(vals) > 1 else ""
        if not zay and self.var_zay.get() not in ("", "Все"):
            zay = self.var_zay.get().strip()
        if not zay:
            messagebox.showwarning("Выбор заявки", "У выделенного заказа не заполнена «Заявка №».", parent=self)
            return
        self.on_apply([], zay)
        self.destroy()


# ================== ДИАЛОГ «РЕДАКТОР ТЕКСТА И ПЕРЕМЕННЫХ» (form7.JPG) ==================
class TextVariableEditorDialog(tk.Toplevel):
    """Окно редактирования текста надписи/ячейки с каталогом переменных из BASE и LIST1/LIST11."""

    def __init__(self, parent: tk.Misc, initial_text: str, on_apply: Callable[[str], None]):
        super().__init__(parent)
        self.on_apply = on_apply
        self.title("Редактор текста и переменных")
        self.geometry("820x620")
        self.minsize(680, 480)
        self.transient(parent)
        self.grab_set()

        top_box = ttk.Frame(self, padding=(10, 8))
        top_box.pack(side=tk.TOP, fill=tk.X)

        lf_txt = ttk.LabelFrame(top_box, text="Надпись (используйте $ИмяПеременной)", padding=6)
        lf_txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 8))
        self.txt = tk.Text(lf_txt, height=5, font=("Segoe UI", 10), wrap=tk.WORD)
        self.txt.pack(fill=tk.BOTH, expand=True)
        self.txt.insert("1.0", initial_text or "")

        btn_col = ttk.Frame(top_box)
        btn_col.pack(side=tk.RIGHT, fill=tk.Y)
        ttk.Button(btn_col, text="OK", width=12, command=self._ok).pack(pady=(6, 4))
        ttk.Button(btn_col, text="Отмена", width=12, command=self.destroy).pack(pady=4)

        lf_vars = ttk.LabelFrame(self, text="Переменные (BASE1..14, LIST1, LIST11, циклы)", padding=8)
        lf_vars.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(2, 10))

        flt_bar = ttk.Frame(lf_vars)
        flt_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))
        ttk.Label(flt_bar, text="Группа:").pack(side=tk.LEFT)
        groups = ["Все"] + list(dict.fromkeys(v[2] for v in pfe.VARIABLE_CATALOG))
        self.var_grp = tk.StringVar(value="Все")
        cmb_grp = ttk.Combobox(flt_bar, textvariable=self.var_grp, values=groups, state="readonly", width=24)
        cmb_grp.pack(side=tk.LEFT, padx=(4, 12))
        cmb_grp.bind("<<ComboboxSelected>>", lambda _e: self._populate())

        ttk.Label(flt_bar, text="Поиск:").pack(side=tk.LEFT)
        self.var_q = tk.StringVar(value="")
        ent_q = ttk.Entry(flt_bar, textvariable=self.var_q, width=28)
        ent_q.pack(side=tk.LEFT, padx=(4, 8), fill=tk.X, expand=True)
        ent_q.bind("<KeyRelease>", lambda _e: self._populate())

        body = ttk.Frame(lf_vars)
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(body, columns=("num", "name", "group", "desc"), show="headings", selectmode="browse")
        self.tree.heading("num", text="№")
        self.tree.heading("name", text="Имя")
        self.tree.heading("group", text="Источник")
        self.tree.heading("desc", text="Описание")
        self.tree.column("num", width=46, anchor=tk.CENTER, stretch=False)
        self.tree.column("name", width=165, anchor=tk.W, stretch=False)
        self.tree.column("group", width=135, anchor=tk.W, stretch=False)
        self.tree.column("desc", width=330, anchor=tk.W, stretch=True)

        sb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.LEFT, fill=tk.Y)

        right_btn = ttk.Frame(body, padding=(8, 0, 0, 0))
        right_btn.pack(side=tk.RIGHT, fill=tk.Y)
        ttk.Button(right_btn, text="Вставить\nпеременную", width=14, command=self._insert_selected).pack(pady=4)

        self.tree.bind("<Double-1>", lambda _e: self._insert_selected())
        self.bind("<Escape>", lambda _e: self.destroy())
        self._populate()
        self.txt.focus_set()

    def _populate(self):
        self.tree.delete(*self.tree.get_children())
        grp = self.var_grp.get()
        q = self.var_q.get().strip().lower()
        for num, name, g, desc in pfe.VARIABLE_CATALOG:
            if grp != "Все" and g != grp:
                continue
            if q and (q not in name.lower()) and (q not in desc.lower()) and (q not in g.lower()):
                continue
            self.tree.insert("", tk.END, iid=name, values=(num, name, g, desc))

    def _insert_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        self.txt.insert(tk.INSERT, f"${sel[0]}")
        self.txt.focus_set()

    def _ok(self):
        self.on_apply(self.txt.get("1.0", "end-1c"))
        self.destroy()


# ================== ДИАЛОГ РЕДАКТИРОВАНИЯ КОЛОНОК ТАБЛИЦЫ ==================
class TableColumnsDialog(tk.Toplevel):
    def __init__(self, parent: tk.Misc, source_code: str, columns: list[dict], on_apply: Callable[[list[dict]], None]):
        super().__init__(parent)
        self.source_code = source_code
        self.cols = copy.deepcopy(columns or [])
        self.on_apply = on_apply

        self.title(f"Колонки таблицы — {pfe.TABLE_SOURCE_LABELS.get(source_code, source_code)}")
        self.geometry("760x440")
        self.transient(parent)
        self.grab_set()

        bar = ttk.Frame(self, padding=(8, 6))
        bar.pack(side=tk.TOP, fill=tk.X)
        ttk.Button(bar, text="➕ Добавить", command=self._add_col).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(bar, text="⬆ Вверх", command=lambda: self._move(-1)).pack(side=tk.LEFT, padx=2)
        ttk.Button(bar, text="⬇ Вниз", command=lambda: self._move(1)).pack(side=tk.LEFT, padx=2)
        ttk.Button(bar, text="✖ Удалить", command=self._del_col).pack(side=tk.LEFT, padx=(2, 10))
        ttk.Button(bar, text="↺ По умолчанию", command=self._reset_default).pack(side=tk.LEFT)

        body = ttk.Frame(self, padding=(8, 2))
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(body, columns=("title", "w", "align", "tpl"), show="headings", selectmode="browse")
        self.tree.heading("title", text="Заголовок")
        self.tree.heading("w", text="Ширина мм")
        self.tree.heading("align", text="Выравн.")
        self.tree.heading("tpl", text="Шаблон значения ($Переменная)")
        self.tree.column("title", width=180, anchor=tk.W)
        self.tree.column("w", width=80, anchor=tk.E, stretch=False)
        self.tree.column("align", width=70, anchor=tk.CENTER, stretch=False)
        self.tree.column("tpl", width=360, anchor=tk.W)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._load_selected())

        ed = ttk.LabelFrame(self, text="Свойства выбранной колонки", padding=8)
        ed.pack(side=tk.TOP, fill=tk.X, padx=8, pady=6)
        self.var_title = tk.StringVar()
        self.var_w = tk.StringVar(value="25")
        self.var_align = tk.StringVar(value="L")
        self.var_tpl = tk.StringVar()

        ttk.Label(ed, text="Заголовок:").grid(row=0, column=0, sticky=tk.W, padx=3)
        ttk.Entry(ed, textvariable=self.var_title, width=22).grid(row=0, column=1, sticky=tk.EW, padx=3)
        ttk.Label(ed, text="Ширина мм:").grid(row=0, column=2, sticky=tk.W, padx=3)
        ttk.Entry(ed, textvariable=self.var_w, width=8).grid(row=0, column=3, sticky=tk.W, padx=3)
        ttk.Label(ed, text="Выравн.:").grid(row=0, column=4, sticky=tk.W, padx=3)
        ttk.Combobox(ed, textvariable=self.var_align, values=("L", "C", "R"), state="readonly", width=5).grid(row=0, column=5, padx=3)

        ttk.Label(ed, text="Шаблон:").grid(row=1, column=0, sticky=tk.W, padx=3, pady=(6, 0))
        ttk.Entry(ed, textvariable=self.var_tpl, width=45).grid(row=1, column=1, columnspan=3, sticky=tk.EW, padx=3, pady=(6, 0))
        ttk.Button(ed, text="… $Переменные", command=self._open_var_dlg).grid(row=1, column=4, padx=3, pady=(6, 0))
        ttk.Button(ed, text="Применить к колонке", command=self._apply_selected).grid(row=1, column=5, padx=3, pady=(6, 0))
        ed.columnconfigure(1, weight=1)

        foot = ttk.Frame(self, padding=(8, 6))
        foot.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(foot, text="Отмена", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(foot, text="💾 Сохранить колонки", command=self._save_all).pack(side=tk.RIGHT)
        self._refresh_tree(0 if self.cols else None)

    def _cur_idx(self) -> Optional[int]:
        sel = self.tree.selection()
        return int(sel[0]) if sel else None

    def _refresh_tree(self, select_idx: Optional[int] = None):
        self.tree.delete(*self.tree.get_children())
        for idx, col in enumerate(self.cols):
            self.tree.insert("", tk.END, iid=str(idx), values=(
                col.get("title", ""), col.get("width_mm", 20), col.get("align", "L"), col.get("template", "")
            ))
        if select_idx is not None and 0 <= select_idx < len(self.cols):
            self.tree.selection_set(str(select_idx))
            self._load_selected()

    def _load_selected(self):
        idx = self._cur_idx()
        if idx is None or not (0 <= idx < len(self.cols)):
            return
        col = self.cols[idx]
        self.var_title.set(col.get("title", ""))
        self.var_w.set(str(col.get("width_mm", 20)))
        self.var_align.set(col.get("align", "L"))
        self.var_tpl.set(col.get("template", ""))

    def _apply_selected(self):
        idx = self._cur_idx()
        if idx is None or not (0 <= idx < len(self.cols)):
            return
        self.cols[idx] = {
            "title": self.var_title.get().strip() or "Колонка",
            "width_mm": max(6.0, pfe._to_float(self.var_w.get(), 20.0)),
            "align": self.var_align.get() or "L",
            "template": self.var_tpl.get(),
        }
        self._refresh_tree(idx)

    def _open_var_dlg(self):
        TextVariableEditorDialog(self, self.var_tpl.get(), lambda val: (self.var_tpl.set(val), self._apply_selected()))

    def _add_col(self):
        self.cols.append({"title": "Новая колонка", "width_mm": 25.0, "align": "L", "template": "$ColName"})
        self._refresh_tree(len(self.cols) - 1)

    def _del_col(self):
        idx = self._cur_idx()
        if idx is not None and 0 <= idx < len(self.cols):
            self.cols.pop(idx)
            self._refresh_tree(min(idx, len(self.cols) - 1) if self.cols else None)

    def _move(self, delta: int):
        idx = self._cur_idx()
        if idx is None:
            return
        ni = idx + delta
        if 0 <= ni < len(self.cols):
            self.cols[idx], self.cols[ni] = self.cols[ni], self.cols[idx]
            self._refresh_tree(ni)

    def _reset_default(self):
        self.cols = copy.deepcopy(pfe.DEFAULT_TABLE_COLUMNS.get(self.source_code) or [])
        self._refresh_tree(0 if self.cols else None)

    def _save_all(self):
        self._apply_selected()
        self.on_apply(self.cols)
        self.destroy()


# ================== ДИАЛОГ МАТРИЦЫ ВИДИМОСТИ ФОРМ ПО ПОЛЬЗОВАТЕЛЯМ ==================
class FormVisibilityMatrixDialog(tk.Toplevel):
    def __init__(self, parent: tk.Misc, forms: list[dict], usernames: list[str], on_saved: Callable[[], None]):
        super().__init__(parent)
        self.forms = forms
        self.usernames = usernames
        self.on_saved = on_saved
        self.title("Доступность (видимость) печатных форм по пользователям")
        self.geometry("920x460")
        self.transient(parent)
        self.grab_set()

        ttk.Label(
            self,
            text="Отметьте галочками, какие печатные формы видны каждому пользователю в разделе «Печать».\n"
                 "(Администратор всегда видит все формы; галочка «Все» открывает форму всем пользователям.)",
            padding=(10, 8),
            font=("Segoe UI", 9),
        ).pack(side=tk.TOP, anchor=tk.W)

        canvas = tk.Canvas(self, highlightthickness=0)
        sb_y = ttk.Scrollbar(self, orient=tk.VERTICAL, command=canvas.yview)
        sb_x = ttk.Scrollbar(self, orient=tk.HORIZONTAL, command=canvas.xview)
        inner = ttk.Frame(canvas, padding=8)
        inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)

        canvas.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8)
        sb_y.place(relx=1.0, rely=0.14, relheight=0.72, anchor="ne")
        sb_x.pack(side=tk.TOP, fill=tk.X, padx=8)

        ttk.Label(inner, text="Печатная форма", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky=tk.W, padx=(2, 10), pady=4)
        ttk.Label(inner, text="Все (*)", font=("Segoe UI", 9, "bold")).grid(row=0, column=1, padx=6, pady=4)
        for ci, uname in enumerate(self.usernames, start=2):
            ttk.Label(inner, text=uname, font=("Segoe UI", 8, "bold"), wraplength=90, justify=tk.CENTER).grid(row=0, column=ci, padx=6, pady=4)

        self._vars: dict[str, tuple[tk.BooleanVar, dict[str, tk.BooleanVar]]] = {}
        for ri, f in enumerate(self.forms, start=1):
            fid = f["id"]
            allowed = f.get("allowed_users") or ["*"]
            is_all = ("*" in allowed) or (not allowed)
            v_all = tk.BooleanVar(value=is_all)
            u_map: dict[str, tk.BooleanVar] = {}

            ttk.Label(inner, text=f"{f.get('name', fid)}  [{f.get('category', '')}]").grid(row=ri, column=0, sticky=tk.W, padx=(2, 10), pady=3)

            def _toggle_all(va=v_all, um=u_map):
                if va.get():
                    for uv in um.values():
                        uv.set(True)

            ttk.Checkbutton(inner, variable=v_all, command=_toggle_all).grid(row=ri, column=1, padx=6)
            for ci, uname in enumerate(self.usernames, start=2):
                uv = tk.BooleanVar(value=True if is_all else any(x.lower() == uname.lower() for x in allowed))
                u_map[uname] = uv

                def _on_user_chk(va=v_all, um=u_map):
                    if not all(x.get() for x in um.values()):
                        va.set(False)

                ttk.Checkbutton(inner, variable=uv, command=_on_user_chk).grid(row=ri, column=ci, padx=6)

            self._vars[fid] = (v_all, u_map)

        foot = ttk.Frame(self, padding=10)
        foot.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(foot, text="Отмена", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(foot, text="💾 Сохранить права доступа", command=self._save).pack(side=tk.RIGHT)

    def _save(self):
        for f in self.forms:
            v_all, u_map = self._vars[f["id"]]
            if v_all.get():
                f["allowed_users"] = ["*"]
            else:
                chosen = [u for u, v in u_map.items() if v.get()]
                f["allowed_users"] = chosen if chosen else ["Админ"]
            pfe.save_print_form(f)
        self.on_saved()
        self.destroy()


# ================== ПАНЕЛЬ ПРЕДПРОСМОТРА PDF С ИНТЕРАКТИВНЫМ ВЫДЕЛЕНИЕМ И DRAG-AND-DROP ==================
class PdfPreviewPane(ttk.Frame):
    """
    Панель предпросмотра PDF.
    В режиме `interactive=True` (в Редакторе) поддерживает:
      • подсветку при наведении мыши на любой элемент;
      • клик по элементу для выделения;
      • перетаскивание мышью (с плавной рамкой и привязкой к сетке 0.5 / 1 / 2 мм);
      • изменение ширины и высоты за угловой маркер (нижний правый угол);
      • двойной клик по надписи для открытия «Редактора текста».
    """

    HANDLE_SIZE_PX = 9

    def __init__(
        self,
        parent: tk.Misc,
        interactive: bool = False,
        on_select_elem: Optional[Callable[[int], None]] = None,
        on_move_elem: Optional[Callable[[int, float, float], None]] = None,
        on_resize_elem: Optional[Callable[[int, float, float], None]] = None,
        on_double_click_elem: Optional[Callable[[int], None]] = None,
    ):
        super().__init__(parent)
        self.interactive = bool(interactive)
        self.on_select_elem = on_select_elem
        self.on_move_elem = on_move_elem
        self.on_resize_elem = on_resize_elem
        self.on_double_click_elem = on_double_click_elem

        self._pdf_path: Optional[str] = None
        self._page_count = 0
        self._cur_page = 0
        self._tk_img = None
        self._empty_message = ""

        # Координатная привязка отрисованного листа (для интерактивного выделения/перетаскивания)
        self._layout_boxes: list[dict[str, Any]] = []
        self._selected_elem_idx: Optional[int] = None
        self._hover_elem_idx: Optional[int] = None
        self._img_ox = 12.0
        self._img_oy = 12.0
        self._px_per_mm = 1.0
        self._drag_state: Optional[dict[str, Any]] = None
        self._resize_job = None

        bar = ttk.Frame(self, padding=(4, 3))
        bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(bar, text="◀", width=3, command=lambda: self._step_page(-1)).pack(side=tk.LEFT)
        self.lbl_page = ttk.Label(bar, text="Стр. 0 / 0", width=11, anchor=tk.CENTER, font=("Segoe UI", 9, "bold"))
        self.lbl_page.pack(side=tk.LEFT, padx=3)
        ttk.Button(bar, text="▶", width=3, command=lambda: self._step_page(1)).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(bar, text="Масштаб:").pack(side=tk.LEFT)
        self.var_zoom = tk.StringVar(value="По ширине")
        cmb_z = ttk.Combobox(bar, textvariable=self.var_zoom, values=("По ширине", "75%", "100%", "125%", "150%"), state="readonly", width=10)
        cmb_z.pack(side=tk.LEFT, padx=(3, 8))
        cmb_z.bind("<<ComboboxSelected>>", lambda _e: self._render_current_page())

        self.var_mouse_edit = tk.BooleanVar(value=self.interactive)
        self.var_grid_step = tk.StringVar(value="1 мм")
        if self.interactive:
            ttk.Checkbutton(bar, text="🖱 Перемещение мышью", variable=self.var_mouse_edit, command=self._redraw_overlays).pack(side=tk.LEFT, padx=(0, 6))
            ttk.Label(bar, text="Шаг:").pack(side=tk.LEFT)
            ttk.Combobox(bar, textvariable=self.var_grid_step, values=("0.5 мм", "1 мм", "2 мм"), state="readonly", width=7).pack(side=tk.LEFT, padx=(2, 8))

        ttk.Button(bar, text="💾 PDF", command=self._save_pdf_copy).pack(side=tk.RIGHT, padx=(3, 0))
        ttk.Button(bar, text="🖨 Печать", command=self._print_pdf).pack(side=tk.RIGHT, padx=3)

        self.lbl_coord = ttk.Label(bar, text="", foreground="#1d4ed8", font=("Segoe UI", 8, "bold"))
        self.lbl_coord.pack(side=tk.RIGHT, padx=8)

        body = ttk.Frame(self)
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.canvas = tk.Canvas(body, bg="#64748b", highlightthickness=0)
        sb_y = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.canvas.yview)
        sb_x = ttk.Scrollbar(body, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)

        self.canvas.bind("<Configure>", lambda _e: self._on_canvas_resize())
        self.canvas.bind("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))

        if self.interactive:
            self.canvas.bind("<Motion>", self._on_mouse_move)
            self.canvas.bind("<ButtonPress-1>", self._on_mouse_down)
            self.canvas.bind("<B1-Motion>", self._on_mouse_drag)
            self.canvas.bind("<ButtonRelease-1>", self._on_mouse_up)
            self.canvas.bind("<Double-Button-1>", self._on_double_click)

    def _grid_step_mm(self) -> float:
        s = self.var_grid_step.get().replace("мм", "").strip()
        return pfe._to_float(s, 1.0)

    def show_empty(self, message: str):
        self._pdf_path = None
        self._page_count = 0
        self._layout_boxes = []
        self._empty_message = message
        self.lbl_page.configure(text="Стр. 0 / 0")
        self.lbl_coord.configure(text="")
        self.canvas.delete("all")
        cw = max(360, self.canvas.winfo_width())
        self.canvas.create_text(
            cw // 2, 140, fill="#ffffff", font=("Segoe UI", 11, "bold"),
            justify=tk.CENTER, width=cw - 60, text=message,
        )

    def load_pdf(self, pdf_path: str, page_count: int, layout_boxes: Optional[list[dict[str, Any]]] = None):
        self._pdf_path = pdf_path
        self._empty_message = ""
        self._page_count = max(1, int(page_count))
        self._cur_page = min(self._cur_page, self._page_count - 1)
        self._layout_boxes = list(layout_boxes or [])
        self._render_current_page()

    def set_selected_elem(self, elem_idx: Optional[int], switch_page: bool = False):
        self._selected_elem_idx = elem_idx
        if switch_page and elem_idx is not None:
            box = next((b for b in self._layout_boxes if b["elem_idx"] == elem_idx), None)
            if box is not None and box["page"] != self._cur_page and 0 <= box["page"] < self._page_count:
                self._cur_page = box["page"]
                self._render_current_page()
                return
        self._redraw_overlays()

    def _on_canvas_resize(self):
        if self._empty_message:
            self.show_empty(self._empty_message)
            return
        if self.var_zoom.get() == "По ширине" and self._pdf_path:
            if self._resize_job:
                self.after_cancel(self._resize_job)
            self._resize_job = self.after(120, self._render_current_page)

    def _step_page(self, delta: int):
        if not self._pdf_path or self._page_count <= 0:
            return
        np_ = max(0, min(self._page_count - 1, self._cur_page + delta))
        if np_ != self._cur_page:
            self._cur_page = np_
            self._render_current_page()

    def _render_current_page(self):
        self.canvas.delete("all")
        if not self._pdf_path or not os.path.isfile(self._pdf_path):
            if self._empty_message:
                self.show_empty(self._empty_message)
            else:
                self.lbl_page.configure(text="Стр. 0 / 0")
            return
        self.lbl_page.configure(text=f"Стр. {self._cur_page + 1} / {self._page_count}")

        z_str = self.var_zoom.get()
        cw = max(320, self.canvas.winfo_width() - 24)
        pil_img = None
        page_w_mm = 210.0

        if HAS_FITZ and HAS_PIL:
            try:
                doc = fitz.open(self._pdf_path)
                page = doc.load_page(self._cur_page)
                page_w_mm = page.rect.width * 25.4 / 72.0
                scale = max(0.5, min(3.0, cw / max(1.0, page.rect.width))) if z_str == "По ширине" else float(z_str.rstrip("%")) / 100.0 * 1.35
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                pil_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                doc.close()
            except Exception as e:
                self.canvas.create_text(220, 120, text=f"Ошибка предпросмотра: {e}", fill="#ffffff")
                return
        elif HAS_PDFIUM and HAS_PIL:
            try:
                doc = pypdfium2.PdfDocument(self._pdf_path)
                page = doc[self._cur_page]
                pw, _ph = page.get_size()
                page_w_mm = pw * 25.4 / 72.0
                scale = max(0.5, min(3.0, cw / max(1.0, pw))) if z_str == "По ширине" else float(z_str.rstrip("%")) / 100.0 * 1.35
                pil_img = page.render(scale=scale).to_pil()
                doc.close()
            except Exception as e:
                self.canvas.create_text(220, 120, text=f"Ошибка предпросмотра: {e}", fill="#ffffff")
                return
        else:
            self.canvas.create_text(
                240, 120, fill="#ffffff", font=("Segoe UI", 10, "bold"),
                text=f"PDF сформирован:\n{self._pdf_path}\n(Для встроенного просмотра установите PyMuPDF и Pillow)",
            )
            return

        if pil_img is not None:
            self._tk_img = ImageTk.PhotoImage(pil_img)
            self._img_ox = float(max(12, (self.canvas.winfo_width() - pil_img.width) // 2))
            self._img_oy = 12.0
            self._px_per_mm = pil_img.width / max(1.0, page_w_mm)
            self.canvas.create_image(self._img_ox, self._img_oy, anchor="nw", image=self._tk_img, tags=("pdf_bg",))
            self.canvas.configure(scrollregion=(0, 0, max(pil_img.width + 24, self.canvas.winfo_width()), pil_img.height + 24))
            self._redraw_overlays()

    def _box_to_canvas_rect(self, box: dict[str, Any]) -> tuple[float, float, float, float]:
        x0 = self._img_ox + box["x_mm"] * self._px_per_mm
        y0 = self._img_oy + box["y_mm"] * self._px_per_mm
        x1 = x0 + box["w_mm"] * self._px_per_mm
        y1 = y0 + box["h_mm"] * self._px_per_mm
        return x0, y0, x1, y1

    def _page_boxes(self) -> list[dict[str, Any]]:
        return [b for b in self._layout_boxes if b["page"] == self._cur_page]

    def _hit_test(self, cx: float, cy: float) -> tuple[Optional[dict[str, Any]], str]:
        """Возвращает (box, mode), где mode = 'resize' | 'move' | ''."""
        pboxes = self._page_boxes()
        # 1. Сначала проверяем маркер ресайза уже выделенного элемента
        if self._selected_elem_idx is not None:
            for b in pboxes:
                if b["elem_idx"] == self._selected_elem_idx and b.get("resizable"):
                    x0, y0, x1, y1 = self._box_to_canvas_rect(b)
                    hs = self.HANDLE_SIZE_PX + 3
                    if (x1 - hs <= cx <= x1 + 4) and (y1 - hs <= cy <= y1 + 4):
                        return b, "resize"

        # 2. Иначе ищем самый компактный (наименьшей площади) элемент под курсором
        hits = []
        for b in pboxes:
            x0, y0, x1, y1 = self._box_to_canvas_rect(b)
            if (x0 - 2 <= cx <= x1 + 2) and (y0 - 2 <= cy <= y1 + 2):
                hits.append(((x1 - x0) * (y1 - y0), b))
        if hits:
            hits.sort(key=lambda t: t[0])
            return hits[0][1], "move"
        return None, ""

    def _redraw_overlays(self):
        self.canvas.delete("overlay")
        if not self.interactive or not self.var_mouse_edit.get() or not self._pdf_path:
            self.lbl_coord.configure(text="")
            return

        pboxes = self._page_boxes()
        # Подсветка при наведении
        if self._hover_elem_idx is not None and self._hover_elem_idx != self._selected_elem_idx:
            for b in pboxes:
                if b["elem_idx"] == self._hover_elem_idx:
                    x0, y0, x1, y1 = self._box_to_canvas_rect(b)
                    self.canvas.create_rectangle(
                        x0, y0, x1, y1, outline="#60a5fa", width=1.5, dash=(3, 2), tags=("overlay",)
                    )

        # Выделенный элемент (все его экземпляры на странице; первый получает маркер ресайза)
        if self._selected_elem_idx is not None:
            sel_boxes = [b for b in pboxes if b["elem_idx"] == self._selected_elem_idx]
            for bi, b in enumerate(sel_boxes):
                x0, y0, x1, y1 = self._box_to_canvas_rect(b)
                self.canvas.create_rectangle(
                    x0, y0, x1, y1,
                    outline="#2563eb", width=2.0, dash=(5, 3) if bi > 0 else (),
                    tags=("overlay", f"sel_rect_{bi}"),
                )
                if bi == 0:
                    if b.get("resizable"):
                        hs = self.HANDLE_SIZE_PX
                        self.canvas.create_rectangle(
                            x1 - hs, y1 - hs, x1 + 2, y1 + 2,
                            fill="#2563eb", outline="#ffffff", width=1.2,
                            tags=("overlay", "sel_handle"),
                        )
                    lbl_t = f"№{b['elem_idx'] + 1} {pfe.ELEMENT_TYPE_LABELS.get(b['etype'], b['etype'])}"
                    self.canvas.create_rectangle(
                        x0, max(2, y0 - 15), x0 + max(72, len(lbl_t) * 6.5), max(16, y0 - 1),
                        fill="#2563eb", outline="", tags=("overlay", "sel_pill"),
                    )
                    self.canvas.create_text(
                        x0 + 4, max(9, y0 - 8), text=lbl_t, anchor="w",
                        fill="#ffffff", font=("Segoe UI", 8, "bold"), tags=("overlay", "sel_pill"),
                    )
                    self.lbl_coord.configure(
                        text=f"№{b['elem_idx'] + 1}: x={b['x_mm']:.1f}  y={b['y_mm']:.1f}  ({b['w_mm']:.1f}×{b['h_mm']:.1f} мм)"
                    )

    def _on_mouse_move(self, event):
        if not self.var_mouse_edit.get() or self._drag_state is not None:
            return
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        box, mode = self._hit_test(cx, cy)
        new_hover = box["elem_idx"] if box else None
        if mode == "resize":
            self.canvas.configure(cursor="size_nw_se" if sys.platform == "win32" else "bottom_right_corner")
        elif mode == "move":
            self.canvas.configure(cursor="fleur")
        else:
            self.canvas.configure(cursor="")
        if new_hover != self._hover_elem_idx:
            self._hover_elem_idx = new_hover
            self._redraw_overlays()

    def _on_mouse_down(self, event):
        if not self.var_mouse_edit.get():
            return
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        box, mode = self._hit_test(cx, cy)
        if not box:
            self._drag_state = None
            return
        self._selected_elem_idx = box["elem_idx"]
        if self.on_select_elem:
            self.on_select_elem(box["elem_idx"])
        self._redraw_overlays()

        x0, y0, x1, y1 = self._box_to_canvas_rect(box)
        self._drag_state = {
            "mode": mode,
            "box": box,
            "start_cx": cx,
            "start_cy": cy,
            "orig_rect": (x0, y0, x1, y1),
            "moved": False,
        }

    def _on_mouse_drag(self, event):
        if not self._drag_state:
            return
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        dx_px = cx - self._drag_state["start_cx"]
        dy_px = cy - self._drag_state["start_cy"]
        if abs(dx_px) > 2 or abs(dy_px) > 2:
            self._drag_state["moved"] = True

        x0, y0, x1, y1 = self._drag_state["orig_rect"]
        step = self._grid_step_mm()
        dx_mm = _snap_mm(dx_px / max(0.1, self._px_per_mm), step)
        dy_mm = _snap_mm(dy_px / max(0.1, self._px_per_mm), step)

        self.canvas.delete("drag_ghost")
        if self._drag_state["mode"] == "move":
            gx0 = x0 + dx_mm * self._px_per_mm
            gy0 = y0 + dy_mm * self._px_per_mm
            gx1 = x1 + dx_mm * self._px_per_mm
            gy1 = y1 + dy_mm * self._px_per_mm
            self.canvas.create_rectangle(gx0, gy0, gx1, gy1, outline="#dc2626", width=2.2, dash=(4, 2), tags=("drag_ghost",))
            self.lbl_coord.configure(text=f"Сдвиг: Δx={dx_mm:+.1f} мм, Δy={dy_mm:+.1f} мм")
        elif self._drag_state["mode"] == "resize":
            box = self._drag_state["box"]
            nw_mm = max(5.0, _snap_mm(box["w_mm"] + dx_mm, step))
            nh_mm = max(3.0, _snap_mm(box["h_mm"] + dy_mm, step))
            gx1 = x0 + nw_mm * self._px_per_mm
            gy1 = y0 + nh_mm * self._px_per_mm
            self.canvas.create_rectangle(x0, y0, gx1, gy1, outline="#dc2626", width=2.2, dash=(4, 2), tags=("drag_ghost",))
            self.lbl_coord.configure(text=f"Новый размер: {nw_mm:.1f} × {nh_mm:.1f} мм")

    def _on_mouse_up(self, event):
        if not self._drag_state:
            return
        st = self._drag_state
        self._drag_state = None
        self.canvas.delete("drag_ghost")
        if not st["moved"]:
            return

        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        step = self._grid_step_mm()
        dx_mm = _snap_mm((cx - st["start_cx"]) / max(0.1, self._px_per_mm), step)
        dy_mm = _snap_mm((cy - st["start_cy"]) / max(0.1, self._px_per_mm), step)
        box = st["box"]

        if st["mode"] == "move" and (abs(dx_mm) >= 0.1 or abs(dy_mm) >= 0.1):
            if self.on_move_elem:
                self.on_move_elem(box["elem_idx"], dx_mm, dy_mm)
        elif st["mode"] == "resize":
            nw_mm = max(5.0, _snap_mm(box["w_mm"] + dx_mm, step))
            nh_mm = max(3.0, _snap_mm(box["h_mm"] + dy_mm, step))
            if self.on_resize_elem:
                self.on_resize_elem(box["elem_idx"], nw_mm, nh_mm)

    def _on_double_click(self, event):
        if not self.var_mouse_edit.get():
            return
        cx, cy = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        box, _mode = self._hit_test(cx, cy)
        if box and self.on_double_click_elem:
            self.on_double_click_elem(box["elem_idx"])

    def _save_pdf_copy(self):
        if not self._pdf_path or not os.path.isfile(self._pdf_path):
            messagebox.showinfo("Сохранить PDF", "Сначала выберите заказ и сформируйте предпросмотр.", parent=self)
            return
        dst = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile="print_form.pdf", filetypes=[("PDF", "*.pdf")], parent=self)
        if dst:
            shutil.copyfile(self._pdf_path, dst)
            messagebox.showinfo("Сохранено", f"PDF сохранён:\n{dst}", parent=self)

    def _print_pdf(self):
        if not self._pdf_path or not os.path.isfile(self._pdf_path):
            messagebox.showinfo("Печать", "Сначала выберите заказ и сформируйте предпросмотр.", parent=self)
            return
        if sys.platform == "win32":
            try:
                os.startfile(self._pdf_path, "print")
            except Exception:
                os.startfile(self._pdf_path)
        else:
            messagebox.showinfo("Печать", f"PDF готов к печати:\n{self._pdf_path}", parent=self)


# ================== РЕДАКТОР ПЕЧАТНОЙ ФОРМЫ ==================
class PrintFormEditorFrame(ttk.Frame):
    def __init__(
        self,
        parent: tk.Misc,
        usernames: list[str],
        context_provider: Callable[[], dict[str, Any]],
        on_form_saved: Callable[[dict[str, Any]], None],
    ):
        super().__init__(parent)
        self.usernames = usernames
        self.context_provider = context_provider
        self.on_form_saved = on_form_saved

        self.form: dict[str, Any] = pfe.make_blank_form()
        self._clipboard_elem: Optional[dict[str, Any]] = None
        self._undo_stack: list[list[dict[str, Any]]] = []
        self._prop_widgets_frame: Optional[ttk.Frame] = None
        self._syncing_selection = False
        self._tmp_pdf = Path(tempfile.gettempdir()) / f"erp_pf_editor_{uuid.uuid4().hex[:8]}.pdf"

        self._build_ui()

    def _push_undo(self):
        self._undo_stack.append(copy.deepcopy(self.form.get("elements") or []))
        if len(self._undo_stack) > 40:
            self._undo_stack.pop(0)

    def undo(self):
        if not self._undo_stack:
            return
        cur_idx = self._selected_elem_idx()
        self.form["elements"] = self._undo_stack.pop()
        elems = self.form["elements"]
        sel_i = min(cur_idx, len(elems) - 1) if (cur_idx is not None and elems) else (0 if elems else None)
        self._refresh_elements_tree(sel_i)
        self.refresh_preview()

    def _build_ui(self):
        top = ttk.Frame(self, padding=(8, 6))
        top.pack(side=tk.TOP, fill=tk.X)

        self.lbl_editing = ttk.Label(top, text="Форма не выбрана", font=("Segoe UI", 10, "bold"), foreground="#1d4ed8")
        self.lbl_editing.pack(side=tk.LEFT)

        ttk.Button(top, text="🔄 Обновить предпросмотр", command=self.refresh_preview).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(top, text="📋 Сохранить как новую", command=self._save_as_copy).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="💾 Сохранить форму", command=self._save_current).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="↩ Отменить (Ctrl+Z)", command=self.undo).pack(side=tk.RIGHT, padx=(4, 12))

        self.nb = ttk.Notebook(self)
        self.nb.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=6, pady=(0, 6))

        self.tab_general = ttk.Frame(self.nb, padding=12)
        self.nb.add(self.tab_general, text="  Общие  ")
        self._build_general_tab()

        self.tab_editor = ttk.Frame(self.nb, padding=4)
        self.nb.add(self.tab_editor, text="  Редактор  ")
        self._build_editor_tab()

    def _build_general_tab(self):
        f = self.tab_general
        left = ttk.Frame(f)
        left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 12))

        self.v_name = tk.StringVar()
        self.v_code = tk.StringVar()
        self.v_cat = tk.StringVar()
        self.v_desc = tk.StringVar()

        r0 = ttk.Frame(left)
        r0.pack(fill=tk.X, pady=3)
        ttk.Label(r0, text="Наименование:", width=16).pack(side=tk.LEFT)
        ttk.Entry(r0, textvariable=self.v_name, width=38).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Label(r0, text="Фильтр/код:").pack(side=tk.LEFT)
        ttk.Entry(r0, textvariable=self.v_code, width=12).pack(side=tk.LEFT, padx=(4, 0))

        r1 = ttk.Frame(left)
        r1.pack(fill=tk.X, pady=3)
        ttk.Label(r1, text="Категория:", width=16).pack(side=tk.LEFT)
        ttk.Combobox(
            r1, textvariable=self.v_cat, width=26,
            values=("Заказы и КП", "Профиль ПВХ", "Стеклопакеты", "Комплектующие", "Пользовательские"),
        ).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(r1, text="Описание:").pack(side=tk.LEFT)
        ttk.Entry(r1, textvariable=self.v_desc).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 0))

        pg_box = ttk.LabelFrame(left, text="Параметры листа и полей (мм)", padding=8)
        pg_box.pack(fill=tk.X, pady=8)

        self.pg_vars: dict[str, tk.StringVar] = {}
        for key, lbl, rr, cc in [
            ("width_mm", "Ширина листа, мм:", 0, 0), ("margin_left", "Левое поле, мм:", 0, 2),
            ("height_mm", "Высота листа, мм:", 1, 0), ("margin_right", "Правое поле, мм:", 1, 2),
            ("rows", "Строк:", 2, 0), ("margin_top", "Верхнее поле, мм:", 2, 2),
            ("cols", "Столбцов:", 3, 0), ("margin_bottom", "Нижнее поле, мм:", 3, 2),
        ]:
            v = tk.StringVar()
            self.pg_vars[key] = v
            ttk.Label(pg_box, text=lbl).grid(row=rr, column=cc, sticky=tk.E, padx=(6, 4), pady=3)
            ttk.Entry(pg_box, textvariable=v, width=10).grid(row=rr, column=cc + 1, sticky=tk.W, padx=(0, 16), pady=3)

        chk_box = ttk.LabelFrame(left, text="Настройки печати", padding=8)
        chk_box.pack(fill=tk.X, pady=4)
        self.pg_bools: dict[str, tk.BooleanVar] = {}
        for key, lbl in (
            ("landscape", "Альбомная ориентация страницы (иначе портретная)"),
            ("use_printer_orient", "Ориентация страницы на основе установок принтера"),
            ("left_to_right", "Направление построения документа слева направо"),
            ("show_page_numbers", "Разрешать печатать нумерацию страниц"),
            ("set_printer_paper", "При печати на принтер установить размер бумаги из печатной формы"),
            ("reverse_order", "Обратный порядок печати страниц"),
        ):
            bv = tk.BooleanVar()
            self.pg_bools[key] = bv
            ttk.Checkbutton(chk_box, text=lbl, variable=bv).pack(anchor=tk.W, pady=1)

        pr_row = ttk.Frame(chk_box)
        pr_row.pack(fill=tk.X, pady=(6, 0))
        self.v_tray = tk.StringVar(value="0")
        self.v_duplex = tk.StringVar(value="Нет")
        self.v_quality = tk.StringVar(value="Нет")
        ttk.Label(pr_row, text="Лоток:").pack(side=tk.LEFT)
        ttk.Entry(pr_row, textvariable=self.v_tray, width=6).pack(side=tk.LEFT, padx=(4, 14))
        ttk.Label(pr_row, text="Дуплекс:").pack(side=tk.LEFT)
        ttk.Combobox(pr_row, textvariable=self.v_duplex, values=("Нет", "По длинному краю", "По короткому краю"), state="readonly", width=18).pack(side=tk.LEFT, padx=(4, 14))
        ttk.Label(pr_row, text="Качество печати:").pack(side=tk.LEFT)
        ttk.Combobox(pr_row, textvariable=self.v_quality, values=("Нет", "Черновик", "Стандарт", "Высокое"), state="readonly", width=12).pack(side=tk.LEFT, padx=(4, 0))

        right = ttk.LabelFrame(f, text="Видимость формы по пользователям (раздел «Печать»)", padding=10)
        right.pack(side=tk.RIGHT, fill=tk.Y)

        self.v_allow_all = tk.BooleanVar(value=True)
        ttk.Checkbutton(right, text="Доступна ВСЕМ пользователям (*)", variable=self.v_allow_all, command=self._on_allow_all_toggle).pack(anchor=tk.W, pady=(0, 6))
        ttk.Separator(right, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=4)

        self.user_access_vars: dict[str, tk.BooleanVar] = {}
        for uname in self.usernames:
            uv = tk.BooleanVar(value=True)
            self.user_access_vars[uname] = uv
            ttk.Checkbutton(right, text=uname, variable=uv, command=self._on_single_user_toggle).pack(anchor=tk.W, pady=2)

    def _on_allow_all_toggle(self):
        if self.v_allow_all.get():
            for uv in self.user_access_vars.values():
                uv.set(True)

    def _on_single_user_toggle(self):
        if not all(uv.get() for uv in self.user_access_vars.values()):
            self.v_allow_all.set(False)

    def _build_editor_tab(self):
        paned = ttk.PanedWindow(self.tab_editor, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        left_split = ttk.PanedWindow(paned, orient=tk.VERTICAL)
        paned.add(left_split, weight=2)

        top_elems = ttk.Frame(left_split)
        left_split.add(top_elems, weight=3)

        tb = ttk.Frame(top_elems, padding=(2, 3))
        tb.pack(side=tk.TOP, fill=tk.X)

        self.var_add_type = tk.StringVar(value="Надпись")
        ttk.Combobox(tb, textvariable=self.var_add_type, values=[lbl for _, lbl in pfe.ELEMENT_TYPES], state="readonly", width=18).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(tb, text="➕ Добавить", command=self._add_element).pack(side=tk.LEFT, padx=2)
        ttk.Button(tb, text="📋", width=3, command=self._copy_element).pack(side=tk.LEFT, padx=2)
        ttk.Button(tb, text="📥", width=3, command=self._paste_element).pack(side=tk.LEFT, padx=2)
        ttk.Button(tb, text="⬆", width=3, command=lambda: self._move_element(-1)).pack(side=tk.LEFT, padx=2)
        ttk.Button(tb, text="⬇", width=3, command=lambda: self._move_element(1)).pack(side=tk.LEFT, padx=2)
        ttk.Button(tb, text="✖", width=3, command=self._delete_element).pack(side=tk.LEFT, padx=2)

        tree_wrap = ttk.Frame(top_elems)
        tree_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.tree_elems = ttk.Treeview(tree_wrap, columns=("num", "etype", "info"), show="headings", selectmode="browse")
        self.tree_elems.heading("num", text="№")
        self.tree_elems.heading("etype", text="Элемент")
        self.tree_elems.heading("info", text="Информация")
        self.tree_elems.column("num", width=34, anchor=tk.CENTER, stretch=False)
        self.tree_elems.column("etype", width=148, anchor=tk.W, stretch=False)
        self.tree_elems.column("info", width=220, anchor=tk.W, stretch=True)
        sb = ttk.Scrollbar(tree_wrap, orient=tk.VERTICAL, command=self.tree_elems.yview)
        self.tree_elems.configure(yscrollcommand=sb.set)
        self.tree_elems.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_elems.bind("<<TreeviewSelect>>", lambda _e: self._on_tree_select())

        prop_outer = ttk.LabelFrame(left_split, text="Свойства элемента", padding=4)
        left_split.add(prop_outer, weight=3)

        self.prop_canvas = tk.Canvas(prop_outer, highlightthickness=0)
        prop_sb = ttk.Scrollbar(prop_outer, orient=tk.VERTICAL, command=self.prop_canvas.yview)
        self._prop_widgets_frame = ttk.Frame(self.prop_canvas, padding=4)
        self._prop_widgets_frame.bind("<Configure>", lambda _e: self.prop_canvas.configure(scrollregion=self.prop_canvas.bbox("all")))
        self.prop_canvas.create_window((0, 0), window=self._prop_widgets_frame, anchor="nw")
        self.prop_canvas.configure(yscrollcommand=prop_sb.set)
        self.prop_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        prop_sb.pack(side=tk.RIGHT, fill=tk.Y)

        # Интерактивный предпросмотр с выделением и перемещением мышью!
        self.preview_pane = PdfPreviewPane(
            paned,
            interactive=True,
            on_select_elem=self._on_preview_select_elem,
            on_move_elem=self._on_preview_move_elem,
            on_resize_elem=self._on_preview_resize_elem,
            on_double_click_elem=self._on_preview_double_click_elem,
        )
        paned.add(self.preview_pane, weight=4)

    def _on_tree_select(self):
        if self._syncing_selection:
            return
        self._render_inspector()
        self.preview_pane.set_selected_elem(self._selected_elem_idx(), switch_page=True)

    def _on_preview_select_elem(self, elem_idx: int):
        elems = self.form.get("elements") or []
        if not (0 <= elem_idx < len(elems)):
            return
        self._syncing_selection = True
        try:
            self.tree_elems.selection_set(str(elem_idx))
            self.tree_elems.see(str(elem_idx))
            self._render_inspector()
        finally:
            self._syncing_selection = False

    def _on_preview_move_elem(self, elem_idx: int, dx_mm: float, dy_mm: float):
        elems = self.form.get("elements") or []
        if not (0 <= elem_idx < len(elems)):
            return
        self._push_undo()
        el = elems[elem_idx]
        new_x = max(0.0, round(pfe._to_float(el.get("x"), 0.0) + dx_mm, 1))
        new_y = round(pfe._to_float(el.get("y"), 0.0) + dy_mm, 1)
        if el.get("y_mode", "cur") == "abs":
            new_y = max(0.0, new_y)
        el["x"] = new_x
        el["y"] = new_y
        self._refresh_elements_tree(elem_idx)
        self.refresh_preview()

    def _on_preview_resize_elem(self, elem_idx: int, new_w_mm: float, new_h_mm: float):
        elems = self.form.get("elements") or []
        if not (0 <= elem_idx < len(elems)):
            return
        self._push_undo()
        el = elems[elem_idx]
        et = el.get("type", "")
        if et in ("label", "drawable", "image", "line"):
            el["width"] = round(max(5.0, new_w_mm), 1)
        if et in ("label", "drawable", "image"):
            el["height"] = round(max(3.0, new_h_mm), 1)
        self._refresh_elements_tree(elem_idx)
        self.refresh_preview()

    def _on_preview_double_click_elem(self, elem_idx: int):
        elems = self.form.get("elements") or []
        if not (0 <= elem_idx < len(elems)):
            return
        el = elems[elem_idx]
        if el.get("type") == "label":
            def _apply(new_s: str):
                self._push_undo()
                el["text"] = new_s
                self._refresh_elements_tree(elem_idx)
                self.refresh_preview()
            TextVariableEditorDialog(self, str(el.get("text", "")), _apply)
        elif el.get("type") == "table":
            def _apply_cols(new_cols: list[dict]):
                self._push_undo()
                el["columns"] = new_cols
                self._refresh_elements_tree(elem_idx)
                self.refresh_preview()
            TableColumnsDialog(self, el.get("source", "KON_FURN_INFILL"), el.get("columns") or [], _apply_cols)

    def load_form(self, form_def: dict[str, Any]):
        self.form = copy.deepcopy(form_def)
        self._undo_stack.clear()
        self.lbl_editing.configure(text=f"Редактирование: {self.form.get('name', '')}")

        self.v_name.set(self.form.get("name", ""))
        self.v_code.set(self.form.get("code", ""))
        self.v_cat.set(self.form.get("category", "Пользовательские"))
        self.v_desc.set(self.form.get("description", ""))

        pg = self.form.get("page") or {}
        for k, v in self.pg_vars.items():
            v.set(str(pg.get(k, "")))
        for k, bv in self.pg_bools.items():
            bv.set(bool(pg.get(k, False)))
        self.v_tray.set(str(pg.get("tray", 0)))
        self.v_duplex.set(str(pg.get("duplex", "Нет")))
        self.v_quality.set(str(pg.get("quality", "Нет")))

        allowed = self.form.get("allowed_users") or ["*"]
        is_all = ("*" in allowed) or (not allowed)
        self.v_allow_all.set(is_all)
        for uname, uv in self.user_access_vars.items():
            uv.set(True if is_all else any(x.lower() == uname.lower() for x in allowed))

        self._refresh_elements_tree(0 if self.form.get("elements") else None)
        self.refresh_preview()

    def _collect_general_into_form(self):
        self.form["name"] = self.v_name.get().strip() or "Без названия"
        self.form["code"] = self.v_code.get().strip()
        self.form["category"] = self.v_cat.get().strip() or "Пользовательские"
        self.form["description"] = self.v_desc.get().strip()

        pg = self.form.setdefault("page", {})
        for k, v in self.pg_vars.items():
            pg[k] = pfe._to_int(v.get(), 0) if k in ("rows", "cols") else pfe._to_float(v.get(), 0.0)
        for k, bv in self.pg_bools.items():
            pg[k] = bool(bv.get())
        pg["tray"] = pfe._to_int(self.v_tray.get(), 0)
        pg["duplex"] = self.v_duplex.get()
        pg["quality"] = self.v_quality.get()

        if self.v_allow_all.get():
            self.form["allowed_users"] = ["*"]
        else:
            chosen = [u for u, uv in self.user_access_vars.items() if uv.get()]
            self.form["allowed_users"] = chosen if chosen else ["Админ"]
        self.lbl_editing.configure(text=f"Редактирование: {self.form['name']}")

    def _selected_elem_idx(self) -> Optional[int]:
        sel = self.tree_elems.selection()
        return int(sel[0]) if sel else None

    def _refresh_elements_tree(self, select_idx: Optional[int] = None):
        self._syncing_selection = True
        try:
            self.tree_elems.delete(*self.tree_elems.get_children())
            elems = self.form.get("elements") or []
            indent = 0
            for idx, el in enumerate(elems):
                et = el.get("type", "")
                if et in ("cycle_end", "block_end", "block_next"):
                    indent = max(0, indent - 1)
                lbl = ("  " * indent) + pfe.ELEMENT_TYPE_LABELS.get(et, et)
                self.tree_elems.insert("", tk.END, iid=str(idx), values=(idx + 1, lbl, _summarize_element(el)))
                if et in ("cycle_start", "block_start", "block_next"):
                    indent += 1
            if select_idx is not None and 0 <= select_idx < len(elems):
                self.tree_elems.selection_set(str(select_idx))
                self.tree_elems.see(str(select_idx))
            self._render_inspector()
        finally:
            self._syncing_selection = False
        self.preview_pane.set_selected_elem(select_idx, switch_page=False)

    def _add_element(self):
        self._push_undo()
        lbl_sel = self.var_add_type.get()
        et = next((k for k, v in pfe.ELEMENT_TYPES if v == lbl_sel), "label")
        new_el = pfe.make_default_element(et)
        elems = self.form.setdefault("elements", [])
        idx = self._selected_elem_idx()
        ins_at = (idx + 1) if idx is not None else len(elems)
        elems.insert(ins_at, new_el)
        if et == "cycle_start":
            elems.insert(ins_at + 1, pfe.make_default_element("cycle_end"))
        elif et == "block_start":
            elems.insert(ins_at + 1, pfe.make_default_element("block_next"))
            elems.insert(ins_at + 2, pfe.make_default_element("block_end"))
        self._refresh_elements_tree(ins_at)
        self.refresh_preview()

    def _copy_element(self):
        idx = self._selected_elem_idx()
        elems = self.form.get("elements") or []
        if idx is not None and 0 <= idx < len(elems):
            self._clipboard_elem = copy.deepcopy(elems[idx])

    def _paste_element(self):
        if not self._clipboard_elem:
            return
        self._push_undo()
        elems = self.form.setdefault("elements", [])
        idx = self._selected_elem_idx()
        ins_at = (idx + 1) if idx is not None else len(elems)
        elems.insert(ins_at, copy.deepcopy(self._clipboard_elem))
        self._refresh_elements_tree(ins_at)
        self.refresh_preview()

    def _move_element(self, delta: int):
        idx = self._selected_elem_idx()
        elems = self.form.get("elements") or []
        if idx is None:
            return
        ni = idx + delta
        if 0 <= ni < len(elems):
            self._push_undo()
            elems[idx], elems[ni] = elems[ni], elems[idx]
            self._refresh_elements_tree(ni)
            self.refresh_preview()

    def _delete_element(self):
        idx = self._selected_elem_idx()
        elems = self.form.get("elements") or []
        if idx is not None and 0 <= idx < len(elems):
            self._push_undo()
            elems.pop(idx)
            self._refresh_elements_tree(min(idx, len(elems) - 1) if elems else None)
            self.refresh_preview()

    def _render_inspector(self):
        fr = self._prop_widgets_frame
        for w in fr.winfo_children():
            w.destroy()

        idx = self._selected_elem_idx()
        elems = self.form.get("elements") or []
        if idx is None or not (0 <= idx < len(elems)):
            ttk.Label(fr, text="Выберите элемент в списке или кликните по нему на предпросмотре.", foreground="#64748b").pack(anchor=tk.W, pady=6)
            return

        el = elems[idx]
        et = el.get("type", "")
        row_i = [0]

        def _commit_and_refresh():
            self.tree_elems.item(str(idx), values=(
                idx + 1,
                self.tree_elems.item(str(idx), "values")[1],
                _summarize_element(el),
            ))
            self.refresh_preview()

        def _add_sec(title: str):
            ttk.Label(fr, text=title, font=("Segoe UI", 8, "bold"), foreground="#991b1b").grid(
                row=row_i[0], column=0, columnspan=3, sticky=tk.W, pady=(6, 2)
            )
            row_i[0] += 1

        def _add_entry(label: str, key: str, is_num: bool = False, width: int = 24):
            ttk.Label(fr, text=label).grid(row=row_i[0], column=0, sticky=tk.W, padx=(2, 6), pady=2)
            var = tk.StringVar(value=str(el.get(key, "")))
            ent = ttk.Entry(fr, textvariable=var, width=width)
            ent.grid(row=row_i[0], column=1, sticky=tk.EW, pady=2)

            def _save(_e=None):
                new_v = pfe._to_float(var.get(), 0.0) if is_num else var.get()
                if el.get(key) != new_v:
                    self._push_undo()
                    el[key] = new_v
                    _commit_and_refresh()

            ent.bind("<FocusOut>", _save)
            ent.bind("<Return>", _save)
            row_i[0] += 1
            return var

        def _add_combo(label: str, key: str, pairs: list[tuple[str, str]]):
            ttk.Label(fr, text=label).grid(row=row_i[0], column=0, sticky=tk.W, padx=(2, 6), pady=2)
            code_to_lbl = dict(pairs)
            lbl_to_code = {v: k for k, v in pairs}
            cur_code = str(el.get(key, pairs[0][0]))
            var = tk.StringVar(value=code_to_lbl.get(cur_code, cur_code))
            cmb = ttk.Combobox(fr, textvariable=var, values=[v for _, v in pairs], state="readonly", width=26)
            cmb.grid(row=row_i[0], column=1, sticky=tk.EW, pady=2)

            def _on_sel(_e=None):
                self._push_undo()
                el[key] = lbl_to_code.get(var.get(), var.get())
                if et == "table" and key == "source":
                    el["columns"] = copy.deepcopy(pfe.DEFAULT_TABLE_COLUMNS.get(el[key], []))
                _commit_and_refresh()

            cmb.bind("<<ComboboxSelected>>", _on_sel)
            row_i[0] += 1

        def _add_check(label: str, key: str):
            var = tk.BooleanVar(value=bool(el.get(key, False)))

            def _on_chk():
                self._push_undo()
                el[key] = bool(var.get())
                _commit_and_refresh()

            ttk.Checkbutton(fr, text=label, variable=var, command=_on_chk).grid(
                row=row_i[0], column=0, columnspan=2, sticky=tk.W, padx=2, pady=1
            )
            row_i[0] += 1

        fr.columnconfigure(1, weight=1)

        if et == "cycle_start":
            _add_sec("Параметры цикла (начало)")
            _add_combo("Цикл:", "cycle", pfe.CYCLE_TYPES)
            _add_check("Организовать ячейки по горизонтали", "grid_h")
            _add_entry("Количество по ширине:", "grid_h_count", is_num=True, width=10)
            _add_entry("Ширина ячейки, мм:", "grid_h_width", is_num=True, width=10)
            _add_check("Организовать ячейки по вертикали", "grid_v")
            _add_entry("Количество по высоте:", "grid_v_count", is_num=True, width=10)
            _add_entry("Высота ячейки, мм:", "grid_v_height", is_num=True, width=10)

        elif et == "cycle_end":
            _add_sec("Параметры цикла (конец)")
            _add_combo("Цикл:", "cycle", pfe.CYCLE_TYPES)
            _add_check("Следующая итерация с новой страницы", "new_page_each")

        elif et == "set_font":
            _add_sec("Шрифт документа")
            _add_entry("Размер, pt:", "font_size", is_num=True, width=10)
            _add_check("Жирный", "bold")
            _add_check("Наклонный", "italic")

        elif et == "spacer":
            _add_sec("Отступ")
            _add_entry("Высота, мм:", "height", is_num=True, width=10)

        elif et in ("block_start", "block_next", "block_end", "page_break"):
            ttk.Label(fr, text=f"Служебный элемент: {pfe.ELEMENT_TYPE_LABELS.get(et, et)}").grid(row=0, column=0, sticky=tk.W, pady=6)

        else:
            _add_sec("Положение и размер (можно двигать мышью на листе)")
            _add_entry("x, мм:", "x", is_num=True, width=10)
            _add_entry("y, мм:", "y", is_num=True, width=10)
            if et in ("label", "line", "image", "drawable"):
                _add_entry("Ширина, мм:", "width", is_num=True, width=10)
            if et in ("label", "image", "drawable"):
                _add_entry("Высота, мм:", "height", is_num=True, width=10)
            _add_combo("Режим отсчёта X:", "x_mode", [("abs", "абсолютное значение"), ("cur", "текущая позиция")])
            _add_combo("Режим отсчёта Y:", "y_mode", [("cur", "текущая позиция"), ("abs", "абсолютное значение")])
            _add_check("Увеличить текущую позицию Y", "advance_y")
            _add_entry("Условие видимости:", "condition", is_num=False, width=22)

            if et == "label":
                _add_sec("Текст и шрифт надписи")
                v_txt = _add_entry("Значение надписи:", "text", is_num=False, width=24)

                def _open_txt_ed():
                    def _on_apply(new_s: str):
                        self._push_undo()
                        el["text"] = new_s
                        v_txt.set(new_s)
                        _commit_and_refresh()
                    TextVariableEditorDialog(self, str(el.get("text", "")), _on_apply)

                ttk.Button(fr, text="📝 Редактор текста ($Переменные)…", command=_open_txt_ed).grid(
                    row=row_i[0], column=0, columnspan=2, sticky=tk.EW, pady=3
                )
                row_i[0] += 1
                _add_combo("Выравнивание:", "align", [("L", "По левому краю"), ("C", "По центру"), ("R", "По правому краю")])
                _add_check("Использовать текущий шрифт", "use_current_font")
                _add_entry("Размер шрифта, pt:", "font_size", is_num=True, width=10)
                _add_check("Жирный", "bold")
                _add_check("Наклонный", "italic")
                _add_entry("Цвет (#RRGGBB):", "color", is_num=False, width=12)

            elif et == "line":
                _add_sec("Линия")
                _add_entry("Толщина, pt:", "line_width", is_num=True, width=10)
                _add_check("Пунктирная линия", "dashed")
                _add_entry("Цвет (#RRGGBB):", "color", is_num=False, width=12)

            elif et == "image":
                _add_sec("Файл изображения")
                v_p = _add_entry("Путь к файлу:", "path", is_num=False, width=24)

                def _pick_img():
                    p = filedialog.askopenfilename(filetypes=[("Изображения", "*.png;*.jpg;*.jpeg;*.bmp")], parent=self)
                    if p:
                        self._push_undo()
                        el["path"] = p
                        v_p.set(p)
                        _commit_and_refresh()

                ttk.Button(fr, text="📂 Выбрать картинку…", command=_pick_img).grid(row=row_i[0], column=0, columnspan=2, sticky=tk.EW, pady=3)
                row_i[0] += 1

            elif et == "drawable":
                _add_sec("Рисуемый объект (уменьшенный чертёж)")
                _add_combo("Переменная:", "var_name", pfe.DRAWABLE_VARS)
                _add_entry("Масштаб (0.3–1.0):", "scale", is_num=True, width=10)
                _add_check("Показывать размерные линии", "show_dims")
                _add_check("Размерные линии импостов", "show_impost_dims")
                _add_check("Показывать наименования СП", "show_names")
                _add_check("Показывать размеры СП", "show_sp_dims")
                _add_check("Показывать коды деталей", "show_part_codes")
                _add_entry("Шаблон штрих-кода:", "barcode_template", is_num=False, width=18)

            elif et == "table":
                _add_sec("Параметры таблицы")
                _add_combo("Источник таблицы:", "source", pfe.TABLE_SOURCES)
                _add_entry("Высота строки, мм:", "row_height", is_num=True, width=10)
                _add_entry("Шрифт таблицы, pt:", "font_size", is_num=True, width=10)
                _add_check("Отображать шапку таблицы", "show_header")

                def _edit_cols():
                    def _on_cols(new_cols: list[dict]):
                        self._push_undo()
                        el["columns"] = new_cols
                        _commit_and_refresh()
                    TableColumnsDialog(self, el.get("source", "KON_FURN_INFILL"), el.get("columns") or [], _on_cols)

                ttk.Button(fr, text="⚙ Редактировать колонки таблицы…", command=_edit_cols).grid(
                    row=row_i[0], column=0, columnspan=2, sticky=tk.EW, pady=4
                )
                row_i[0] += 1

    def refresh_preview(self):
        self._collect_general_into_form()
        ctx = self.context_provider()
        if ctx.get("is_empty"):
            self.preview_pane.show_empty(ctx.get("status_msg") or "Выберите заказ или заявку из LIST1 в верхней панели.")
            return
        try:
            boxes: list[dict[str, Any]] = []
            pages = pfe.render_form_to_pdf(self.form, ctx, str(self._tmp_pdf), layout_boxes_out=boxes)
            self.preview_pane.load_pdf(str(self._tmp_pdf), pages, layout_boxes=boxes)
            self.preview_pane.set_selected_elem(self._selected_elem_idx(), switch_page=False)
        except Exception as e:
            messagebox.showerror("Ошибка формирования предпросмотра", str(e), parent=self)

    def _save_current(self):
        self._collect_general_into_form()
        saved = pfe.save_print_form(self.form)
        self.form = saved
        self.on_form_saved(saved)
        self.refresh_preview()
        messagebox.showinfo("Сохранено", f"Печатная форма «{saved['name']}» сохранена.", parent=self)

    def _save_as_copy(self):
        self._collect_general_into_form()
        new_name = simpledialog.askstring(
            "Новая форма по образцу",
            "Введите наименование новой формы:",
            initialvalue=f"{self.form.get('name', 'Форма')} (копия)",
            parent=self,
        )
        if not new_name or not new_name.strip():
            return
        cloned = pfe.clone_form_as_new(self.form, new_name=new_name.strip())
        saved = pfe.save_print_form(cloned)
        self.load_form(saved)
        self.on_form_saved(saved)
        messagebox.showinfo("Создано", f"Создана новая форма «{saved['name']}».", parent=self)


# ================== ГЛАВНЫЙ ЭКРАН ТЕСТИРОВАНИЯ РАЗДЕЛА «ПЕЧАТЬ» ==================
class PrintSectionTestFrame(ttk.Frame):
    """Прототип раздела «Печать» (переименованное «Задания в цех») без демо-данных."""

    def __init__(self, parent: tk.Misc):
        super().__init__(parent)
        self.usernames = pfe.list_erp_usernames()
        self.forms_all = pfe.load_all_print_forms()
        self._tmp_print_pdf = Path(tempfile.gettempdir()) / f"erp_pf_print_{uuid.uuid4().hex[:8]}.pdf"

        self._list1_orders: list[dict[str, Any]] = []
        self._list1_zayavki: list[str] = []
        self._db_raskrois: list[str] = []
        self._selected_zaknums: list[str] = []
        self._db_err: str = ""
        self.current_context = pfe.make_empty_context(current_user=self.usernames[0] if self.usernames else "Админ")

        self._build_ui()
        self._reload_list1_catalog(auto_load_first=True)
        self._refresh_forms_registry()

    def _build_ui(self):
        top = tk.Frame(self, bg="#0f172a", padx=10, pady=6)
        top.pack(side=tk.TOP, fill=tk.X)

        tk.Label(top, text="🖨  ПЕЧАТЬ  (тестовый модуль v2.3)", font=("Segoe UI", 11, "bold"), fg="#ffffff", bg="#0f172a").pack(side=tk.LEFT, padx=(0, 16))

        tk.Label(top, text="Пользователь:", font=("Segoe UI", 9, "bold"), fg="#cbd5e1", bg="#0f172a").pack(side=tk.LEFT)
        self.var_user = tk.StringVar(value=self.usernames[0] if self.usernames else "Админ")
        cmb_u = ttk.Combobox(top, textvariable=self.var_user, values=self.usernames, state="readonly", width=22)
        cmb_u.pack(side=tk.LEFT, padx=(4, 6))
        cmb_u.bind("<<ComboboxSelected>>", lambda _e: self._on_user_changed())

        self.var_admin_all = tk.BooleanVar(value=False)
        tk.Checkbutton(
            top, text="Видеть все (Админ)", variable=self.var_admin_all,
            fg="#e2e8f0", bg="#0f172a", selectcolor="#1e293b", activebackground="#0f172a",
            command=self._refresh_forms_registry,
        ).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(top, text="👤 Матрица доступа", command=self._open_visibility_matrix).pack(side=tk.LEFT, padx=4)

        # Панель выбора заказов из LIST1 / Заявки / Раскроя (без демо-данных!)
        src_bar = ttk.Frame(self, padding=(10, 5))
        src_bar.pack(side=tk.TOP, fill=tk.X)

        self.var_src_mode = tk.StringVar(value="order")

        ttk.Radiobutton(src_bar, text="Заказ (LIST1):", variable=self.var_src_mode, value="order", command=self._reload_data_context).pack(side=tk.LEFT)
        self.var_zak = tk.StringVar(value="")
        self.cmb_zak = ttk.Combobox(src_bar, textvariable=self.var_zak, values=[], width=20)
        self.cmb_zak.pack(side=tk.LEFT, padx=(4, 4))
        self.cmb_zak.bind("<<ComboboxSelected>>", lambda _e: self._on_quick_zak_selected())
        self.cmb_zak.bind("<Return>", lambda _e: self._on_quick_zak_selected())

        ttk.Button(src_bar, text="📋 Выбрать из LIST1…", command=self._open_list1_picker).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Radiobutton(src_bar, text="Заявка № (LIST1):", variable=self.var_src_mode, value="zayavka", command=self._reload_data_context).pack(side=tk.LEFT)
        self.var_zay = tk.StringVar(value="")
        self.cmb_zay = ttk.Combobox(src_bar, textvariable=self.var_zay, values=[], width=11)
        self.cmb_zay.pack(side=tk.LEFT, padx=(4, 12))
        self.cmb_zay.bind("<<ComboboxSelected>>", lambda _e: (self.var_src_mode.set("zayavka"), self._reload_data_context()))

        ttk.Radiobutton(src_bar, text="Раскрой №:", variable=self.var_src_mode, value="raskroi", command=self._reload_data_context).pack(side=tk.LEFT)
        self.var_rask = tk.StringVar(value="")
        self.cmb_rask = ttk.Combobox(src_bar, textvariable=self.var_rask, values=[], width=11)
        self.cmb_rask.pack(side=tk.LEFT, padx=(4, 8))
        self.cmb_rask.bind("<<ComboboxSelected>>", lambda _e: (self.var_src_mode.set("raskroi"), self._reload_data_context()))

        ttk.Button(src_bar, text="🔄 Обновить LIST1", command=lambda: self._reload_list1_catalog(auto_load_first=False)).pack(side=tk.LEFT, padx=2)

        self.lbl_data_status = ttk.Label(src_bar, text="", foreground="#15803d", font=("Segoe UI", 9, "bold"))
        self.lbl_data_status.pack(side=tk.RIGHT)

        self.main_nb = ttk.Notebook(self)
        self.main_nb.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=6, pady=(2, 6))

        tab_print = ttk.Frame(self.main_nb, padding=4)
        self.main_nb.add(tab_print, text="  🖨 Печать (формы пользователя)  ")

        pw = ttk.PanedWindow(tab_print, orient=tk.HORIZONTAL)
        pw.pack(fill=tk.BOTH, expand=True)

        left_reg = ttk.Frame(pw, padding=4)
        pw.add(left_reg, weight=1)

        btn_row1 = ttk.Frame(left_reg)
        btn_row1.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))
        ttk.Button(btn_row1, text="➕ Новая с нуля", command=self._create_new_blank).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 2))
        ttk.Button(btn_row1, text="📋 По образцу", command=self._create_from_selected).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 0))

        btn_row2 = ttk.Frame(left_reg)
        btn_row2.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))
        ttk.Button(btn_row2, text="✏ Редактировать", command=self._edit_selected).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 2))
        ttk.Button(btn_row2, text="🗑 Удалить", command=self._delete_selected).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 0))

        btn_row3 = ttk.Frame(left_reg)
        btn_row3.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))
        ttk.Button(btn_row3, text="📤 Экспорт JSON", command=self._export_selected_json).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 2))
        ttk.Button(btn_row3, text="📥 Импорт JSON", command=self._import_json).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 0))

        self.tree_forms = ttk.Treeview(left_reg, columns=("name", "cat", "access"), show="headings", selectmode="browse")
        self.tree_forms.heading("name", text="Печатная форма")
        self.tree_forms.heading("cat", text="Раздел")
        self.tree_forms.heading("access", text="Доступ")
        self.tree_forms.column("name", width=220, anchor=tk.W)
        self.tree_forms.column("cat", width=105, anchor=tk.W, stretch=False)
        self.tree_forms.column("access", width=70, anchor=tk.CENTER, stretch=False)
        self.tree_forms.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.tree_forms.bind("<<TreeviewSelect>>", lambda _e: self._render_selected_form_preview())
        self.tree_forms.bind("<Double-1>", lambda _e: self._edit_selected())

        self.lbl_form_desc = ttk.Label(left_reg, text="", wraplength=380, foreground="#475569", padding=(2, 6))
        self.lbl_form_desc.pack(side=tk.BOTTOM, fill=tk.X)

        self.print_preview = PdfPreviewPane(pw, interactive=False)
        pw.add(self.print_preview, weight=3)

        self.editor = PrintFormEditorFrame(
            self.main_nb,
            usernames=self.usernames,
            context_provider=lambda: self.current_context,
            on_form_saved=self._on_editor_saved,
        )
        self.main_nb.add(self.editor, text="  🛠 Редактор печатной формы  ")

        # Горячая клавиша Ctrl+Z в редакторе
        self.winfo_toplevel().bind("<Control-z>", lambda _e: self.editor.undo(), add="+")
        self.winfo_toplevel().bind("<Control-Z>", lambda _e: self.editor.undo(), add="+")

    def _reload_list1_catalog(self, auto_load_first: bool = False):
        self._list1_orders, self._list1_zayavki, self._db_raskrois, self._db_err = pfe.fetch_list1_orders(limit=800)
        zak_vals = [o["zaknum"] for o in self._list1_orders]
        self.cmb_zak.configure(values=zak_vals)
        self.cmb_zay.configure(values=self._list1_zayavki)
        self.cmb_rask.configure(values=self._db_raskrois)

        if self._db_err:
            self.current_context = pfe.make_empty_context(current_user=self.var_user.get(), status_msg=self._db_err)
            self.lbl_data_status.configure(text=f"⚠ {self._db_err}", foreground="#b91c1c")
            self._render_selected_form_preview()
            self.editor.refresh_preview()
            return

        if auto_load_first and zak_vals:
            self._selected_zaknums = [zak_vals[0]]
            self.var_zak.set(zak_vals[0])
            if self._list1_zayavki:
                self.var_zay.set(self._list1_zayavki[0])
            if self._db_raskrois:
                self.var_rask.set(self._db_raskrois[0])
            self.var_src_mode.set("order")
            self._reload_data_context()
        elif not zak_vals:
            self.current_context = pfe.make_empty_context(current_user=self.var_user.get(), status_msg="В CCALC.LIST1 нет заказов.")
            self.lbl_data_status.configure(text="⚠ В LIST1 нет заказов", foreground="#b45309")
            self._render_selected_form_preview()
            self.editor.refresh_preview()
        else:
            self._reload_data_context()

    def _on_quick_zak_selected(self):
        zk = self.var_zak.get().strip()
        if zk:
            self._selected_zaknums = [z.strip() for z in zk.split(",") if z.strip()]
            self.var_src_mode.set("order")
            self._reload_data_context()

    def _open_list1_picker(self):
        if not self._list1_orders:
            self._reload_list1_catalog(auto_load_first=False)
        if not self._list1_orders:
            messagebox.showwarning("LIST1", self._db_err or "Список заказов LIST1 пуст.", parent=self)
            return

        def _on_picked(zaks: list[str], zayavka: str):
            if zayavka:
                self.var_zay.set(zayavka)
                self.var_src_mode.set("zayavka")
                self._selected_zaknums = []
            elif zaks:
                self._selected_zaknums = list(zaks)
                self.var_zak.set(zaks[0] if len(zaks) == 1 else f"{zaks[0]} (+{len(zaks) - 1})")
                self.var_src_mode.set("order")
            self._reload_data_context()

        List1OrderPickerDialog(self, self._list1_orders, self._list1_zayavki, self._selected_zaknums, _on_picked)

    def _on_user_changed(self):
        self.current_context.setdefault("globals", {})["CurrentUser"] = self.var_user.get()
        self._refresh_forms_registry()

    def _reload_data_context(self):
        mode = self.var_src_mode.get()
        uname = self.var_user.get()
        if mode == "order":
            zaks = self._selected_zaknums or ([self.var_zak.get().strip()] if self.var_zak.get().strip() else [])
            if zaks:
                self.current_context = pfe.load_print_context_from_db(zaknums=zaks, current_user=uname)
            else:
                self.current_context = pfe.make_empty_context(current_user=uname, status_msg="Выберите заказ из LIST1.")
        elif mode == "zayavka":
            zay = self.var_zay.get().strip()
            if zay:
                self.current_context = pfe.load_print_context_from_db(zayavka_num=zay, current_user=uname)
            else:
                self.current_context = pfe.make_empty_context(current_user=uname, status_msg="Выберите номер заявки из LIST1.")
        elif mode == "raskroi":
            rn = self.var_rask.get().strip()
            if rn:
                self.current_context = pfe.load_print_context_from_db(raskroi_num=rn, current_user=uname)
            else:
                self.current_context = pfe.make_empty_context(current_user=uname, status_msg="Выберите номер раскроя.")
        else:
            self.current_context = pfe.make_empty_context(current_user=uname)

        if self.current_context.get("is_empty"):
            self.lbl_data_status.configure(text=f"⚠ {self.current_context.get('status_msg', 'Нет данных')}", foreground="#b91c1c")
        else:
            cyc = self.current_context.get("cycles") or {}
            n_z = len(self.current_context.get("zaknums") or [])
            self.lbl_data_status.configure(
                text=(
                    f"Заказов: {n_z} ({self.current_context['globals'].get('ZakazNum', '—')}) | "
                    f"Констр.: {len(cyc.get('CONSTRUCTIONS', []))} | СП: {len(cyc.get('SP', []))} | "
                    f"М/С: {len(cyc.get('MOSKIT', []))} | Листов: {len(cyc.get('GLASS_SHEETS', []))} | "
                    f"Дет.: {len(cyc.get('PROFILE_PARTS', []))}"
                ),
                foreground="#15803d",
            )
        self._render_selected_form_preview()
        self.editor.refresh_preview()

    def _refresh_forms_registry(self, select_id: Optional[str] = None):
        self.forms_all = pfe.load_all_print_forms()
        cur_sel = select_id or (self.tree_forms.selection()[0] if self.tree_forms.selection() else None)
        self.tree_forms.delete(*self.tree_forms.get_children())

        uname = self.var_user.get()
        show_all = bool(self.var_admin_all.get())

        visible_ids = []
        for f in self.forms_all:
            if not pfe.is_form_visible_for_user(f, uname, is_admin=show_all):
                continue
            al = f.get("allowed_users") or ["*"]
            acc_txt = "Все" if "*" in al else f"{len(al)} чел."
            self.tree_forms.insert("", tk.END, iid=f["id"], values=(f.get("name", ""), f.get("category", ""), acc_txt))
            visible_ids.append(f["id"])

        target = cur_sel if (cur_sel in visible_ids) else (visible_ids[0] if visible_ids else None)
        if target:
            self.tree_forms.selection_set(target)
            self._render_selected_form_preview()
        else:
            self.lbl_form_desc.configure(text=f"Для пользователя «{uname}» нет доступных печатных форм.")
            self.print_preview.show_empty(f"Для пользователя «{uname}» нет доступных печатных форм.")

    def _get_selected_form(self) -> Optional[dict[str, Any]]:
        sel = self.tree_forms.selection()
        if not sel:
            return None
        fid = sel[0]
        return next((f for f in self.forms_all if f["id"] == fid), None)

    def _render_selected_form_preview(self):
        f = self._get_selected_form()
        if not f:
            return
        self.lbl_form_desc.configure(text=f.get("description") or f"Код: {f.get('code', '')}")
        if self.current_context.get("is_empty"):
            self.print_preview.show_empty(self.current_context.get("status_msg") or "Выберите заказ из LIST1.")
            return
        try:
            pages = pfe.render_form_to_pdf(f, self.current_context, str(self._tmp_print_pdf))
            self.print_preview.load_pdf(str(self._tmp_print_pdf), pages)
        except Exception as e:
            self.lbl_form_desc.configure(text=f"Ошибка рендера: {e}")

    def _create_new_blank(self):
        name = simpledialog.askstring("Новая печатная форма", "Введите наименование новой формы:", initialvalue="Новая печатная форма", parent=self)
        if not name or not name.strip():
            return
        f = pfe.make_blank_form(name=name.strip())
        saved = pfe.save_print_form(f)
        self._refresh_forms_registry(select_id=saved["id"])
        self.editor.load_form(saved)
        self.main_nb.select(1)

    def _create_from_selected(self):
        src = self._get_selected_form()
        if not src:
            messagebox.showwarning("По образцу", "Выберите существующую форму-образец в списке.", parent=self)
            return
        name = simpledialog.askstring("Создать по образцу", "Наименование новой формы:", initialvalue=f"{src.get('name', '')} (новая)", parent=self)
        if not name or not name.strip():
            return
        cloned = pfe.clone_form_as_new(src, new_name=name.strip())
        saved = pfe.save_print_form(cloned)
        self._refresh_forms_registry(select_id=saved["id"])
        self.editor.load_form(saved)
        self.main_nb.select(1)

    def _edit_selected(self):
        src = self._get_selected_form()
        if not src:
            return
        self.editor.load_form(src)
        self.main_nb.select(1)

    def _delete_selected(self):
        src = self._get_selected_form()
        if not src:
            return
        if not messagebox.askyesno("Удаление формы", f"Удалить печатную форму «{src.get('name')}»?", parent=self):
            return
        pfe.delete_print_form(src["id"])
        self._refresh_forms_registry()

    def _export_selected_json(self):
        src = self._get_selected_form()
        if not src:
            return
        dst = filedialog.asksaveasfilename(defaultextension=".json", initialfile=f"{src['id']}.json", filetypes=[("JSON шаблон", "*.json")], parent=self)
        if dst:
            Path(dst).write_text(json.dumps(src, ensure_ascii=False, indent=2), encoding="utf-8")
            messagebox.showinfo("Экспорт", f"Шаблон выгружен в:\n{dst}", parent=self)

    def _import_json(self):
        src_p = filedialog.askopenfilename(filetypes=[("JSON шаблон", "*.json")], parent=self)
        if not src_p:
            return
        try:
            data = json.loads(Path(src_p).read_text(encoding="utf-8"))
            if not isinstance(data, dict) or "elements" not in data:
                raise ValueError("Некорректный формат JSON шаблона.")
            data["id"] = f"custom_{uuid.uuid4().hex[:10]}"
            saved = pfe.save_print_form(data)
            self._refresh_forms_registry(select_id=saved["id"])
            self.editor.load_form(saved)
            self.main_nb.select(1)
        except Exception as e:
            messagebox.showerror("Ошибка импорта", str(e), parent=self)

    def _open_visibility_matrix(self):
        self.forms_all = pfe.load_all_print_forms()
        FormVisibilityMatrixDialog(self, self.forms_all, self.usernames, on_saved=self._refresh_forms_registry)

    def _on_editor_saved(self, saved_form: dict[str, Any]):
        self._refresh_forms_registry(select_id=saved_form["id"])


def main():
    root = tk.Tk()
    root.title("ERP — Тестовый модуль «Печать» и Редактор печатных форм (v2.3)")
    root.geometry("1480x880")
    root.minsize(1100, 680)
    app = PrintSectionTestFrame(root)
    app.pack(fill=tk.BOTH, expand=True)
    root.mainloop()


if __name__ == "__main__":
    main()
