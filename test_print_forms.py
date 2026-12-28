# -*- coding: utf-8 -*-
"""
Временный модуль тестирования раздела «Печать» (бывш. «Задания в цех»)
и Редактора печатных форм: test_print_forms.py (v1.0)

Запуск из папки ERP (или автономно с демо-данными):
    python test_print_forms.py

Функциональность:
  1. Прототип раздела «Печать» с разграничением видимости форм по пользователю.
  2. Создание печатных форм с нуля или по образцу существующей, экспорт/импорт JSON,
     сохранение в CCALC.PRINT_FORMS (с локальным резервом print_forms_store.json).
  3. Редактор формы (вкладки «Общие» и «Редактор», инспектор свойств, живой PDF-просмотр,
     «Редактор текста» с каталогом переменных BASE1..14 / LIST1 / LIST11, редактор колонок таблиц).
  4. Поддержка 5 циклов: по конструкциям, по СП, по москитам, по листам раскроя стекла,
     по деталям раскроя профиля.
"""

import copy
import json
import os
import sys
import tempfile
import uuid
from pathlib import Path
from typing import Any, Callable, Optional

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

import print_forms_engine as pfe

# Опциональные библиотеки для живого предпросмотра PDF
try:
    import fitz  # PyMuPDF (установлен в ERP)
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
    """Краткая строка столбца «Информация» в списке элементов редактора (как на form2..form6)."""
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
        return f"{dv} ({elem.get('width', 75)}×{elem.get('height', 55)} мм)"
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


# ================== ДИАЛОГ «РЕДАКТОР ТЕКСТА И ПЕРЕМЕННЫХ» (как на form7.JPG) ==================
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

        # Верхний блок: Надпись + OK / Отмена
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

        # Нижний блок: Переменные (фильтр + таблица + кнопка Вставить переменную)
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

        self.tree = ttk.Treeview(
            body,
            columns=("num", "name", "group", "desc"),
            show="headings",
            selectmode="browse",
        )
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
        vname = sel[0]
        self.txt.insert(tk.INSERT, f"${vname}")
        self.txt.focus_set()

    def _ok(self):
        val = self.txt.get("1.0", "end-1c")
        self.on_apply(val)
        self.destroy()


# ================== ДИАЛОГ РЕДАКТИРОВАНИЯ КОЛОНОК ТАБЛИЦЫ (form5.JPG) ==================
class TableColumnsDialog(tk.Toplevel):
    """Редактор колонок элемента «Таблица»."""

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
        ttk.Button(bar, text="↺ По умолчанию для источника", command=self._reset_default).pack(side=tk.LEFT)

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
    """Настройка доступности (видимости) всех печатных форм по пользователям ERP."""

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


# ================== ПАНЕЛЬ ПРЕДПРОСМОТРА PDF (PyMuPDF / pypdfium2 + Pillow) ==================
class PdfPreviewPane(ttk.Frame):
    """Универсальная панель предпросмотра сгенерированного PDF с зумом, страницами и печатью."""

    def __init__(self, parent: tk.Misc, on_save_pdf: Optional[Callable[[], None]] = None):
        super().__init__(parent)
        self._on_save_pdf = on_save_pdf
        self._pdf_path: Optional[str] = None
        self._page_count = 0
        self._cur_page = 0
        self._zoom_mode = "fit"
        self._tk_img = None

        bar = ttk.Frame(self, padding=(4, 3))
        bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(bar, text="◀", width=3, command=lambda: self._step_page(-1)).pack(side=tk.LEFT)
        self.lbl_page = ttk.Label(bar, text="Стр. 0 / 0", width=12, anchor=tk.CENTER, font=("Segoe UI", 9, "bold"))
        self.lbl_page.pack(side=tk.LEFT, padx=4)
        ttk.Button(bar, text="▶", width=3, command=lambda: self._step_page(1)).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(bar, text="Масштаб:").pack(side=tk.LEFT)
        self.var_zoom = tk.StringVar(value="По ширине")
        cmb_z = ttk.Combobox(bar, textvariable=self.var_zoom, values=("По ширине", "75%", "100%", "125%", "150%"), state="readonly", width=11)
        cmb_z.pack(side=tk.LEFT, padx=(4, 10))
        cmb_z.bind("<<ComboboxSelected>>", lambda _e: self._render_current_page())

        ttk.Button(bar, text="💾 Сохранить PDF", command=self._save_pdf_copy).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(bar, text="🖨 Печать", command=self._print_pdf).pack(side=tk.RIGHT, padx=4)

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
        self._resize_job = None

    def _on_canvas_resize(self):
        if self.var_zoom.get() == "По ширине" and self._pdf_path:
            if self._resize_job:
                self.after_cancel(self._resize_job)
            self._resize_job = self.after(120, self._render_current_page)

    def load_pdf(self, pdf_path: str, page_count: int):
        self._pdf_path = pdf_path
        self._page_count = max(1, int(page_count))
        self._cur_page = min(self._cur_page, self._page_count - 1)
        self._render_current_page()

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
            self.lbl_page.configure(text="Стр. 0 / 0")
            return
        self.lbl_page.configure(text=f"Стр. {self._cur_page + 1} / {self._page_count}")

        z_str = self.var_zoom.get()
        cw = max(320, self.canvas.winfo_width() - 24)
        pil_img = None

        if HAS_FITZ and HAS_PIL:
            try:
                doc = fitz.open(self._pdf_path)
                page = doc.load_page(self._cur_page)
                if z_str == "По ширине":
                    scale = max(0.5, min(3.0, cw / max(1.0, page.rect.width)))
                else:
                    scale = float(z_str.rstrip("%")) / 100.0 * 1.35
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                pil_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                doc.close()
            except Exception as e:
                self.canvas.create_text(200, 120, text=f"Ошибка предпросмотра: {e}", fill="#ffffff")
                return
        elif HAS_PDFIUM and HAS_PIL:
            try:
                doc = pypdfium2.PdfDocument(self._pdf_path)
                page = doc[self._cur_page]
                pw, _ph = page.get_size()
                scale = max(0.5, min(3.0, cw / max(1.0, pw))) if z_str == "По ширине" else float(z_str.rstrip("%")) / 100.0 * 1.35
                pil_img = page.render(scale=scale).to_pil()
                doc.close()
            except Exception as e:
                self.canvas.create_text(200, 120, text=f"Ошибка предпросмотра: {e}", fill="#ffffff")
                return
        else:
            self.canvas.create_text(
                220, 120, fill="#ffffff", font=("Segoe UI", 10, "bold"),
                text=f"PDF сформирован:\n{self._pdf_path}\n(Установите PyMuPDF и Pillow для встроенного просмотра)",
            )
            return

        if pil_img is not None:
            self._tk_img = ImageTk.PhotoImage(pil_img)
            ox = max(12, (self.canvas.winfo_width() - pil_img.width) // 2)
            self.canvas.create_image(ox, 12, anchor="nw", image=self._tk_img)
            self.canvas.configure(scrollregion=(0, 0, max(pil_img.width + 24, self.canvas.winfo_width()), pil_img.height + 24))

    def _save_pdf_copy(self):
        if not self._pdf_path or not os.path.isfile(self._pdf_path):
            messagebox.showinfo("Сохранить PDF", "Сначала сформируйте предпросмотр формы.", parent=self)
            return
        dst = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            initialfile="print_form_preview.pdf",
            filetypes=[("PDF", "*.pdf")],
            parent=self,
        )
        if not dst:
            return
        import shutil
        shutil.copyfile(self._pdf_path, dst)
        messagebox.showinfo("Сохранено", f"PDF сохранён:\n{dst}", parent=self)

    def _print_pdf(self):
        if not self._pdf_path or not os.path.isfile(self._pdf_path):
            messagebox.showinfo("Печать", "Сначала сформируйте предпросмотр формы.", parent=self)
            return
        if sys.platform == "win32":
            try:
                os.startfile(self._pdf_path, "print")
            except Exception:
                os.startfile(self._pdf_path)
        else:
            messagebox.showinfo("Печать", f"PDF готов к печати:\n{self._pdf_path}", parent=self)


# ================== РЕДАКТОР ПЕЧАТНОЙ ФОРМЫ (вкладки «Общие» + «Редактор») ==================
class PrintFormEditorFrame(ttk.Frame):
    """Редактор печатной формы (по образцу RasKon form1.JPG..form7.JPG)."""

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
        self._prop_widgets_frame: Optional[ttk.Frame] = None
        self._tmp_pdf = Path(tempfile.gettempdir()) / f"erp_pf_editor_{uuid.uuid4().hex[:8]}.pdf"

        self._build_ui()

    def _build_ui(self):
        # Верхняя панель редактора
        top = ttk.Frame(self, padding=(8, 6))
        top.pack(side=tk.TOP, fill=tk.X)

        self.lbl_editing = ttk.Label(top, text="Форма не выбрана", font=("Segoe UI", 10, "bold"), foreground="#1d4ed8")
        self.lbl_editing.pack(side=tk.LEFT)

        ttk.Button(top, text="🔄 Обновить предпросмотр", command=self.refresh_preview).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(top, text="📋 Сохранить как новую (по образцу)", command=self._save_as_copy).pack(side=tk.RIGHT, padx=4)
        ttk.Button(top, text="💾 Сохранить форму", command=self._save_current).pack(side=tk.RIGHT, padx=4)

        self.nb = ttk.Notebook(self)
        self.nb.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=6, pady=(0, 6))

        # --- Вкладка «Общие» (form1.JPG + доступ по пользователям) ---
        self.tab_general = ttk.Frame(self.nb, padding=12)
        self.nb.add(self.tab_general, text="  Общие  ")
        self._build_general_tab()

        # --- Вкладка «Редактор» (form2.JPG..form6.JPG) ---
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

        # Параметры страницы и полей (form1.JPG)
        pg_box = ttk.LabelFrame(left, text="Параметры листа и полей (мм)", padding=8)
        pg_box.pack(fill=tk.X, pady=8)

        self.pg_vars: dict[str, tk.StringVar] = {}
        grid_fields = [
            ("width_mm", "Ширина листа, мм:", 0, 0), ("margin_left", "Левое поле, мм:", 0, 2),
            ("height_mm", "Высота листа, мм:", 1, 0), ("margin_right", "Правое поле, мм:", 1, 2),
            ("rows", "Строк:", 2, 0), ("margin_top", "Верхнее поле, мм:", 2, 2),
            ("cols", "Столбцов:", 3, 0), ("margin_bottom", "Нижнее поле, мм:", 3, 2),
        ]
        for key, lbl, rr, cc in grid_fields:
            v = tk.StringVar()
            self.pg_vars[key] = v
            ttk.Label(pg_box, text=lbl).grid(row=rr, column=cc, sticky=tk.E, padx=(6, 4), pady=3)
            ttk.Entry(pg_box, textvariable=v, width=10).grid(row=rr, column=cc + 1, sticky=tk.W, padx=(0, 16), pady=3)

        # Чекбоксы (form1.JPG)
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

        # Правая панель: Доступность формы по пользователям
        right = ttk.LabelFrame(f, text="Видимость формы по пользователям (раздел «Печать»)", padding=10)
        right.pack(side=tk.RIGHT, fill=tk.Y)

        self.v_allow_all = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            right, text="Доступна ВСЕМ пользователям (*)", variable=self.v_allow_all,
            command=self._on_allow_all_toggle,
        ).pack(anchor=tk.W, pady=(0, 6))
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

        # Левая часть: сверху список элементов, снизу инспектор свойств
        left_split = ttk.PanedWindow(paned, orient=tk.VERTICAL)
        paned.add(left_split, weight=2)

        top_elems = ttk.Frame(left_split)
        left_split.add(top_elems, weight=3)

        # Тулбар элементов (form2.JPG)
        tb = ttk.Frame(top_elems, padding=(2, 3))
        tb.pack(side=tk.TOP, fill=tk.X)

        self.var_add_type = tk.StringVar(value="Надпись")
        cmb_add = ttk.Combobox(
            tb, textvariable=self.var_add_type,
            values=[lbl for _, lbl in pfe.ELEMENT_TYPES],
            state="readonly", width=20,
        )
        cmb_add.pack(side=tk.LEFT, padx=(0, 3))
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
        self.tree_elems.bind("<<TreeviewSelect>>", lambda _e: self._render_inspector())

        # Нижняя левая панель: Инспектор свойств выбранного элемента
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

        # Правая часть: Живой предпросмотр PDF
        self.preview_pane = PdfPreviewPane(paned)
        paned.add(self.preview_pane, weight=4)

    def load_form(self, form_def: dict[str, Any]):
        self.form = copy.deepcopy(form_def)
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
        self.tree_elems.delete(*self.tree_elems.get_children())
        elems = self.form.get("elements") or []
        indent = 0
        for idx, el in enumerate(elems):
            et = el.get("type", "")
            if et in ("cycle_end", "block_end"):
                indent = max(0, indent - 1)
            elif et == "block_next":
                indent = max(0, indent - 1)
            prefix = "  " * indent
            lbl = prefix + pfe.ELEMENT_TYPE_LABELS.get(et, et)
            self.tree_elems.insert("", tk.END, iid=str(idx), values=(idx + 1, lbl, _summarize_element(el)))
            if et in ("cycle_start", "block_start", "block_next"):
                indent += 1
        if select_idx is not None and 0 <= select_idx < len(elems):
            self.tree_elems.selection_set(str(select_idx))
            self.tree_elems.see(str(select_idx))
            self._render_inspector()
        else:
            self._render_inspector()

    def _add_element(self):
        lbl_sel = self.var_add_type.get()
        et = next((k for k, v in pfe.ELEMENT_TYPES if v == lbl_sel), "label")
        new_el = pfe.make_default_element(et)
        elems = self.form.setdefault("elements", [])
        idx = self._selected_elem_idx()
        ins_at = (idx + 1) if idx is not None else len(elems)
        elems.insert(ins_at, new_el)
        # Если добавлен «Цикл (начало)» или «Блок (начало)» — удобно сразу добавить закрывающий парный элемент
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
            elems[idx], elems[ni] = elems[ni], elems[idx]
            self._refresh_elements_tree(ni)
            self.refresh_preview()

    def _delete_element(self):
        idx = self._selected_elem_idx()
        elems = self.form.get("elements") or []
        if idx is not None and 0 <= idx < len(elems):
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
            ttk.Label(fr, text="Выберите элемент в списке выше.", foreground="#64748b").pack(anchor=tk.W, pady=6)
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
                el[key] = pfe._to_float(var.get(), 0.0) if is_num else var.get()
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
                el[key] = lbl_to_code.get(var.get(), var.get())
                if et == "table" and key == "source":
                    el["columns"] = copy.deepcopy(pfe.DEFAULT_TABLE_COLUMNS.get(el[key], []))
                _commit_and_refresh()

            cmb.bind("<<ComboboxSelected>>", _on_sel)
            row_i[0] += 1

        def _add_check(label: str, key: str):
            var = tk.BooleanVar(value=bool(el.get(key, False)))

            def _on_chk():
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
            _add_sec("Положение и размер")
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
                        el["path"] = p
                        v_p.set(p)
                        _commit_and_refresh()

                ttk.Button(fr, text="📂 Выбрать картинку…", command=_pick_img).grid(row=row_i[0], column=0, columnspan=2, sticky=tk.EW, pady=3)
                row_i[0] += 1

            elif et == "drawable":
                _add_sec("Рисуемый объект")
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
                        el["columns"] = new_cols
                        _commit_and_refresh()
                    TableColumnsDialog(self, el.get("source", "KON_FURN_INFILL"), el.get("columns") or [], _on_cols)

                ttk.Button(fr, text="⚙ Редактировать колонки таблицы…", command=_edit_cols).grid(
                    row=row_i[0], column=0, columnspan=2, sticky=tk.EW, pady=4
                )
                row_i[0] += 1

    def refresh_preview(self):
        self._collect_general_into_form()
        try:
            ctx = self.context_provider()
            pages = pfe.render_form_to_pdf(self.form, ctx, str(self._tmp_pdf))
            self.preview_pane.load_pdf(str(self._tmp_pdf), pages)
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
    """Прототип раздела «Печать» (переименованное «Задания в цех») с редактором форм."""

    def __init__(self, parent: tk.Misc):
        super().__init__(parent)
        self.usernames = pfe.list_erp_usernames()
        self.forms_all = pfe.load_all_print_forms()
        self.current_context = pfe.build_demo_context(current_user=self.usernames[0] if self.usernames else "Админ")
        self._tmp_print_pdf = Path(tempfile.gettempdir()) / f"erp_pf_print_{uuid.uuid4().hex[:8]}.pdf"

        self._db_orders, self._db_raskrois = pfe.fetch_available_orders_and_raskrois(limit=80)
        self._build_ui()
        self._refresh_forms_registry()

    def _build_ui(self):
        # Верхняя панель (имитация меню «Печать» + переключение пользователя и источника данных)
        top = tk.Frame(self, bg="#0f172a", padx=10, pady=6)
        top.pack(side=tk.TOP, fill=tk.X)

        tk.Label(top, text="🖨  ПЕЧАТЬ  (тестовый модуль конструктора форм)", font=("Segoe UI", 11, "bold"), fg="#ffffff", bg="#0f172a").pack(side=tk.LEFT, padx=(0, 16))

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

        # Вторая строка: источник данных (Демо / Заказ из БД / Заявка-Раскрой из БД)
        src_bar = ttk.Frame(self, padding=(10, 5))
        src_bar.pack(side=tk.TOP, fill=tk.X)

        self.var_src_mode = tk.StringVar(value="demo")
        ttk.Radiobutton(src_bar, text="Демо-данные", variable=self.var_src_mode, value="demo", command=self._reload_data_context).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(src_bar, text="Заказ из БД:", variable=self.var_src_mode, value="order", command=self._reload_data_context).pack(side=tk.LEFT)

        self.var_zak = tk.StringVar(value=self._db_orders[0] if self._db_orders else "")
        cmb_zak = ttk.Combobox(src_bar, textvariable=self.var_zak, values=self._db_orders, width=20)
        cmb_zak.pack(side=tk.LEFT, padx=(4, 12))
        cmb_zak.bind("<<ComboboxSelected>>", lambda _e: (self.var_src_mode.set("order"), self._reload_data_context()))

        ttk.Radiobutton(src_bar, text="Заявка / Раскрой №:", variable=self.var_src_mode, value="raskroi", command=self._reload_data_context).pack(side=tk.LEFT)
        self.var_rask = tk.StringVar(value=self._db_raskrois[0] if self._db_raskrois else "")
        cmb_rask = ttk.Combobox(src_bar, textvariable=self.var_rask, values=self._db_raskrois, width=14)
        cmb_rask.pack(side=tk.LEFT, padx=(4, 8))
        cmb_rask.bind("<<ComboboxSelected>>", lambda _e: (self.var_src_mode.set("raskroi"), self._reload_data_context()))

        ttk.Button(src_bar, text="🔄 Загрузить данные", command=self._reload_data_context).pack(side=tk.LEFT, padx=4)

        self.lbl_data_status = ttk.Label(src_bar, text="Источник: Демо-заказ 6-ГВ-С1-21", foreground="#15803d", font=("Segoe UI", 9, "bold"))
        self.lbl_data_status.pack(side=tk.RIGHT)

        # Основные 2 вкладки: Реестр печати и Редактор формы
        self.main_nb = ttk.Notebook(self)
        self.main_nb.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=6, pady=(2, 6))

        # --- Вкладка 1: Печать (реестр форм + предпросмотр) ---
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

        self.print_preview = PdfPreviewPane(pw)
        pw.add(self.print_preview, weight=3)

        # --- Вкладка 2: Редактор формы ---
        self.editor = PrintFormEditorFrame(
            self.main_nb,
            usernames=self.usernames,
            context_provider=lambda: self.current_context,
            on_form_saved=self._on_editor_saved,
        )
        self.main_nb.add(self.editor, text="  🛠 Редактор печатной формы  ")

    def _on_user_changed(self):
        self.current_context.setdefault("globals", {})["CurrentUser"] = self.var_user.get()
        self._refresh_forms_registry()

    def _reload_data_context(self):
        mode = self.var_src_mode.get()
        uname = self.var_user.get()
        if mode == "order" and self.var_zak.get().strip():
            self.current_context = pfe.load_print_context_from_db(zaknums=[self.var_zak.get().strip()], current_user=uname)
        elif mode == "raskroi" and self.var_rask.get().strip():
            self.current_context = pfe.load_print_context_from_db(raskroi_num=self.var_rask.get().strip(), current_user=uname)
        else:
            self.current_context = pfe.build_demo_context(current_user=uname)

        cyc = self.current_context.get("cycles") or {}
        tag = "ДЕМО" if self.current_context.get("is_demo") else "БД MySQL"
        self.lbl_data_status.configure(
            text=(
                f"[{tag}] Заказ: {self.current_context['globals'].get('ZakazNum', '—')} | "
                f"Констр.: {len(cyc.get('CONSTRUCTIONS', []))} | СП: {len(cyc.get('SP', []))} | "
                f"М/С: {len(cyc.get('MOSKIT', []))} | Листов: {len(cyc.get('GLASS_SHEETS', []))} | "
                f"Дет.: {len(cyc.get('PROFILE_PARTS', []))}"
            )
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
    root.title("ERP — Тестовый модуль «Печать» и Редактор печатных форм (v1.0)")
    root.geometry("1480x880")
    root.minsize(1100, 680)
    app = PrintSectionTestFrame(root)
    app.pack(fill=tk.BOTH, expand=True)
    root.mainloop()


if __name__ == "__main__":
    main()
