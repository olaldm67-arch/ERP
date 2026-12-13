# -*- coding: utf-8 -*-
"""
Модуль 27: screen_uchet.py (Версия 1.0)
Экран раздела «Учет» (UchetFrame) — складской учёт материалов, остатков, движений,
сканов накладных, склада обрезков, адресного хранения (ячейки / ТСД) и обмена с 1С:
  - Вкладка 1 «📄 Накладные»: журнал документов + детальный состав (как vvod1/vvod2),
    создание/редактирование/проведение, прикрепление и просмотр сканов накладных,
    списание Сводной в цех одной накладной (`9-<№> / 0`).
  - Вкладка 2 «📊 Остатки»: оборотная ведомость (как `вывод остатки`: Начало / Приход /
    Расход / Остаток в кол-ве и рублях, отсчёт от даты инвентаризации), подсветка дефицита,
    закреплённая строка итогов, переход в «Что и когда» двойным кликом, экспорт Excel.
  - Вкладка 3 «🔍 Что и когда»: хронология движений по артикулу (как `что и когда`:
    поставщик, дата, накладная, НДС, цена, Ц с НДС, кол-во, сумма, комментарий),
    двойной клик открывает накладную, экспорт Excel.
  - Вкладка 4 «📏 Склад обрезков»: реестр деловых обрезков (`ACC_REMNANTS`) со штрих-кодами
    `REM-000001` под интеграцию с «Раскроем» и ТСД.
  - Вкладка 5 «🏷 Ячейки / ТСД / 1С»: адресные ячейки (`ACC_LOCATIONS`), словарь соответствий
    поставщиков/1С (`SUPPLIER_NOM_MAP`), импорт приходной накладной из Excel (1С/поставщик)
    и выгрузка остатков в Excel.
"""

import os
import re
import subprocess
import sys
import threading
from datetime import date, datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from config_db import (
    parse_db_date,
    format_date_obj,
    clean_str,
)
import uchet_engine as ue


def _fmt_f(val, digits=2, hide_zero=False):
    f = ue._to_float(val, 0.0)
    if hide_zero and abs(f) < 1e-9:
        return ""
    if digits == 0:
        return f"{int(round(f)):,}".replace(",", " ")
    return f"{f:,.{digits}f}".replace(",", " ").replace(".", ",")


def _natural_key(text):
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", str(text or ""))]


def _open_file_os(filepath: str):
    if not filepath or not os.path.exists(filepath):
        raise FileNotFoundError(f"Файл не найден: {filepath}")
    if sys.platform == "win32":
        os.startfile(filepath)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", filepath])
    else:
        subprocess.Popen(["xdg-open", filepath])


# ================= ДИАЛОГ ВЫБОРА ПОЗИЦИИ ИЗ CCALC.NOM =================
class NomPickerDialog(tk.Toplevel):
    def __init__(self, parent, nom_catalog: list, on_pick):
        super().__init__(parent)
        self.title("Выбор номенклатуры из CCALC.NOM")
        self.geometry("920x560")
        self.minsize(700, 420)
        self.transient(parent)
        self.grab_set()

        self.nom_catalog = nom_catalog
        self.by_art = {n["matart"]: n for n in nom_catalog}
        self.on_pick = on_pick

        top = ttk.Frame(self, padding=(10, 8))
        top.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(top, text="Поиск (MATART / Наименование / Арт. 1С):").pack(side=tk.LEFT)
        self.var_q = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.var_q, width=34)
        ent.pack(side=tk.LEFT, padx=(6, 10))
        self.var_q.trace_add("write", lambda *_: self._refresh())

        self.var_only_star = tk.BooleanVar(value=True)
        ttk.Checkbutton(top, text="Только на «*»", variable=self.var_only_star, command=self._refresh).pack(side=tk.LEFT)

        body = ttk.Frame(self, padding=(10, 4))
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols = ("matart", "matname", "matcolor", "edizm", "cena2", "art_1c")
        self.tree = ttk.Treeview(body, columns=cols, show="headings", selectmode="browse")
        for cid, title, w, anc, st in (
            ("matart",   "MATART",        135, tk.W,      False),
            ("matname",  "Наименование",  360, tk.W,      True),
            ("matcolor", "Цвет",          120, tk.W,      False),
            ("edizm",    "Ед.",            54, tk.CENTER, False),
            ("cena2",    "Цена (NOM)",     88, tk.E,      False),
            ("art_1c",   "Артикул 1С",    120, tk.W,      False),
        ):
            self.tree.heading(cid, text=title)
            self.tree.column(cid, width=w, anchor=anc, stretch=st)

        sb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.bind("<Double-1>", lambda _e: self._choose())
        self.tree.bind("<Return>", lambda _e: self._choose())

        bot = ttk.Frame(self, padding=(10, 6))
        bot.pack(side=tk.BOTTOM, fill=tk.X)
        self.lbl_cnt = ttk.Label(bot, text="", font=("Segoe UI", 8, "bold"), foreground="#475569")
        self.lbl_cnt.pack(side=tk.LEFT)
        ttk.Button(bot, text="Отмена", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bot, text="✅ Выбрать", command=self._choose).pack(side=tk.RIGHT)

        self.bind("<Escape>", lambda _e: self.destroy())
        self._refresh()
        ent.focus_set()

    def _refresh(self):
        q = self.var_q.get().strip().lower()
        only_star = self.var_only_star.get()
        self.tree.delete(*self.tree.get_children())
        cnt = 0
        for n in self.nom_catalog:
            if only_star and not n["matname"].startswith("*"):
                continue
            if q and q not in f"{n['matart']} {n['matname']} {n['art_1c']} {n['matcolor']}".lower():
                continue
            self.tree.insert(
                "", tk.END, iid=n["matart"],
                values=(n["matart"], n["matname"], n["matcolor"], n["edizm"], _fmt_f(n["cena2"], 2, True), n["art_1c"]),
            )
            cnt += 1
        self.lbl_cnt.configure(text=f"Найдено позиций: {cnt}")

    def _choose(self):
        sel = self.tree.selection()
        if not sel:
            return
        item = self.by_art.get(sel[0])
        if item and self.on_pick:
            self.on_pick(item)
        self.destroy()


# ================= РЕДАКТОР НАКЛАДНОЙ (В СТИЛЕ vvod1.pdf / vvod2.pdf) =================
class DocEditorDialog(tk.Toplevel):
    def __init__(self, parent, doc_bundle=None, initial_items=None, initial_doc=None, on_saved=None):
        super().__init__(parent)
        self.on_saved = on_saved
        self.doc = dict((doc_bundle or {}).get("doc") or initial_doc or {})
        self.doc_id = self.doc.get("id")
        self.items = [dict(x) for x in ((doc_bundle or {}).get("items") or initial_items or [])]
        self.nom_catalog = ue.fetch_nom_catalog()
        self.nom_by_art = {n["matart"].lower(): n for n in self.nom_catalog}
        self.locations = ue.fetch_locations()
        self.loc_label_to_id = {"(По умолчанию)": None}
        self.loc_id_to_label = {None: "(По умолчанию)"}
        for loc in self.locations:
            lbl = f"{loc['loc_code']} ({loc['wh_name']})"
            self.loc_label_to_id[lbl] = int(loc["id"])
            self.loc_id_to_label[int(loc["id"])] = lbl

        self.counterparties = [c["name"] for c in ue.fetch_counterparties()]

        self.title(
            f"Редактирование накладной #{self.doc_id}" if self.doc_id else "Новая накладная (Учет)"
        )
        self.geometry("1160x680")
        self.minsize(920, 520)
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self._render_items()
        self.bind("<Escape>", lambda _e: self.destroy())

    def _build_ui(self):
        # --- ШАПКА НАКЛАДНОЙ ---
        hdr = ttk.LabelFrame(self, text=" Реквизиты накладной ", padding=(10, 8))
        hdr.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(8, 4))

        row1 = ttk.Frame(hdr)
        row1.pack(fill=tk.X, pady=2)

        ttk.Label(row1, text="Вид:").pack(side=tk.LEFT)
        self.type_labels = [f"{vid} — {lbl}" for _c, vid, lbl, _s in ue.DOC_TYPE_META]
        self.label_to_type = {f"{vid} — {lbl}": c for c, vid, lbl, _s in ue.DOC_TYPE_META}
        self.type_to_label = {c: f"{vid} — {lbl}" for c, vid, lbl, _s in ue.DOC_TYPE_META}

        init_type = clean_str(self.doc.get("doc_type") or "IN").upper()
        self.var_type = tk.StringVar(value=self.type_to_label.get(init_type, self.type_labels[0]))
        ttk.Combobox(row1, textvariable=self.var_type, values=self.type_labels, state="readonly", width=26).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(row1, text="Заявка / №:").pack(side=tk.LEFT)
        init_num = clean_str(self.doc.get("doc_num") or self.doc.get("legacy_doc_key")) or datetime.now().strftime("%d.%m.%Y %H:%M:%S")
        self.var_doc_num = tk.StringVar(value=init_num)
        ttk.Entry(row1, textvariable=self.var_doc_num, width=22).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(row1, text="Дата (ДД.ММ.ГГГГ):").pack(side=tk.LEFT)
        init_dt = format_date_obj(parse_db_date(self.doc.get("doc_date")) or date.today())
        self.var_date = tk.StringVar(value=init_dt)
        ttk.Entry(row1, textvariable=self.var_date, width=12).pack(side=tk.LEFT, padx=(4, 10))

        self.var_posted = tk.BooleanVar(value=bool(self.doc.get("is_posted", 1)))
        ttk.Checkbutton(row1, text="Проведен", variable=self.var_posted).pack(side=tk.LEFT, padx=6)

        row2 = ttk.Frame(hdr)
        row2.pack(fill=tk.X, pady=(6, 2))

        ttk.Label(row2, text="Поставщик:").pack(side=tk.LEFT)
        self.var_supplier = tk.StringVar(value=clean_str(self.doc.get("supplier_name")))
        ttk.Combobox(row2, textvariable=self.var_supplier, values=self.counterparties, width=28).pack(side=tk.LEFT, padx=(4, 12))

        ttk.Label(row2, text="Комментарий (№ накл. поставщика и т.п.):").pack(side=tk.LEFT)
        self.var_comment = tk.StringVar(value=clean_str(self.doc.get("comment")))
        ttk.Entry(row2, textvariable=self.var_comment).pack(side=tk.LEFT, padx=(4, 0), fill=tk.X, expand=True)

        # --- ПАНЕЛЬ ДОБАВЛЕНИЯ СТРОКИ ---
        add_bar = ttk.LabelFrame(self, text=" Добавить / изменить позицию ", padding=(8, 6))
        add_bar.pack(side=tk.TOP, fill=tk.X, padx=10, pady=4)

        ttk.Button(add_bar, text="📚 Из NOM...", command=self._open_nom_picker).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Label(add_bar, text="MATART:").pack(side=tk.LEFT)
        self.var_it_art = tk.StringVar()
        ent_art = ttk.Entry(add_bar, textvariable=self.var_it_art, width=18)
        ent_art.pack(side=tk.LEFT, padx=(3, 8))
        ent_art.bind("<FocusOut>", lambda _e: self._autofill_from_nom())

        ttk.Label(add_bar, text="Кол-во:").pack(side=tk.LEFT)
        self.var_it_qty = tk.StringVar(value="1")
        ttk.Entry(add_bar, textvariable=self.var_it_qty, width=9).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Label(add_bar, text="Цена:").pack(side=tk.LEFT)
        self.var_it_price = tk.StringVar(value="0")
        ttk.Entry(add_bar, textvariable=self.var_it_price, width=10).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Label(add_bar, text="НДС коэф:").pack(side=tk.LEFT)
        self.var_it_vat = tk.StringVar(value="1")
        ttk.Combobox(add_bar, textvariable=self.var_it_vat, values=("1", "1.2", "1.22"), width=6).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Label(add_bar, text="Ячейка:").pack(side=tk.LEFT)
        self.var_it_loc = tk.StringVar(value="(По умолчанию)")
        ttk.Combobox(
            add_bar, textvariable=self.var_it_loc, values=list(self.loc_label_to_id.keys()),
            state="readonly", width=22
        ).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Button(add_bar, text="➕ Добавить строку", command=self._add_item_line).pack(side=tk.LEFT, padx=3)
        ttk.Button(add_bar, text="🗑 Удалить строку", command=self._delete_selected_line).pack(side=tk.RIGHT, padx=2)

        # --- ТАБЛИЦА СТРОК ---
        tbl_box = ttk.Frame(self, padding=(10, 4))
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols = ("n", "matart", "matname", "color", "edizm", "vat", "price", "price_vat", "qty", "sum", "loc")
        self.tree = ttk.Treeview(tbl_box, columns=cols, show="headings", selectmode="browse")
        for cid, title, w, anc, st in (
            ("n",         "№",            36, tk.CENTER, False),
            ("matart",    "MATART",      125, tk.W,      False),
            ("matname",   "Наименование", 290, tk.W,     True),
            ("color",     "Цвет",        100, tk.W,      False),
            ("edizm",     "Ед.",          48, tk.CENTER, False),
            ("vat",       "НДС",          52, tk.CENTER, False),
            ("price",     "CENA",         80, tk.E,      False),
            ("price_vat", "Ц с НДС",      80, tk.E,      False),
            ("qty",       "Кол-во",       80, tk.E,      False),
            ("sum",       "Сумма",        98, tk.E,      False),
            ("loc",       "Ячейка",      100, tk.CENTER, False),
        ):
            self.tree.heading(cid, text=title)
            self.tree.column(cid, width=w, anchor=anc, stretch=st)

        sb = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.tree.bind("<Double-1>", lambda _e: self._load_selected_to_inputs())

        # --- НИЖНЯЯ ПАНЕЛЬ ---
        bot = ttk.Frame(self, padding=(10, 8))
        bot.pack(side=tk.BOTTOM, fill=tk.X)

        self.lbl_total = ttk.Label(bot, text="", font=("Segoe UI", 10, "bold"), foreground="#0f172a")
        self.lbl_total.pack(side=tk.LEFT)

        ttk.Button(bot, text="Отмена", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(
            bot, text="💾 Сохранить накладную",
            bg="#16a34a", fg="#ffffff", activebackground="#15803d", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=14, pady=5, cursor="hand2",
            command=self._save,
        ).pack(side=tk.RIGHT)

    def _open_nom_picker(self):
        def _picked(nm):
            self.var_it_art.set(nm["matart"])
            if nm.get("cena2"):
                self.var_it_price.set(f"{nm['cena2']:.2f}")
        NomPickerDialog(self, self.nom_catalog, on_pick=_picked)

    def _autofill_from_nom(self):
        art = clean_str(self.var_it_art.get()).lower()
        nm = self.nom_by_art.get(art)
        if nm and ue._to_float(self.var_it_price.get(), 0.0) == 0.0 and nm.get("cena2"):
            self.var_it_price.set(f"{nm['cena2']:.2f}")

    def _add_item_line(self):
        art = clean_str(self.var_it_art.get())
        if not art:
            messagebox.showwarning("Позиция", "Выберите или введите MATART.", parent=self)
            return
        qty = ue._to_float(self.var_it_qty.get(), 0.0)
        if abs(qty) < 1e-9:
            messagebox.showwarning("Количество", "Укажите ненулевое количество.", parent=self)
            return

        doc_type = self.label_to_type.get(self.var_type.get(), "IN")
        sgn = ue.DOC_TYPE_SIGN.get(doc_type, 0)
        if sgn < 0 and qty > 0:
            qty = -qty
        elif sgn > 0 and qty < 0 and doc_type != "ADJ":
            qty = abs(qty)

        price = ue._to_float(self.var_it_price.get(), 0.0)
        vat = ue._to_float(self.var_it_vat.get(), 1.0)
        if vat <= 0:
            vat = 1.0
        pv = round(price * vat, 4)
        lsum = round(pv * qty, 2)
        nm = self.nom_by_art.get(art.lower(), {})
        loc_id = self.loc_label_to_id.get(self.var_it_loc.get())
        loc_code = ""
        if loc_id is not None:
            loc_code = self.var_it_loc.get().split(" ")[0]

        self.items.append({
            "matart": nm.get("matart") or art,
            "matname": nm.get("matname") or art,
            "matcolor": nm.get("matcolor") or "",
            "edizm": nm.get("edizm") or "",
            "vat_coef": vat,
            "price": price,
            "price_vat": pv,
            "qty": qty,
            "line_sum": lsum,
            "location_id": loc_id,
            "loc_code": loc_code,
        })
        self.var_it_art.set("")
        self.var_it_qty.set("1")
        self.var_it_price.set("0")
        self._render_items()

    def _load_selected_to_inputs(self):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.items):
            it = self.items.pop(idx)
            self.var_it_art.set(clean_str(it.get("matart")))
            self.var_it_qty.set(str(it.get("qty", 1)))
            self.var_it_price.set(str(it.get("price", 0)))
            self.var_it_vat.set(str(it.get("vat_coef", 1)))
            self.var_it_loc.set(self.loc_id_to_label.get(it.get("location_id"), "(По умолчанию)"))
            self._render_items()

    def _delete_selected_line(self):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.items):
            self.items.pop(idx)
            self._render_items()

    def _render_items(self):
        self.tree.delete(*self.tree.get_children())
        tot = 0.0
        for idx, it in enumerate(self.items):
            art = clean_str(it.get("matart"))
            nm = self.nom_by_art.get(art.lower(), {})
            qty = ue._to_float(it.get("qty"), 0.0)
            price = ue._to_float(it.get("price"), 0.0)
            vat = ue._to_float(it.get("vat_coef"), 1.0) or 1.0
            pv = round(price * vat, 4)
            lsum = round(pv * qty, 2)
            tot += lsum
            self.tree.insert(
                "", tk.END, iid=str(idx),
                values=(
                    idx + 1,
                    art,
                    it.get("matname") or nm.get("matname") or art,
                    it.get("matcolor") or nm.get("matcolor") or "",
                    it.get("edizm") or nm.get("edizm") or "",
                    f"{vat:g}",
                    _fmt_f(price, 2),
                    _fmt_f(pv, 2),
                    _fmt_f(qty, 2),
                    _fmt_f(lsum, 2),
                    clean_str(it.get("loc_code")),
                ),
            )
        self.lbl_total.configure(text=f"Строк: {len(self.items)}   |   ИТОГО по накладной: {_fmt_f(tot, 2)} руб.")

    def _save(self):
        dt = parse_db_date(self.var_date.get().strip())
        if dt is None:
            messagebox.showwarning("Дата", "Укажите дату накладной в формате ДД.ММ.ГГГГ.", parent=self)
            return
        doc_type = self.label_to_type.get(self.var_type.get(), "IN")
        doc_data = {
            "id": self.doc_id,
            "doc_type": doc_type,
            "legacy_vid": ue.DOC_TYPE_TO_VID.get(doc_type, "приход"),
            "doc_num": self.var_doc_num.get().strip(),
            "legacy_doc_key": self.doc.get("legacy_doc_key") or self.var_doc_num.get().strip(),
            "doc_date": dt,
            "doc_time": self.doc.get("doc_time") or datetime.now().strftime("%H:%M:%S"),
            "is_posted": self.var_posted.get(),
            "supplier_name": self.var_supplier.get().strip(),
            "comment": self.var_comment.get().strip(),
            "source_type": self.doc.get("source_type") or "MANUAL",
        }
        try:
            saved_id = ue.save_document(doc_data, self.items)
        except Exception as e:
            messagebox.showerror("Ошибка сохранения", str(e), parent=self)
            return
        if self.on_saved:
            self.on_saved(saved_id)
        self.destroy()


# ================= ГЛАВНЫЙ ЭКРАН «УЧЕТ» =================
class UchetFrame(ttk.Frame):
    def __init__(self, parent, on_back_to_vybor=None, on_uchet_changed=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.on_uchet_changed = on_uchet_changed

        self._loaded_once = False
        self._busy_import = False
        self.current_doc_id = None
        self.current_doc_bundle = None
        self.balance_rows = []
        self.bal_sort_col = "matname"
        self.bal_sort_desc = False
        self.movement_rows = []
        self.docs_rows = []
        self.remnants_rows = []

        self._build_ui()

    def _build_ui(self):
        # --- ВЕРХНЯЯ ПАНЕЛЬ ---
        top = ttk.Frame(self, padding=(10, 6))
        top.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            ttk.Button(top, text="← К Заказам", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(
            top, text="➕ Новая накладная",
            bg="#16a34a", fg="#ffffff", activebackground="#15803d", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"), relief=tk.FLAT, padx=11, pady=4, cursor="hand2",
            command=self._on_new_doc,
        ).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(top, text="📤 Списать сводную в цех", command=self._on_writeoff_svod_dialog).pack(side=tk.LEFT, padx=3)
        ttk.Button(top, text="⚙ Инвентаризация", command=self._on_inventory_dialog).pack(side=tk.LEFT, padx=3)

        self.btn_import_mdb = ttk.Button(
            top, text="📥 Импорт из УЧЕТ.mdb (2026)", command=self._on_import_dialog
        )
        self.btn_import_mdb.pack(side=tk.LEFT, padx=(10, 3))

        ttk.Button(top, text="🔄 Обновить", command=self.refresh_all).pack(side=tk.RIGHT, padx=3)

        self.lbl_cutoff = ttk.Label(
            top, text="Инвентаризация: загрузка...", font=("Segoe UI", 9, "bold"), foreground="#1d4ed8"
        )
        self.lbl_cutoff.pack(side=tk.RIGHT, padx=10)

        # --- ВКЛАДКИ ---
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=(2, 4))

        self._build_tab_docs()
        self._build_tab_balance()
        self._build_tab_movements()
        self._build_tab_remnants()
        self._build_tab_wms_1c()

        self.lbl_status = ttk.Label(
            self, text="Готов к работе", font=("Segoe UI", 9, "bold"), foreground="#334155", padding=(10, 4)
        )
        self.lbl_status.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- ВКЛАДКА 1: НАКЛАДНЫЕ ----------
    def _build_tab_docs(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 📄 Накладные ")

        flt = ttk.Frame(tab)
        flt.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        ttk.Label(flt, text="Вид:").pack(side=tk.LEFT)
        self.doc_type_filter_map = {"Все": "ALL"}
        for code, vid, lbl, _s in ue.DOC_TYPE_META:
            self.doc_type_filter_map[f"{vid} ({lbl})"] = code
        self.var_d_type = tk.StringVar(value="Все")
        cmb_dt = ttk.Combobox(flt, textvariable=self.var_d_type, values=list(self.doc_type_filter_map.keys()), state="readonly", width=22)
        cmb_dt.pack(side=tk.LEFT, padx=(4, 8))
        cmb_dt.bind("<<ComboboxSelected>>", lambda _e: self._load_docs())

        ttk.Label(flt, text="Поставщик:").pack(side=tk.LEFT)
        self.var_d_sup = tk.StringVar(value="Все")
        self.cmb_d_sup = ttk.Combobox(flt, textvariable=self.var_d_sup, values=["Все"], state="readonly", width=18)
        self.cmb_d_sup.pack(side=tk.LEFT, padx=(4, 8))
        self.cmb_d_sup.bind("<<ComboboxSelected>>", lambda _e: self._load_docs())

        ttk.Label(flt, text="С:").pack(side=tk.LEFT)
        self.var_d_from = tk.StringVar(value="01.01.2026")
        ttk.Entry(flt, textvariable=self.var_d_from, width=11).pack(side=tk.LEFT, padx=(3, 6))

        ttk.Label(flt, text="По:").pack(side=tk.LEFT)
        self.var_d_to = tk.StringVar(value="")
        ttk.Entry(flt, textvariable=self.var_d_to, width=11).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Label(flt, text="Поиск:").pack(side=tk.LEFT)
        self.var_d_q = tk.StringVar()
        ent_dq = ttk.Entry(flt, textvariable=self.var_d_q, width=18)
        ent_dq.pack(side=tk.LEFT, padx=(3, 6))
        ent_dq.bind("<Return>", lambda _e: self._load_docs())

        ttk.Button(flt, text="🔍 Найти", command=self._load_docs).pack(side=tk.LEFT, padx=2)
        ttk.Button(flt, text="✕ Сброс", width=7, command=self._reset_docs_filter).pack(side=tk.LEFT, padx=2)

        # Разделённая область: сверху список накладных, снизу состав выбранной накладной + сканы
        paned = ttk.PanedWindow(tab, orient=tk.VERTICAL)
        paned.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        top_box = ttk.Frame(paned)
        paned.add(top_box, weight=3)

        cols_d = ("posted", "date", "doc_num", "vid", "supplier", "lines", "total_sum", "files", "comment")
        self.tree_docs = ttk.Treeview(top_box, columns=cols_d, show="headings", selectmode="browse")
        for cid, title, w, anc, st in (
            ("posted",    "Пров.",        48, tk.CENTER, False),
            ("date",      "Дата",         84, tk.CENTER, False),
            ("doc_num",   "Заявка / №",  165, tk.W,      False),
            ("vid",       "Вид",          95, tk.CENTER, False),
            ("supplier",  "Поставщик",   150, tk.W,      False),
            ("lines",     "Строк",        52, tk.CENTER, False),
            ("total_sum", "Сумма, руб",  105, tk.E,      False),
            ("files",     "Скан",         48, tk.CENTER, False),
            ("comment",   "Комментарий", 240, tk.W,      True),
        ):
            self.tree_docs.heading(cid, text=title)
            self.tree_docs.column(cid, width=w, anchor=anc, stretch=st)

        sb_dy = ttk.Scrollbar(top_box, orient=tk.VERTICAL, command=self.tree_docs.yview)
        self.tree_docs.configure(yscrollcommand=sb_dy.set)
        sb_dy.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_docs.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree_docs.tag_configure("draft", background="#fef3c7", foreground="#92400e")
        self.tree_docs.tag_configure("inv",   background="#dbeafe", foreground="#1e3a8a")
        self.tree_docs.tag_configure("even",  background="#ffffff")
        self.tree_docs.tag_configure("odd",   background="#f8fafc")

        self.tree_docs.bind("<<TreeviewSelect>>", lambda _e: self._on_doc_selected())
        self.tree_docs.bind("<Double-1>", lambda _e: self._on_edit_selected_doc())

        # Нижняя панель: состав накладной + действия + сканы
        bot_box = ttk.Frame(paned)
        paned.add(bot_box, weight=3)

        doc_act = ttk.Frame(bot_box, padding=(0, 4))
        doc_act.pack(side=tk.TOP, fill=tk.X)

        self.lbl_doc_hdr = ttk.Label(doc_act, text="Выберите накладную", font=("Segoe UI", 9, "bold"), foreground="#0f172a")
        self.lbl_doc_hdr.pack(side=tk.LEFT)

        ttk.Button(doc_act, text="🗑 Удалить", command=self._on_delete_selected_doc).pack(side=tk.RIGHT, padx=2)
        ttk.Button(doc_act, text="✓ Провести / Снять", command=self._on_toggle_post_doc).pack(side=tk.RIGHT, padx=2)
        ttk.Button(doc_act, text="✏ Редактировать", command=self._on_edit_selected_doc).pack(side=tk.RIGHT, padx=2)
        ttk.Button(doc_act, text="📎 Прикрепить скан/PDF", command=self._on_attach_scan).pack(side=tk.RIGHT, padx=(10, 2))
        self.btn_open_scan = ttk.Button(doc_act, text="👁 Открыть скан (0)", command=self._on_open_scan)
        self.btn_open_scan.pack(side=tk.RIGHT, padx=2)

        items_wrap = ttk.Frame(bot_box)
        items_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols_i = ("matart", "matname", "color", "edizm", "vat", "price", "price_vat", "qty", "sum", "art_1c", "loc")
        self.tree_doc_items = ttk.Treeview(items_wrap, columns=cols_i, show="headings", selectmode="browse")
        for cid, title, w, anc, st in (
            ("matart",    "MATART",      125, tk.W,      False),
            ("matname",   "Наименование", 290, tk.W,     True),
            ("color",     "Цвет",        100, tk.W,      False),
            ("edizm",     "Ед.",          48, tk.CENTER, False),
            ("vat",       "НДС",          48, tk.CENTER, False),
            ("price",     "CENA",         80, tk.E,      False),
            ("price_vat", "Ц с НДС",      80, tk.E,      False),
            ("qty",       "Кол-во",       80, tk.E,      False),
            ("sum",       "Сумма",        98, tk.E,      False),
            ("art_1c",    "Артикул 1С",  110, tk.W,      False),
            ("loc",       "Ячейка",       90, tk.CENTER, False),
        ):
            self.tree_doc_items.heading(cid, text=title)
            self.tree_doc_items.column(cid, width=w, anchor=anc, stretch=st)

        sb_iy = ttk.Scrollbar(items_wrap, orient=tk.VERTICAL, command=self.tree_doc_items.yview)
        self.tree_doc_items.configure(yscrollcommand=sb_iy.set)
        sb_iy.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_doc_items.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.tree_doc_items.bind("<Double-1>", lambda _e: self._jump_from_doc_item_to_movements())

    # ---------- ВКЛАДКА 2: ОСТАТКИ (вывод остатки.pdf) ----------
    def _build_tab_balance(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 📊 Остатки ")

        flt = ttk.Frame(tab)
        flt.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        ttk.Label(flt, text="Группа:").pack(side=tk.LEFT)
        self.var_b_grp = tk.StringVar(value="Все")
        cmb_bg = ttk.Combobox(flt, textvariable=self.var_b_grp, values=("Все", "Длинномер", "Штучка"), state="readonly", width=12)
        cmb_bg.pack(side=tk.LEFT, padx=(4, 8))
        cmb_bg.bind("<<ComboboxSelected>>", lambda _e: self._load_balance())

        ttk.Label(flt, text="По дату:").pack(side=tk.LEFT)
        self.var_b_to = tk.StringVar(value="")
        ent_bto = ttk.Entry(flt, textvariable=self.var_b_to, width=11)
        ent_bto.pack(side=tk.LEFT, padx=(3, 8))
        ent_bto.bind("<Return>", lambda _e: self._load_balance())

        ttk.Label(flt, text="Поиск:").pack(side=tk.LEFT)
        self.var_b_q = tk.StringVar()
        ent_bq = ttk.Entry(flt, textvariable=self.var_b_q, width=20)
        ent_bq.pack(side=tk.LEFT, padx=(3, 8))
        ent_bq.bind("<Return>", lambda _e: self._load_balance())

        self.var_b_nonzero = tk.BooleanVar(value=True)
        ttk.Checkbutton(flt, text="С движением/остатком", variable=self.var_b_nonzero, command=self._load_balance).pack(side=tk.LEFT, padx=3)

        self.var_b_neg = tk.BooleanVar(value=False)
        ttk.Checkbutton(flt, text="Только минус", variable=self.var_b_neg, command=self._load_balance).pack(side=tk.LEFT, padx=3)

        self.var_b_999 = tk.BooleanVar(value=True)
        ttk.Checkbutton(flt, text="Учитывать 9-999/0", variable=self.var_b_999, command=self._load_balance).pack(side=tk.LEFT, padx=3)

        ttk.Button(flt, text="🔍 Показать", command=self._load_balance).pack(side=tk.LEFT, padx=4)
        ttk.Button(flt, text="📊 Excel", command=self._on_export_balance_excel).pack(side=tk.RIGHT, padx=2)

        self.BAL_COLS = [
            ("matart",    "MATART",       115, tk.W,      False),
            ("matname",   "MATNAME",      280, tk.W,      True),
            ("edizm",     "Ед.",           44, tk.CENTER, False),
            ("cena2",     "CENA2",         72, tk.E,      False),
            ("start_qty", "Начало",        74, tk.E,      False),
            ("start_sum", "Нач, руб",      88, tk.E,      False),
            ("in_qty",    "Приход",        74, tk.E,      False),
            ("in_sum",    "Приход, руб",   92, tk.E,      False),
            ("out_qty",   "Расход",        74, tk.E,      False),
            ("out_sum",   "Расход, руб",   92, tk.E,      False),
            ("end_qty",   "Остаток",       76, tk.E,      False),
            ("end_sum",   "Ост, руб",      92, tk.E,      False),
            ("loc_code",  "Ячейка",        82, tk.CENTER, False),
        ]

        tbl_box = ttk.Frame(tab)
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        col_ids = [c[0] for c in self.BAL_COLS]
        self.tree_bal = ttk.Treeview(tbl_box, columns=col_ids, show="headings", selectmode="browse")
        for cid, title, w, anc, st in self.BAL_COLS:
            self.tree_bal.heading(cid, text=title, command=lambda c=cid: self._sort_balance(c))
            self.tree_bal.column(cid, width=w, minwidth=min(w, 40), anchor=anc, stretch=st)

        sb_by = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.tree_bal.yview)
        sb_bx = ttk.Scrollbar(tab, orient=tk.HORIZONTAL, command=self.tree_bal.xview)
        self.tree_bal.configure(yscrollcommand=sb_by.set, xscrollcommand=sb_bx.set)
        sb_by.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_bal.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_bx.pack(side=tk.BOTTOM, fill=tk.X)

        self.tree_bal.tag_configure("even", background="#ffffff")
        self.tree_bal.tag_configure("odd",  background="#f8fafc")
        self.tree_bal.tag_configure("neg",  background="#fee2e2", foreground="#991b1b")
        self.tree_bal.bind("<Double-1>", lambda _e: self._jump_from_balance_to_movements())

        self.lbl_bal_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#0f172a", padding=(4, 4))
        self.lbl_bal_footer.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- ВКЛАДКА 3: ЧТО И КОГДА (что и когда.pdf) ----------
    def _build_tab_movements(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 🔍 Что и когда ")

        flt = ttk.Frame(tab)
        flt.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        ttk.Label(flt, text="MATART / Наименование:").pack(side=tk.LEFT)
        self.var_m_art = tk.StringVar()
        ent_ma = ttk.Entry(flt, textvariable=self.var_m_art, width=22)
        ent_ma.pack(side=tk.LEFT, padx=(4, 8))
        ent_ma.bind("<Return>", lambda _e: self._load_movements())

        ttk.Label(flt, text="Поставщик:").pack(side=tk.LEFT)
        self.var_m_sup = tk.StringVar(value="Все")
        self.cmb_m_sup = ttk.Combobox(flt, textvariable=self.var_m_sup, values=["Все"], state="readonly", width=18)
        self.cmb_m_sup.pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(flt, text="С:").pack(side=tk.LEFT)
        self.var_m_from = tk.StringVar(value="01.01.2026")
        ttk.Entry(flt, textvariable=self.var_m_from, width=11).pack(side=tk.LEFT, padx=(3, 6))

        ttk.Label(flt, text="По:").pack(side=tk.LEFT)
        self.var_m_to = tk.StringVar(value="")
        ttk.Entry(flt, textvariable=self.var_m_to, width=11).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Button(flt, text="🔍 Найти", command=self._load_movements).pack(side=tk.LEFT, padx=3)
        ttk.Button(flt, text="📊 Excel", command=self._on_export_movements_excel).pack(side=tk.RIGHT, padx=2)

        tbl_box = ttk.Frame(tab)
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols_m = ("supplier", "date", "doc_num", "matart", "matname", "vat", "price", "price_vat", "qty", "sum", "comment", "vid")
        self.tree_mov = ttk.Treeview(tbl_box, columns=cols_m, show="headings", selectmode="browse")
        for cid, title, w, anc, st in (
            ("supplier",  "Поставщик",   135, tk.W,      False),
            ("date",      "Дата",         82, tk.CENTER, False),
            ("doc_num",   "Накладная",   150, tk.W,      False),
            ("matart",    "MATART",      115, tk.W,      False),
            ("matname",   "MATNAME",     240, tk.W,      True),
            ("vat",       "НДС",          46, tk.CENTER, False),
            ("price",     "CENA",         74, tk.E,      False),
            ("price_vat", "СНДС",         74, tk.E,      False),
            ("qty",       "Кол-во",       76, tk.E,      False),
            ("sum",       "Сумма",        95, tk.E,      False),
            ("comment",   "Комментарий", 170, tk.W,      False),
            ("vid",       "Вид",          76, tk.CENTER, False),
        ):
            self.tree_mov.heading(cid, text=title)
            self.tree_mov.column(cid, width=w, anchor=anc, stretch=st)

        sb_my = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.tree_mov.yview)
        self.tree_mov.configure(yscrollcommand=sb_my.set)
        sb_my.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_mov.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree_mov.tag_configure("in",  background="#f0fdf4", foreground="#14532d")
        self.tree_mov.tag_configure("out", background="#ffffff", foreground="#0f172a")
        self.tree_mov.bind("<Double-1>", lambda _e: self._open_doc_from_movement())

        self.lbl_mov_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#0f172a", padding=(4, 4))
        self.lbl_mov_footer.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- ВКЛАДКА 4: СКЛАД ОБРЕЗКОВ ДЛИННОМЕРА ----------
    def _build_tab_remnants(self):
        tab = ttk.Frame(self.notebook, padding=6)
        self.notebook.add(tab, text=" 📏 Склад обрезков ")

        top_r = ttk.Frame(tab)
        top_r.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        ttk.Label(top_r, text="Статус:").pack(side=tk.LEFT)
        self.rem_st_map = {"Доступные": "AVAILABLE", "В резерве": "RESERVED", "Использованные": "USED", "Списанные": "SCRAPPED", "Все": "ALL"}
        self.var_r_st = tk.StringVar(value="Доступные")
        cmb_rs = ttk.Combobox(top_r, textvariable=self.var_r_st, values=list(self.rem_st_map.keys()), state="readonly", width=15)
        cmb_rs.pack(side=tk.LEFT, padx=(4, 8))
        cmb_rs.bind("<<ComboboxSelected>>", lambda _e: self._load_remnants())

        ttk.Label(top_r, text="Мин. длина (мм):").pack(side=tk.LEFT)
        self.var_r_minl = tk.StringVar(value="0")
        ttk.Entry(top_r, textvariable=self.var_r_minl, width=7).pack(side=tk.LEFT, padx=(3, 8))

        ttk.Label(top_r, text="Поиск:").pack(side=tk.LEFT)
        self.var_r_q = tk.StringVar()
        ent_rq = ttk.Entry(top_r, textvariable=self.var_r_q, width=18)
        ent_rq.pack(side=tk.LEFT, padx=(3, 6))
        ent_rq.bind("<Return>", lambda _e: self._load_remnants())

        ttk.Button(top_r, text="🔍 Найти", command=self._load_remnants).pack(side=tk.LEFT, padx=2)
        ttk.Button(top_r, text="➕ Добавить обрезок", command=self._on_add_remnant_dialog).pack(side=tk.RIGHT, padx=2)
        ttk.Button(top_r, text="✓ Списать в отход", command=lambda: self._on_change_remnant_status("SCRAPPED")).pack(side=tk.RIGHT, padx=2)
        ttk.Button(top_r, text="↩ Вернуть в доступные", command=lambda: self._on_change_remnant_status("AVAILABLE")).pack(side=tk.RIGHT, padx=2)

        tbl_box = ttk.Frame(tab)
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        cols_r = ("barcode", "matart", "matname", "color", "length_mm", "qty", "loc", "status", "from_r", "to_r", "created")
        self.tree_rem = ttk.Treeview(tbl_box, columns=cols_r, show="headings", selectmode="browse")
        for cid, title, w, anc, st in (
            ("barcode",   "Штрих-код",     105, tk.CENTER, False),
            ("matart",    "Артикул",       120, tk.W,      False),
            ("matname",   "Наименование",  250, tk.W,      True),
            ("color",     "Цвет",          115, tk.W,      False),
            ("length_mm", "Длина, мм",      82, tk.E,      False),
            ("qty",       "Шт",             45, tk.CENTER, False),
            ("loc",       "Ячейка",         95, tk.CENTER, False),
            ("status",    "Статус",         95, tk.CENTER, False),
            ("from_r",    "Из раскроя",     82, tk.CENTER, False),
            ("to_r",      "В раскрой",      82, tk.CENTER, False),
            ("created",   "Создан",         90, tk.CENTER, False),
        ):
            self.tree_rem.heading(cid, text=title)
            self.tree_rem.column(cid, width=w, anchor=anc, stretch=st)

        sb_ry = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.tree_rem.yview)
        self.tree_rem.configure(yscrollcommand=sb_ry.set)
        sb_ry.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_rem.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.lbl_rem_footer = ttk.Label(tab, text="", font=("Segoe UI", 9, "bold"), foreground="#334155", padding=(4, 4))
        self.lbl_rem_footer.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- ВКЛАДКА 5: ЯЧЕЙКИ / ТСД / 1С ----------
    def _build_tab_wms_1c(self):
        tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(tab, text=" 🏷 Ячейки / ТСД / 1С ")

        paned = ttk.PanedWindow(tab, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        # Левая часть: Адресные ячейки хранения (под ТСД)
        left_f = ttk.LabelFrame(paned, text=" Адресное хранение — Склады и ячейки (штрих-коды ТСД) ", padding=6)
        paned.add(left_f, weight=1)

        l_bar = ttk.Frame(left_f)
        l_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))
        ttk.Button(l_bar, text="➕ Добавить ячейку", command=self._on_add_location_dialog).pack(side=tk.LEFT)
        ttk.Button(l_bar, text="🔄 Обновить", command=self._load_wms_1c).pack(side=tk.RIGHT)

        self.tree_locs = ttk.Treeview(
            left_f, columns=("wh", "code", "zone", "rack", "shelf", "barcode"), show="headings", selectmode="browse"
        )
        for cid, title, w, anc, st in (
            ("wh",      "Склад",      150, tk.W,      True),
            ("code",    "Ячейка",      95, tk.CENTER, False),
            ("zone",    "Зона",        60, tk.CENTER, False),
            ("rack",    "Стелл.",      55, tk.CENTER, False),
            ("shelf",   "Полка",       55, tk.CENTER, False),
            ("barcode", "Штрих-код",  120, tk.W,      False),
        ):
            self.tree_locs.heading(cid, text=title)
            self.tree_locs.column(cid, width=w, anchor=anc, stretch=st)
        self.tree_locs.pack(fill=tk.BOTH, expand=True)

        # Правая часть: Обмен с 1С и словарь поставщиков
        right_f = ttk.LabelFrame(paned, text=" Обмен с 1С и словарь сопоставлений (SUPPLIER_NOM_MAP) ", padding=6)
        paned.add(right_f, weight=1)

        r_bar = ttk.Frame(right_f)
        r_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))
        ttk.Button(r_bar, text="📥 Загрузить накладную из Excel (1С)", command=self._on_import_1c_excel).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(r_bar, text="📤 Выгрузить остатки для 1С (Excel)", command=self._on_export_balance_excel).pack(side=tk.LEFT, padx=4)
        ttk.Button(r_bar, text="➕ Сопоставить артикул", command=self._on_add_supplier_map_dialog).pack(side=tk.RIGHT)

        self.tree_map = ttk.Treeview(
            right_f, columns=("sup", "ext_code", "ext_name", "matart", "coef"), show="headings", selectmode="browse"
        )
        for cid, title, w, anc, st in (
            ("sup",      "Поставщик / 1С", 130, tk.W,      False),
            ("ext_code", "Артикул внеш.",  110, tk.W,      False),
            ("ext_name", "Наименование",   180, tk.W,      True),
            ("matart",   "MATART (NOM)",   115, tk.W,      False),
            ("coef",     "Коэф.",           55, tk.CENTER, False),
        ):
            self.tree_map.heading(cid, text=title)
            self.tree_map.column(cid, width=w, anchor=anc, stretch=st)
        self.tree_map.pack(fill=tk.BOTH, expand=True)

    # ================= АКТИВАЦИЯ И ОБНОВЛЕНИЕ =================
    def on_activate(self):
        try:
            ue.ensure_uchet_schema()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось инициализировать таблицы Учета:\n{e}", parent=self)
            return
        self._loaded_once = True
        self.refresh_all()

    def refresh_if_idle(self, remote_notice: str = ""):
        if not self._loaded_once or self._busy_import:
            return
        self.refresh_all(silent_errors=True)
        if remote_notice:
            self.lbl_status.configure(text=remote_notice)

    def refresh_all(self, silent_errors=False):
        try:
            ue.ensure_uchet_schema()
            cutoff = ue.get_active_inventory_cutoff()
            if cutoff and cutoff.get("cutoff_date"):
                c_dt = format_date_obj(parse_db_date(cutoff["cutoff_date"]))
                c_key = clean_str(cutoff.get("legacy_inv_key") or cutoff.get("doc_num"))
                self.lbl_cutoff.configure(text=f"📅 Отсчёт с {c_dt}  |  Инв: {c_key or '—'}")
            else:
                self.lbl_cutoff.configure(text="⚠ Инвентаризация не задана (нажмите «Импорт из УЧЕТ.mdb»)")

            cps = ["Все"] + [c["name"] for c in ue.fetch_counterparties()]
            self.cmb_d_sup["values"] = cps
            self.cmb_m_sup["values"] = cps

            self._load_docs()
            self._load_balance()
            self._load_movements()
            self._load_remnants()
            self._load_wms_1c()
        except Exception as e:
            if not silent_errors:
                messagebox.showerror("Ошибка загрузки Учета", str(e), parent=self)

    # ---------- ЗАГРУЗКА ВКЛАДОК ----------
    def _reset_docs_filter(self):
        self.var_d_type.set("Все")
        self.var_d_sup.set("Все")
        self.var_d_from.set("01.01.2026")
        self.var_d_to.set("")
        self.var_d_q.set("")
        self._load_docs()

    def _load_docs(self):
        dt_from = parse_db_date(self.var_d_from.get().strip())
        dt_to = parse_db_date(self.var_d_to.get().strip())
        d_type = self.doc_type_filter_map.get(self.var_d_type.get(), "ALL")
        rows = ue.fetch_documents(
            date_from=dt_from,
            date_to=dt_to,
            doc_type=d_type,
            supplier=self.var_d_sup.get(),
            search=self.var_d_q.get().strip(),
            limit=3000,
        )
        self.docs_rows = rows
        prev_id = str(self.current_doc_id) if self.current_doc_id else None
        self.tree_docs.delete(*self.tree_docs.get_children())

        for idx, r in enumerate(rows):
            did = str(r["id"])
            is_p = bool(r.get("is_posted"))
            vid = clean_str(r.get("legacy_vid")) or ue.DOC_TYPE_TO_VID.get(r.get("doc_type"), "")
            fcnt = int(r.get("files_cnt") or 0)
            tag = "draft" if not is_p else ("inv" if r.get("doc_type") == "INV" else ("even" if idx % 2 == 0 else "odd"))
            self.tree_docs.insert(
                "", tk.END, iid=did, tags=(tag,),
                values=(
                    "✓" if is_p else "—",
                    format_date_obj(parse_db_date(r.get("doc_date"))),
                    clean_str(r.get("doc_num")) or clean_str(r.get("legacy_doc_key")),
                    vid,
                    clean_str(r.get("supplier_name")),
                    int(r.get("lines_cnt") or 0),
                    _fmt_f(r.get("total_sum"), 2),
                    f"📎 {fcnt}" if fcnt else "",
                    clean_str(r.get("comment")),
                ),
            )

        if prev_id and self.tree_docs.exists(prev_id):
            self.tree_docs.selection_set(prev_id)
            self._on_doc_selected()
        elif rows:
            first_id = str(rows[0]["id"])
            self.tree_docs.selection_set(first_id)
            self._on_doc_selected()
        else:
            self.current_doc_id = None
            self.current_doc_bundle = None
            self.tree_doc_items.delete(*self.tree_doc_items.get_children())
            self.lbl_doc_hdr.configure(text="Нет документов по фильтру")
            self.btn_open_scan.configure(text="👁 Открыть скан (0)")

        self.lbl_status.configure(text=f"Документов в журнале: {len(rows)}")

    def _on_doc_selected(self):
        sel = self.tree_docs.selection()
        if not sel:
            return
        doc_id = int(sel[0])
        self.current_doc_id = doc_id
        bundle = ue.fetch_document_with_items(doc_id)
        self.current_doc_bundle = bundle
        self.tree_doc_items.delete(*self.tree_doc_items.get_children())
        if not bundle:
            return

        doc = bundle["doc"]
        items = bundle["items"]
        files = bundle["files"]
        tot = sum(ue._to_float(i.get("line_sum"), 0.0) for i in items)
        st_txt = "Проведен" if doc.get("is_posted") else "ЧЕРНОВИК"
        vid = clean_str(doc.get("legacy_vid")) or ue.DOC_TYPE_TO_VID.get(doc.get("doc_type"), "")
        self.lbl_doc_hdr.configure(
            text=f"Накладная: {clean_str(doc.get('doc_num'))} от {format_date_obj(parse_db_date(doc.get('doc_date')))}  "
                 f"[{vid} | {st_txt}]  Поставщик: {clean_str(doc.get('supplier_name')) or '—'}  "
                 f"|  Строк: {len(items)}  |  Сумма: {_fmt_f(tot, 2)} руб."
        )
        self.btn_open_scan.configure(text=f"👁 Открыть скан ({len(files)})")

        for it in items:
            self.tree_doc_items.insert(
                "", tk.END,
                values=(
                    clean_str(it.get("matart")),
                    clean_str(it.get("matname")),
                    clean_str(it.get("matcolor")),
                    clean_str(it.get("edizm")),
                    f"{ue._to_float(it.get('vat_coef'), 1.0):g}",
                    _fmt_f(it.get("price"), 2),
                    _fmt_f(it.get("price_vat"), 2),
                    _fmt_f(it.get("qty"), 2),
                    _fmt_f(it.get("line_sum"), 2),
                    clean_str(it.get("art_1c")),
                    clean_str(it.get("loc_code")),
                ),
            )

    def _load_balance(self):
        grp_map = {"Все": "ALL", "Длинномер": "DLINNOMER", "Штучка": "SHTUCHKA"}
        dt_to = parse_db_date(self.var_b_to.get().strip())
        res = ue.fetch_stock_balance(
            date_to=dt_to,
            search=self.var_b_q.get().strip(),
            group_filter=grp_map.get(self.var_b_grp.get(), "ALL"),
            only_nonzero=self.var_b_nonzero.get(),
            only_negative=self.var_b_neg.get(),
            include_999=self.var_b_999.get(),
        )
        self.balance_rows = res["rows"]
        self._render_balance_tree()

    def _sort_balance(self, col_id):
        if self.bal_sort_col == col_id:
            self.bal_sort_desc = not self.bal_sort_desc
        else:
            self.bal_sort_col = col_id
            self.bal_sort_desc = col_id in ("end_sum", "end_qty", "in_sum", "out_sum")
        self._render_balance_tree()

    def _render_balance_tree(self):
        for cid, title, _, _, _ in self.BAL_COLS:
            arr = (" ▼" if self.bal_sort_desc else " ▲") if cid == self.bal_sort_col else ""
            self.tree_bal.heading(cid, text=title + arr)

        num_cols = {"cena2", "start_qty", "start_sum", "in_qty", "in_sum", "out_qty", "out_sum", "end_qty", "end_sum"}
        if self.bal_sort_col in num_cols:
            ordered = sorted(self.balance_rows, key=lambda x: float(x.get(self.bal_sort_col) or 0.0), reverse=self.bal_sort_desc)
        else:
            ordered = sorted(self.balance_rows, key=lambda x: _natural_key(x.get(self.bal_sort_col)), reverse=self.bal_sort_desc)

        self.tree_bal.delete(*self.tree_bal.get_children())
        s_start = s_in = s_out = s_end = 0.0
        neg_cnt = 0
        for idx, r in enumerate(ordered):
            s_start += r["start_sum"]
            s_in += r["in_sum"]
            s_out += r["out_sum"]
            s_end += r["end_sum"]
            is_neg = r["end_qty"] < -1e-6
            if is_neg:
                neg_cnt += 1
            tag = "neg" if is_neg else ("even" if idx % 2 == 0 else "odd")
            self.tree_bal.insert(
                "", tk.END, iid=r["matart"], tags=(tag,),
                values=(
                    r["matart"], r["matname"], r["edizm"],
                    _fmt_f(r["cena2"], 2),
                    _fmt_f(r["start_qty"], 2), _fmt_f(r["start_sum"], 2),
                    _fmt_f(r["in_qty"], 2),    _fmt_f(r["in_sum"], 2),
                    _fmt_f(r["out_qty"], 2),   _fmt_f(r["out_sum"], 2),
                    _fmt_f(r["end_qty"], 2),   _fmt_f(r["end_sum"], 2),
                    r["loc_code"],
                ),
            )
        self.lbl_bal_footer.configure(
            text=f"Позиций: {len(ordered)} (в минусе: {neg_cnt})  |  "
                 f"Нач: {_fmt_f(s_start, 2)} ₽  |  Приход: {_fmt_f(s_in, 2)} ₽  |  "
                 f"Расход: {_fmt_f(s_out, 2)} ₽  |  Остаток: {_fmt_f(s_end, 2)} ₽"
        )

    def _load_movements(self):
        dt_from = parse_db_date(self.var_m_from.get().strip())
        dt_to = parse_db_date(self.var_m_to.get().strip())
        rows = ue.fetch_item_movements(
            matart=self.var_m_art.get().strip(),
            supplier=self.var_m_sup.get(),
            date_from=dt_from,
            date_to=dt_to,
            limit=3000,
        )
        self.movement_rows = rows
        self.tree_mov.delete(*self.tree_mov.get_children())
        tot_in_q = tot_out_q = tot_in_s = tot_out_s = 0.0
        for idx, r in enumerate(rows):
            q = ue._to_float(r.get("qty"), 0.0)
            s = ue._to_float(r.get("line_sum"), 0.0)
            if q >= 0:
                tot_in_q += q
                tot_in_s += s
            else:
                tot_out_q += q
                tot_out_s += s
            self.tree_mov.insert(
                "", tk.END, iid=f"{r['doc_id']}_{idx}",
                tags=("in" if q >= 0 else "out",),
                values=(
                    clean_str(r.get("supplier_name")),
                    format_date_obj(parse_db_date(r.get("doc_date"))),
                    clean_str(r.get("doc_key_disp")),
                    clean_str(r.get("matart")),
                    clean_str(r.get("matname")),
                    f"{ue._to_float(r.get('vat_coef'), 1.0):g}",
                    _fmt_f(r.get("price"), 2),
                    _fmt_f(r.get("price_vat"), 2),
                    _fmt_f(q, 2),
                    _fmt_f(s, 2),
                    clean_str(r.get("comment")),
                    clean_str(r.get("vid_disp")),
                ),
            )
        self.lbl_mov_footer.configure(
            text=f"Движений: {len(rows)}  |  Приход: +{_fmt_f(tot_in_q, 2)} ({_fmt_f(tot_in_s, 2)} ₽)  |  "
                 f"Расход: {_fmt_f(tot_out_q, 2)} ({_fmt_f(tot_out_s, 2)} ₽)  |  "
                 f"Сальдо: {_fmt_f(tot_in_q + tot_out_q, 2)} ({_fmt_f(tot_in_s + tot_out_s, 2)} ₽)"
        )

    def _load_remnants(self):
        st = self.rem_st_map.get(self.var_r_st.get(), "AVAILABLE")
        min_l = ue._to_float(self.var_r_minl.get(), 0.0)
        rows = ue.fetch_remnants(status_filter=st, search=self.var_r_q.get().strip(), min_length_mm=min_l)
        self.remnants_rows = rows
        self.tree_rem.delete(*self.tree_rem.get_children())
        tot_m = 0.0
        tot_qty = 0
        for r in rows:
            l_mm = ue._to_float(r.get("length_mm"), 0.0)
            q = int(r.get("qty") or 1)
            tot_m += l_mm * q / 1000.0
            tot_qty += q
            dt_s = r["created_at"].strftime("%d.%m.%Y") if isinstance(r.get("created_at"), datetime) else ""
            self.tree_rem.insert(
                "", tk.END, iid=str(r["id"]),
                values=(
                    clean_str(r.get("barcode")),
                    clean_str(r.get("matart")),
                    clean_str(r.get("matname")),
                    clean_str(r.get("matcolor")),
                    f"{l_mm:.0f}",
                    q,
                    clean_str(r.get("loc_code")),
                    ue.REMNANT_STATUS_LABELS.get(r.get("status"), r.get("status")),
                    r.get("created_raskroi_num") or "",
                    r.get("used_raskroi_num") or "",
                    dt_s,
                ),
            )
        self.lbl_rem_footer.configure(text=f"Обрезков: {tot_qty} шт. ({tot_m:.2f} м.п.)")

    def _load_wms_1c(self):
        self.tree_locs.delete(*self.tree_locs.get_children())
        for loc in ue.fetch_locations():
            self.tree_locs.insert(
                "", tk.END, iid=str(loc["id"]),
                values=(loc["wh_name"], loc["loc_code"], loc["zone"], loc["rack"], loc["shelf"], loc["barcode"]),
            )
        self.tree_map.delete(*self.tree_map.get_children())
        for mp in ue.fetch_supplier_nom_map():
            self.tree_map.insert(
                "", tk.END, iid=str(mp["id"]),
                values=(mp["supplier_name"], mp["ext_code"], mp["ext_name_norm"], mp["nom_matart"], f"{ue._to_float(mp['coef_to_stock'], 1.0):g}"),
            )

    # ================= ДЕЙСТВИЯ ПОЛЬЗОВАТЕЛЯ =================
    def _notify_changed(self):
        if self.on_uchet_changed:
            try:
                self.on_uchet_changed()
            except Exception:
                pass

    def _on_new_doc(self):
        DocEditorDialog(self, on_saved=lambda did: (setattr(self, "current_doc_id", did), self.refresh_all(), self._notify_changed()))

    def _on_edit_selected_doc(self):
        if not self.current_doc_id or not self.current_doc_bundle:
            messagebox.showinfo("Накладная", "Сначала выберите накладную в списке.", parent=self)
            return
        DocEditorDialog(
            self,
            doc_bundle=self.current_doc_bundle,
            on_saved=lambda did: (setattr(self, "current_doc_id", did), self.refresh_all(), self._notify_changed()),
        )

    def _on_toggle_post_doc(self):
        if not self.current_doc_id or not self.current_doc_bundle:
            return
        cur_p = bool(self.current_doc_bundle["doc"].get("is_posted"))
        try:
            ue.set_document_posted(self.current_doc_id, not cur_p)
            self.refresh_all()
            self._notify_changed()
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e), parent=self)

    def _on_delete_selected_doc(self):
        if not self.current_doc_id or not self.current_doc_bundle:
            return
        dnum = clean_str(self.current_doc_bundle["doc"].get("doc_num"))
        if not messagebox.askyesno("Удаление накладной", f"Удалить накладную «{dnum}» и все её строки?", parent=self):
            return
        try:
            ue.delete_document(self.current_doc_id)
            self.current_doc_id = None
            self.refresh_all()
            self._notify_changed()
        except Exception as e:
            messagebox.showerror("Ошибка удаления", str(e), parent=self)

    def _on_attach_scan(self):
        if not self.current_doc_id:
            messagebox.showwarning("Скан", "Сначала выберите накладную в журнале.", parent=self)
            return
        fpath = filedialog.askopenfilename(
            parent=self,
            title="Выберите скан или PDF накладной",
            filetypes=[("Сканы и PDF", "*.pdf *.jpg *.jpeg *.png *.tif *.tiff"), ("Все файлы", "*.*")],
        )
        if not fpath:
            return
        try:
            res = ue.attach_file_to_doc(self.current_doc_id, fpath)
            dup = res.get("duplicate_of")
            dup_msg = ""
            if dup:
                dup_msg = f"\n\n⚠ Внимание: такой же файл (SHA-256) уже прикреплён к док. {dup.get('doc_num')} от {format_date_obj(parse_db_date(dup.get('doc_date')))}."
            self.refresh_all()
            messagebox.showinfo("Скан прикреплён", f"✅ Файл сохранён в архив:\n{res['rel_path']}{dup_msg}", parent=self)
        except Exception as e:
            messagebox.showerror("Ошибка прикрепления скана", str(e), parent=self)

    def _on_open_scan(self):
        if not self.current_doc_bundle:
            return
        files = self.current_doc_bundle.get("files") or []
        if not files:
            messagebox.showinfo("Сканы", "К этой накладной ещё не прикреплено ни одного скана.", parent=self)
            return
        target = files[-1]
        abs_p = ue.resolve_doc_file_path(target["rel_path"])
        try:
            _open_file_os(abs_p)
        except Exception as e:
            messagebox.showerror("Ошибка открытия файла", f"{e}\nПуть: {abs_p}", parent=self)

    def _jump_from_balance_to_movements(self):
        sel = self.tree_bal.selection()
        if not sel:
            return
        art = sel[0]
        self.var_m_art.set(art)
        self.notebook.select(2)
        self._load_movements()

    def _jump_from_doc_item_to_movements(self):
        sel = self.tree_doc_items.selection()
        if not sel:
            return
        vals = self.tree_doc_items.item(sel[0], "values")
        if vals:
            self.var_m_art.set(vals[0])
            self.notebook.select(2)
            self._load_movements()

    def _open_doc_from_movement(self):
        sel = self.tree_mov.selection()
        if not sel:
            return
        doc_id = int(sel[0].split("_")[0])
        self.current_doc_id = doc_id
        self.notebook.select(0)
        if self.tree_docs.exists(str(doc_id)):
            self.tree_docs.selection_set(str(doc_id))
            self.tree_docs.see(str(doc_id))
        self._on_doc_selected()

    def _on_writeoff_svod_dialog(self):
        from svod_engine import fetch_saved_svods_summary
        try:
            svods = fetch_saved_svods_summary()
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e), parent=self)
            return
        if not svods:
            messagebox.showinfo("Сводные", "Нет сформированных сводных.", parent=self)
            return

        dlg = tk.Toplevel(self)
        dlg.title("Списать Сводную в цех")
        dlg.geometry("420x190")
        dlg.transient(self)
        dlg.grab_set()

        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frm, text="Выберите Сводную для списания в цех (9-№ / 0):").pack(anchor=tk.W)
        labels = [f"№ {s['svod_num']}  ({s['orders_cnt']} зак., {s['items_cnt']} поз.)" for s in svods]
        lbl_to_n = {lbl: s["svod_num"] for lbl, s in zip(labels, svods)}
        var_s = tk.StringVar(value=labels[0])
        ttk.Combobox(frm, textvariable=var_s, values=labels, state="readonly", width=36).pack(fill=tk.X, pady=6)

        row_d = ttk.Frame(frm)
        row_d.pack(fill=tk.X, pady=4)
        ttk.Label(row_d, text="Дата списания:").pack(side=tk.LEFT)
        var_dt = tk.StringVar(value=format_date_obj(date.today()))
        ttk.Entry(row_d, textvariable=var_dt, width=14).pack(side=tk.LEFT, padx=8)

        def _do():
            s_num = lbl_to_n[var_s.get()]
            dt = parse_db_date(var_dt.get().strip())
            if not dt:
                messagebox.showwarning("Дата", "Некорректная дата.", parent=dlg)
                return
            try:
                res = ue.writeoff_svod_to_shop(s_num, doc_date=dt)
            except Exception as exc:
                messagebox.showerror("Ошибка списания", str(exc), parent=dlg)
                return
            dlg.destroy()
            self.current_doc_id = res["doc_id"]
            self.refresh_all()
            self._notify_changed()
            messagebox.showinfo(
                "Сводная списана",
                f"✅ Проведена накладная {res['doc_num']}.\nПозиций: {res['items_cnt']} | Сумма: {_fmt_f(res['total_sum'], 2)} ₽\n"
                f"Этап [4] Списан в таблице «Заказы» отмечен зелёным.",
                parent=self,
            )

        btn_b = ttk.Frame(frm)
        btn_b.pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 0))
        ttk.Button(btn_b, text="Отмена", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btn_b, text="✅ Списать в цех", command=_do).pack(side=tk.RIGHT)

    def _on_inventory_dialog(self):
        inv_docs = ue.fetch_documents(doc_type="INV", limit=50)
        cutoff = ue.get_active_inventory_cutoff()

        dlg = tk.Toplevel(self)
        dlg.title("Точка отсчёта инвентаризации (даты инвентар)")
        dlg.geometry("500x230")
        dlg.transient(self)
        dlg.grab_set()

        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frm, text="Дата начала отсчёта остатков (ДД.ММ.ГГГГ):").pack(anchor=tk.W)
        init_dt = format_date_obj(parse_db_date(cutoff["cutoff_date"])) if (cutoff and cutoff.get("cutoff_date")) else "01.09.2026"
        var_dt = tk.StringVar(value=init_dt)
        ttk.Entry(frm, textvariable=var_dt, width=16).pack(anchor=tk.W, pady=(4, 10))

        ttk.Label(frm, text="Документ инвентаризации с начальными остатками:").pack(anchor=tk.W)
        inv_map = {"(Без привязки к документу)": None}
        cur_lbl = "(Без привязки к документу)"
        for d in inv_docs:
            lbl = f"#{d['id']} | {clean_str(d.get('doc_num'))} ({format_date_obj(parse_db_date(d.get('doc_date')))}) — {clean_str(d.get('comment'))}"
            inv_map[lbl] = int(d["id"])
            if cutoff and cutoff.get("inv_doc_id") and int(cutoff["inv_doc_id"]) == int(d["id"]):
                cur_lbl = lbl
        var_doc = tk.StringVar(value=cur_lbl)
        ttk.Combobox(frm, textvariable=var_doc, values=list(inv_map.keys()), state="readonly").pack(fill=tk.X, pady=(4, 10))

        def _save_inv():
            dt = parse_db_date(var_dt.get().strip())
            if not dt:
                messagebox.showwarning("Дата", "Укажите дату в формате ДД.ММ.ГГГГ.", parent=dlg)
                return
            try:
                ue.set_inventory_cutoff(dt, inv_doc_id=inv_map.get(var_doc.get()), comment="Настройка в Учете")
            except Exception as exc:
                messagebox.showerror("Ошибка БД", str(exc), parent=dlg)
                return
            dlg.destroy()
            self.refresh_all()

        btn_b = ttk.Frame(frm)
        btn_b.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(btn_b, text="Отмена", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btn_b, text="💾 Сохранить", command=_save_inv).pack(side=tk.RIGHT)

    def _on_import_dialog(self):
        if self._busy_import:
            return
        dlg = tk.Toplevel(self)
        dlg.title("Импорт истории Учета за 2026 год")
        dlg.geometry("500x260")
        dlg.transient(self)
        dlg.grab_set()

        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frm,
            text="Перенос накладных, позиций и даты инвентаризации в MySQL (CCALC.ACC_*):",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor=tk.W, pady=(0, 8))

        r1 = ttk.Frame(frm)
        r1.pack(fill=tk.X, pady=4)
        ttk.Label(r1, text="Начиная с даты:").pack(side=tk.LEFT)
        var_since = tk.StringVar(value="01.01.2026")
        ttk.Entry(r1, textvariable=var_since, width=13).pack(side=tk.LEFT, padx=8)

        var_overwrite = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frm, text="Перезаписать ранее импортированные накладные (по ключу заявки)", variable=var_overwrite
        ).pack(anchor=tk.W, pady=6)

        def _start_access():
            dt = parse_db_date(var_since.get().strip())
            if not dt:
                messagebox.showwarning("Дата", "Укажите дату ДД.ММ.ГГГГ.", parent=dlg)
                return
            dlg.destroy()
            self._run_import_worker(mode="access", min_date=dt, overwrite=var_overwrite.get())

        def _start_excel():
            dt = parse_db_date(var_since.get().strip())
            if not dt:
                messagebox.showwarning("Дата", "Укажите дату ДД.ММ.ГГГГ.", parent=dlg)
                return
            f_hdr = filedialog.askopenfilename(parent=dlg, title="1/3: Выберите «ПРИХОД накладные.xlsx»", filetypes=[("Excel", "*.xlsx")])
            if not f_hdr:
                return
            f_pos = filedialog.askopenfilename(parent=dlg, title="2/3: Выберите «ПРИХОД.xlsx»", filetypes=[("Excel", "*.xlsx")])
            if not f_pos:
                return
            f_inv = filedialog.askopenfilename(parent=dlg, title="3/3: Выберите «даты инвентар.xlsx» (или Отмена)", filetypes=[("Excel", "*.xlsx")])
            dlg.destroy()
            self._run_import_worker(
                mode="excel", min_date=dt, overwrite=var_overwrite.get(),
                paths=(f_hdr, f_pos, f_inv or None),
            )

        ttk.Button(frm, text="📥 Загрузить напрямую из УЧЕТ.mdb (рекомендуется)", command=_start_access).pack(fill=tk.X, pady=(10, 4))
        ttk.Button(frm, text="📊 Загрузить из Excel-выгрузок (ПРИХОД накладные / ПРИХОД / даты инвентар)", command=_start_excel).pack(fill=tk.X, pady=4)
        ttk.Button(frm, text="Отмена", command=dlg.destroy).pack(side=tk.RIGHT, pady=(10, 0))

    def _run_import_worker(self, mode, min_date, overwrite, paths=None):
        self._busy_import = True
        self.btn_import_mdb.configure(state=tk.DISABLED, text="⏳ Импорт...")
        self.lbl_status.configure(text="Запуск импорта истории Учета...")

        def _cb(msg):
            self.after(0, lambda m=msg: self.lbl_status.configure(text=m) if self.winfo_exists() else None)

        def _worker():
            try:
                if mode == "access":
                    res = ue.import_uchet_from_access(min_date=min_date, overwrite_existing=overwrite, progress_cb=_cb)
                else:
                    res = ue.import_uchet_from_excel_files(
                        paths[0], paths[1], paths[2], min_date=min_date, overwrite_existing=overwrite, progress_cb=_cb
                    )
                self.after(0, lambda r=res: self._on_import_done(r, None))
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_import_done(None, e))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_import_done(self, res, err):
        self._busy_import = False
        if not self.winfo_exists():
            return
        self.btn_import_mdb.configure(state=tk.NORMAL, text="📥 Импорт из УЧЕТ.mdb (2026)")
        if err:
            self.lbl_status.configure(text=f"❌ Ошибка импорта: {err}")
            messagebox.showerror("Ошибка импорта Учета", str(err), parent=self)
            return
        self.refresh_all()
        self._notify_changed()
        messagebox.showinfo(
            "Импорт завершён",
            f"✅ История Учета перенесена в MySQL:\n"
            f"• Новых накладных: {res['docs_inserted']}\n"
            f"• Обновлено: {res['docs_updated']} | Пропущено: {res['docs_skipped']}\n"
            f"• Загружено строк позиций: {res['items_inserted']}\n"
            f"• Инвентаризация: {res['inv_cutoff_date'] or '—'} ({res['inv_key'] or '—'})",
            parent=self,
        )

    def _on_add_remnant_dialog(self):
        nom_cat = ue.fetch_nom_catalog()
        locs = ue.fetch_locations()
        loc_map = {"(Без ячейки)": None}
        for l in locs:
            loc_map[f"{l['loc_code']} ({l['wh_name']})"] = int(l["id"])

        dlg = tk.Toplevel(self)
        dlg.title("Добавить деловой обрезок на склад")
        dlg.geometry("460x290")
        dlg.transient(self)
        dlg.grab_set()

        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        var_art = tk.StringVar()
        var_name = tk.StringVar()
        var_col = tk.StringVar()
        var_len = tk.StringVar(value="1500")
        var_qty = tk.StringVar(value="1")
        var_loc = tk.StringVar(value="(Без ячейки)")

        def _pick():
            def _on_p(nm):
                var_art.set(nm["matart"])
                var_name.set(nm["matname"])
                var_col.set(nm["matcolor"])
            NomPickerDialog(dlg, nom_cat, on_pick=_on_p)

        r0 = ttk.Frame(frm); r0.pack(fill=tk.X, pady=3)
        ttk.Label(r0, text="Артикул:", width=13).pack(side=tk.LEFT)
        ttk.Entry(r0, textvariable=var_art, width=20).pack(side=tk.LEFT, padx=4)
        ttk.Button(r0, text="NOM...", command=_pick).pack(side=tk.LEFT)

        for lbl_t, var_t in (("Наименование:", var_name), ("Цвет:", var_col), ("Длина (мм):", var_len), ("Кол-во (шт):", var_qty)):
            rf = ttk.Frame(frm); rf.pack(fill=tk.X, pady=3)
            ttk.Label(rf, text=lbl_t, width=13).pack(side=tk.LEFT)
            ttk.Entry(rf, textvariable=var_t).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)

        rl = ttk.Frame(frm); rl.pack(fill=tk.X, pady=3)
        ttk.Label(rl, text="Ячейка:", width=13).pack(side=tk.LEFT)
        ttk.Combobox(rl, textvariable=var_loc, values=list(loc_map.keys()), state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)

        def _save_r():
            try:
                res = ue.add_remnant(
                    var_art.get(), var_name.get(), var_col.get(),
                    ue._to_float(var_len.get(), 0.0), int(ue._to_float(var_qty.get(), 1)),
                    location_id=loc_map.get(var_loc.get()),
                )
            except Exception as exc:
                messagebox.showerror("Ошибка", str(exc), parent=dlg)
                return
            dlg.destroy()
            self._load_remnants()
            self.lbl_status.configure(text=f"✅ Добавлен обрезок {res['barcode']}")

        bb = ttk.Frame(frm); bb.pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 0))
        ttk.Button(bb, text="Отмена", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bb, text="💾 Добавить", command=_save_r).pack(side=tk.RIGHT)

    def _on_change_remnant_status(self, new_st):
        sel = self.tree_rem.selection()
        if not sel:
            return
        try:
            ue.update_remnant_status(int(sel[0]), new_st)
            self._load_remnants()
        except Exception as e:
            messagebox.showerror("Ошибка", str(e), parent=self)

    def _on_add_location_dialog(self):
        whs = ue.fetch_warehouses()
        wh_map = {f"{w['name']} ({w['code']})": int(w["id"]) for w in whs}

        dlg = tk.Toplevel(self)
        dlg.title("Новая адресная ячейка (WMS / ТСД)")
        dlg.geometry("420x260")
        dlg.transient(self)
        dlg.grab_set()
        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        var_wh = tk.StringVar(value=next(iter(wh_map.keys())))
        var_code = tk.StringVar()
        var_zone = tk.StringVar()
        var_rack = tk.StringVar()
        var_shelf = tk.StringVar()

        r0 = ttk.Frame(frm); r0.pack(fill=tk.X, pady=3)
        ttk.Label(r0, text="Склад:", width=12).pack(side=tk.LEFT)
        ttk.Combobox(r0, textvariable=var_wh, values=list(wh_map.keys()), state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True)

        for lt, vt in (("Код ячейки:", var_code), ("Зона:", var_zone), ("Стеллаж:", var_rack), ("Полка:", var_shelf)):
            rf = ttk.Frame(frm); rf.pack(fill=tk.X, pady=3)
            ttk.Label(rf, text=lt, width=12).pack(side=tk.LEFT)
            ttk.Entry(rf, textvariable=vt).pack(side=tk.LEFT, fill=tk.X, expand=True)

        def _save_l():
            try:
                ue.add_location(wh_map[var_wh.get()], var_code.get(), var_zone.get(), var_rack.get(), var_shelf.get())
            except Exception as exc:
                messagebox.showerror("Ошибка", str(exc), parent=dlg)
                return
            dlg.destroy()
            self._load_wms_1c()

        bb = ttk.Frame(frm); bb.pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 0))
        ttk.Button(bb, text="Отмена", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bb, text="💾 Сохранить", command=_save_l).pack(side=tk.RIGHT)

    def _on_add_supplier_map_dialog(self):
        nom_cat = ue.fetch_nom_catalog()
        dlg = tk.Toplevel(self)
        dlg.title("Сопоставление артикула поставщика / 1С → NOM")
        dlg.geometry("460x260")
        dlg.transient(self)
        dlg.grab_set()
        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        var_sup = tk.StringVar()
        var_ext = tk.StringVar()
        var_ename = tk.StringVar()
        var_art = tk.StringVar()
        var_coef = tk.StringVar(value="1")

        for lt, vt in (("Поставщик:", var_sup), ("Внеш. артикул:", var_ext), ("Внеш. наим.:", var_ename)):
            rf = ttk.Frame(frm); rf.pack(fill=tk.X, pady=3)
            ttk.Label(rf, text=lt, width=14).pack(side=tk.LEFT)
            ttk.Entry(rf, textvariable=vt).pack(side=tk.LEFT, fill=tk.X, expand=True)

        r4 = ttk.Frame(frm); r4.pack(fill=tk.X, pady=3)
        ttk.Label(r4, text="MATART (NOM):", width=14).pack(side=tk.LEFT)
        ttk.Entry(r4, textvariable=var_art, width=18).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(r4, text="NOM...", command=lambda: NomPickerDialog(dlg, nom_cat, on_pick=lambda n: var_art.set(n["matart"]))).pack(side=tk.LEFT)

        r5 = ttk.Frame(frm); r5.pack(fill=tk.X, pady=3)
        ttk.Label(r5, text="Коэф. пересч.:", width=14).pack(side=tk.LEFT)
        ttk.Entry(r5, textvariable=var_coef, width=10).pack(side=tk.LEFT)

        def _save_m():
            try:
                ue.save_supplier_nom_map(var_sup.get(), var_ext.get(), var_ename.get(), var_art.get(), ue._to_float(var_coef.get(), 1.0))
            except Exception as exc:
                messagebox.showerror("Ошибка", str(exc), parent=dlg)
                return
            dlg.destroy()
            self._load_wms_1c()

        bb = ttk.Frame(frm); bb.pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 0))
        ttk.Button(bb, text="Отмена", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bb, text="💾 Сохранить", command=_save_m).pack(side=tk.RIGHT)

    def _on_import_1c_excel(self):
        fpath = filedialog.askopenfilename(
            parent=self,
            title="Выберите Excel-накладную (1С / поставщик)",
            filetypes=[("Excel файлы", "*.xlsx")],
        )
        if not fpath:
            return
        try:
            items = ue.parse_1c_excel_invoice(fpath)
        except Exception as e:
            messagebox.showerror("Ошибка разбора Excel", str(e), parent=self)
            return
        if not items:
            messagebox.showinfo("Excel", "В файле не найдено товарных строк.", parent=self)
            return
        unmatched = sum(1 for x in items if not x.get("matched"))
        init_doc = {
            "doc_type": "IN",
            "doc_date": date.today(),
            "comment": f"Импорт Excel: {os.path.basename(fpath)}" + (f" (не сопоставлено: {unmatched})" if unmatched else ""),
            "source_type": "1C",
            "is_posted": 0 if unmatched else 1,
        }
        DocEditorDialog(
            self,
            initial_doc=init_doc,
            initial_items=[x for x in items if x.get("matart")],
            on_saved=lambda did: (setattr(self, "current_doc_id", did), self.refresh_all(), self._notify_changed()),
        )
        if unmatched:
            messagebox.showwarning(
                "Несопоставленные позиции",
                f"Из {len(items)} строк файла {unmatched} не найдены в CCALC.NOM / словаре соответствий.\n"
                f"Добавьте их в «Сопоставить артикул» на вкладке «Ячейки / ТСД / 1С».",
                parent=self,
            )

    def _on_export_balance_excel(self):
        if not self.balance_rows:
            messagebox.showinfo("Экспорт", "Таблица остатков пуста.", parent=self)
            return
        fp = filedialog.asksaveasfilename(
            parent=self, title="Выгрузить остатки в Excel", defaultextension=".xlsx",
            initialfile=f"Остатки_{date.today():%Y%m%d}.xlsx", filetypes=[("Excel", "*.xlsx")],
        )
        if not fp:
            return
        try:
            ue.export_stock_balance_to_excel(self.balance_rows, fp)
            messagebox.showinfo("Готово", f"Остатки сохранены:\n{fp}", parent=self)
        except Exception as e:
            messagebox.showerror("Ошибка экспорта", str(e), parent=self)

    def _on_export_movements_excel(self):
        if not self.movement_rows:
            messagebox.showinfo("Экспорт", "Таблица движений пуста.", parent=self)
            return
        fp = filedialog.asksaveasfilename(
            parent=self, title="Выгрузить «Что и когда» в Excel", defaultextension=".xlsx",
            initialfile=f"Что_и_когда_{date.today():%Y%m%d}.xlsx", filetypes=[("Excel", "*.xlsx")],
        )
        if not fp:
            return
        try:
            ue.export_movements_to_excel(self.movement_rows, fp)
            messagebox.showinfo("Готово", f"Отчёт сохранён:\n{fp}", parent=self)
        except Exception as e:
            messagebox.showerror("Ошибка экспорта", str(e), parent=self)
