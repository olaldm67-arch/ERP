# -*- coding: utf-8 -*-
"""
Модуль 6: screen_cnc.py (v5.8)
Визуальный экран раздела «ЧПУ» (CNCFrame) + интерактивный редактор работ на профиле
и диалоги привязки шаблонов профиля (13-значный код STURTZ / 6-значный PRGNR RAPID)
с синхронизацией через таблицу MySQL `CCALC`.`PROFILE_PARAMS`.
"""

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from config_db import SRC_DB, connect_db
from cnc_engine import (
    TEMPLATE_PROFILES,
    TEMP_PROFILE_TABLE,
    WORK_NAMES,
    LOCATION_MEANING,
    load_temp_profile_table,
    save_temp_profile_table,
    register_profile_mapping,
    delete_profile_mapping,
    suggest_template_for_article,
    BarcodeManager,
    fetch_raskroi_data_for_cnc,
    generate_cnc_from_raskroi_rows
)

WORK_COLORS = {
    '0101': '#E53935',  # Красный — Фреза 12 мм
    '0201': '#1E88E5',  # Синий — Дренаж наружу вниз
    '0301': '#8E24AA',  # Фиолетовый — Разметка T пластик
    '0999': '#43A047',  # Зелёный — Фрез. под резину (рама/импост)
    '1101': '#00ACC1',  # Голубой — Дренаж фальца 45°
    '1331': '#6D4C41',  # Коричневый — Разметка T металл
    '1601': '#00897B',  # Бирюзовый — Дренаж фальца створки под 45°
    '1801': '#3949AB',  # Индиго — Дренаж наружу
    '1803': '#26A69A',  # Мятный — Вентиляция фальца
    '1804': '#66BB6A',  # Светло-зелёный — Фрез. под резину (створка)
    '1901': '#FB8C00',  # Оранжевый — Фрез. 3 отв. под ручку
    '4401': '#546E7A',  # Серо-синий — Шуруповёрт
    '4501': '#D81B60',  # Малиновый — Сверление под крепёж
}


class ProfilePromptDialog(tk.Toplevel):
    """
    Диалоговое окно привязки новых артикулов профиля (MATART) к шаблонным кодам
    станков STURTZ (13 знаков) и RAPID (PRGNR 6 знаков).
    """
    def __init__(self, master, unknown_dict):
        super().__init__(master)
        self.title("Назначение шаблонов ЧПУ (STURTZ / RAPID) для новых профилей")
        self.geometry("920x500")
        self.minsize(800, 380)
        self.transient(master)
        self.grab_set()

        self.unknown_dict = unknown_dict
        self.confirmed = False
        self.combo_vars = {}

        self.template_choices = [
            f"{code} | {info['type'].upper():<8} | PRG:{info['prgnr']} | {info['name']}"
            for code, info in TEMPLATE_PROFILES.items()
        ]

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)
        self.wait_window(self)

    def _build_ui(self):
        header = tk.Frame(self, bg="#1565C0", padx=12, pady=8)
        header.pack(side='top', fill='x')
        tk.Label(
            header,
            text="Обнаружены профили из базы RASKROI, для которых не задан шаблон станка ЧПУ",
            font=("Segoe UI", 10, "bold"), bg="#1565C0", fg="white"
        ).pack(anchor='w')
        tk.Label(
            header,
            text="Выберите соответствующий шаблон STURTZ (13 знаков) / RAPID (PRGNR). Выбор сохранится в БД MySQL.",
            font=("Segoe UI", 9), bg="#1565C0", fg="#E3F2FD"
        ).pack(anchor='w')

        mid = tk.Frame(self, padx=12, pady=10)
        mid.pack(fill='both', expand=True)

        canvas = tk.Canvas(mid, highlightthickness=0)
        vsb = ttk.Scrollbar(mid, orient='vertical', command=canvas.yview)
        scroll_frame = tk.Frame(canvas)
        scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=vsb.set)
        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        headers = ["Артикул (MATART)", "Наименование в базе", "Деталей", "Шаблон станка STURTZ / RAPID"]
        widths = [20, 28, 10, 50]
        for col, (text, w) in enumerate(zip(headers, widths)):
            tk.Label(
                scroll_frame, text=text, font=("Segoe UI", 9, "bold"),
                bg="#CFD8DC", relief='ridge', width=w, padx=6, pady=5, anchor='w'
            ).grid(row=0, column=col, sticky='nsew', padx=1, pady=1)

        for row_idx, (art, info) in enumerate(sorted(self.unknown_dict.items()), start=1):
            bg = "#FFFFFF" if row_idx % 2 == 1 else "#F5F7F9"
            desc = info.get('desc', '')
            ptype = info.get('ptype', 1)

            tk.Label(scroll_frame, text=art, font=("Consolas", 10, "bold"),
                     bg=bg, fg="#D84315", padx=6, pady=5, anchor='w').grid(row=row_idx, column=0, sticky='nsew')
            tk.Label(scroll_frame, text=desc or "—", font=("Segoe UI", 9),
                     bg=bg, fg="#37474F", padx=6, pady=5, anchor='w').grid(row=row_idx, column=1, sticky='nsew')
            tk.Label(scroll_frame, text=str(info.get('ktn', 0)), font=("Segoe UI", 9),
                     bg=bg, padx=6, pady=5, anchor='center').grid(row=row_idx, column=2, sticky='nsew')

            suggested_code = suggest_template_for_article(art, desc, ptype)
            default_choice = self.template_choices[0]
            for ch in self.template_choices:
                if ch.startswith(suggested_code):
                    default_choice = ch
                    break

            var = tk.StringVar(value=default_choice)
            self.combo_vars[art] = (var, desc)
            cb = ttk.Combobox(scroll_frame, textvariable=var, values=self.template_choices,
                              width=50, state="readonly", font=("Consolas", 9))
            cb.grid(row=row_idx, column=3, sticky='we', padx=6, pady=4)

        bottom = tk.Frame(self, bg="#ECEFF1", padx=12, pady=8)
        bottom.pack(side='bottom', fill='x')
        tk.Button(bottom, text="Отмена", command=self._on_cancel, width=12).pack(side='right', padx=4)
        tk.Button(
            bottom, text="✅ Сохранить соответствие и продолжить",
            command=self._on_confirm, bg="#2E7D32", fg="white", font=("Segoe UI", 9, "bold"), padx=10
        ).pack(side='right', padx=6)

    def _on_confirm(self):
        for art, (var, desc) in self.combo_vars.items():
            template_code = var.get().split('|')[0].strip()
            register_profile_mapping(art, template_code, desc=desc, save_disk=False, save_db=True)
        save_temp_profile_table()
        self.confirmed = True
        self.destroy()

    def _on_cancel(self):
        self.confirmed = False
        self.destroy()


class TempProfileTableViewer(tk.Toplevel):
    """Окно просмотра и редактирования таблицы соответствия профилей MATART -> STURTZ/RAPID."""
    def __init__(self, master, on_changed=None):
        super().__init__(master)
        self.title("Таблица соответствия профилей ЧПУ (MATART → STURTZ 13 зн. / RAPID PRGNR)")
        self.geometry("940x500")
        self.transient(master)
        self.on_changed = on_changed

        load_temp_profile_table(load_db=True)
        self.template_choices = [
            f"{code} | {info['type'].upper():<8} | PRG:{info['prgnr']} | {info['name']}"
            for code, info in TEMPLATE_PROFILES.items()
        ]
        self._build_ui()
        self._populate()

    def _build_ui(self):
        add_box = tk.LabelFrame(self, text="Добавить / Изменить привязку артикула MATART", padx=8, pady=6)
        add_box.pack(side='top', fill='x', padx=10, pady=8)

        tk.Label(add_box, text="Артикул MATART:").pack(side='left', padx=2)
        self.new_art_var = tk.StringVar()
        tk.Entry(add_box, textvariable=self.new_art_var, width=18, font=("Consolas", 10)).pack(side='left', padx=4)

        tk.Label(add_box, text="Шаблон ЧПУ:").pack(side='left', padx=4)
        self.new_tpl_var = tk.StringVar(value=self.template_choices[0])
        ttk.Combobox(add_box, textvariable=self.new_tpl_var, values=self.template_choices,
                     width=46, state="readonly", font=("Consolas", 9)).pack(side='left', padx=4)

        tk.Button(add_box, text="💾 Сохранить", command=self.add_or_update,
                  bg="#1976D2", fg="white", font=("Segoe UI", 9, "bold")).pack(side='left', padx=6)

        table_frame = tk.Frame(self, padx=10, pady=4)
        table_frame.pack(fill='both', expand=True)

        cols = ('article', 'template_code', 'type', 'prgnr', 'template_name', 'desc')
        self.tree = ttk.Treeview(table_frame, columns=cols, show='headings')
        self.tree.heading('article', text='Артикул MATART')
        self.tree.heading('template_code', text='Код STURTZ (13 зн.)')
        self.tree.heading('type', text='Тип профиля')
        self.tree.heading('prgnr', text='RAPID PRGNR')
        self.tree.heading('template_name', text='Шаблон станка')
        self.tree.heading('desc', text='Описание')

        self.tree.column('article', width=140)
        self.tree.column('template_code', width=135, anchor='center')
        self.tree.column('type', width=90, anchor='center')
        self.tree.column('prgnr', width=95, anchor='center')
        self.tree.column('template_name', width=220)
        self.tree.column('desc', width=190)

        vsb = ttk.Scrollbar(table_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side='left', fill='both', expand=True)
        vsb.pack(side='right', fill='y')
        self.tree.bind('<<TreeviewSelect>>', self._on_select)

        btn_bar = tk.Frame(self, padx=10, pady=8)
        btn_bar.pack(side='bottom', fill='x')
        tk.Button(btn_bar, text="Удалить выбранное", command=self.delete_selected,
                  bg="#C62828", fg="white").pack(side='left', padx=4)
        tk.Button(btn_bar, text="Закрыть", command=self.destroy, width=12).pack(side='right', padx=4)

    def _populate(self):
        self.tree.delete(*self.tree.get_children())
        for art, info in sorted(TEMP_PROFILE_TABLE.items()):
            self.tree.insert('', 'end', iid=art, values=(
                art, info.get('template_code', ''), info.get('type', ''),
                info.get('prgnr', ''), info.get('template_name', ''), info.get('desc', '')
            ))

    def _on_select(self, _e):
        sel = self.tree.selection()
        if not sel:
            return
        art = sel[0]
        info = TEMP_PROFILE_TABLE.get(art, {})
        self.new_art_var.set(art)
        tcode = info.get('template_code', '')
        for ch in self.template_choices:
            if ch.startswith(tcode):
                self.new_tpl_var.set(ch)
                break

    def add_or_update(self):
        art = self.new_art_var.get().strip()
        if not art:
            return
        tcode = self.new_tpl_var.get().split('|')[0].strip()
        old_desc = TEMP_PROFILE_TABLE.get(art, {}).get('desc', '')
        register_profile_mapping(art, tcode, desc=old_desc, save_disk=True, save_db=True)
        self._populate()
        if self.on_changed:
            self.on_changed()

    def delete_selected(self):
        selected = self.tree.selection()
        if not selected:
            return
        for art in selected:
            delete_profile_mapping(art, save_disk=False, save_db=True)
        save_temp_profile_table()
        self._populate()
        if self.on_changed:
            self.on_changed()


class CNCFrame(ttk.Frame):
    """
    Экран раздела «ЧПУ»:
      - Слева: таблица сохраненных раскроев из базы CCALC.RASKROI (№ Раскроя, Дата, Заказы, Хлыстов, Деталей).
      - Вверху: выбор режима выгрузки (STURTZ .sob+.soe / RAPID .ubz / Оба станка сразу),
        папка выгрузки, триггеры примечания (DN, D25, 25D, 2х стор ручка), галочка 4501,
        счетчик штрих-кодов RAPID и кнопка «Таблица профилей ЧПУ».
      - Справа: детальная визуализация работ выбранной заготовки по дорожкам (0101..4501)
        и предпросмотр сформированного машинного кода (.sob / .soe / .ubz).
    """
    def __init__(self, parent, on_back_to_vybor=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        load_temp_profile_table(load_db=False)
        self.barcode_mgr = BarcodeManager()

        self.saved_raskrois = []
        self.current_raskroi_num = None
        self.current_rask_rows = []
        self.current_debug_parts = []
        self.last_sob_text = ""
        self.last_soe_text = ""
        self.last_ubz_text = ""
        self._note_after_id = None

        self._build_ui()

    def _build_ui(self):
        # 1. Верхняя панель управления ЧПУ
        top_bar = ttk.Frame(self, padding=(8, 6))
        top_bar.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            ttk.Button(top_bar, text="← К Выбору заказов", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 8))

        mode_box = ttk.LabelFrame(top_bar, text="Формат выгрузки ЧПУ", padding=(8, 4))
        mode_box.pack(side=tk.LEFT, padx=(0, 8))

        self.var_cnc_mode = tk.StringVar(value="BOTH")
        ttk.Radiobutton(mode_box, text="STURTZ (.sob + .soe)", variable=self.var_cnc_mode,
                        value="STURTZ", command=lambda: self.recalculate_preview(reload_db=False)).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(mode_box, text="RAPID (.ubz)", variable=self.var_cnc_mode,
                        value="RAPID", command=lambda: self.recalculate_preview(reload_db=False)).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(mode_box, text="Оба станка (STURTZ + RAPID)", variable=self.var_cnc_mode,
                        value="BOTH", command=lambda: self.recalculate_preview(reload_db=False)).pack(side=tk.LEFT, padx=4)

        opt_box = ttk.LabelFrame(top_bar, text="Триггеры и опции обработок", padding=(8, 4))
        opt_box.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(opt_box, text="Примечание (DN / D25 / 25D / 2х стор ручка):").pack(side=tk.LEFT, padx=2)
        self.var_note = tk.StringVar(value="")
        self.var_note.trace_add("write", self._schedule_note_recalc)
        ttk.Entry(opt_box, textvariable=self.var_note, width=18).pack(side=tk.LEFT, padx=4)

        self.var_add_4501 = tk.BooleanVar(value=False)
        ttk.Checkbutton(opt_box, text="Сверление 4501", variable=self.var_add_4501,
                        command=lambda: self.recalculate_preview(reload_db=False)).pack(side=tk.LEFT, padx=6)

        ttk.Button(
            top_bar, text="⚙ Шаблоны профилей ЧПУ",
            command=lambda: TempProfileTableViewer(self, on_changed=lambda: self.recalculate_preview(reload_db=True))
        ).pack(side=tk.LEFT, padx=4)

        # Кнопка сохранения файлов ЧПУ на диск
        self.btn_export_files = tk.Button(
            top_bar,
            text="💾 ВЫГРУЗИТЬ ФАЙЛЫ ЧПУ (.sob / .soe / .ubz)",
            bg="#16a34a", fg="#ffffff",
            activebackground="#15803d", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT, padx=14, pady=6, cursor="hand2",
            command=self.export_cnc_files_to_disk
        )
        self.btn_export_files.pack(side=tk.RIGHT, padx=4)

        # 2. Вторая строка: папка выгрузки и счетчик штрих-кодов RAPID
        path_bar = ttk.Frame(self, padding=(8, 2))
        path_bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(path_bar, text="Папка выгрузки ЧПУ:").pack(side=tk.LEFT)
        self.var_out_dir = tk.StringVar(value=os.path.abspath("./cnc_export"))
        ttk.Entry(path_bar, textvariable=self.var_out_dir, width=52).pack(side=tk.LEFT, padx=6)
        ttk.Button(path_bar, text="Обзор папки...", command=self.choose_out_dir).pack(side=tk.LEFT, padx=2)

        ttk.Separator(path_bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=10)
        self.lbl_barcode = ttk.Label(
            path_bar, text=f"След. штрих-код RAPID: {self.barcode_mgr.value}",
            font=("Consolas", 9, "bold")
        )
        self.lbl_barcode.pack(side=tk.LEFT, padx=4)
        ttk.Button(path_bar, text="Сброс счетчика", command=self.reset_rapid_barcode).pack(side=tk.LEFT, padx=4)

        # 3. Основная рабочая область (PanedWindow)
        main_pane = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        main_pane.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=6)

        # --- ЛЕВАЯ ПАНЕЛЬ: Список сохраненных раскроев из CCALC.RASKROI + Список деталей ---
        left_pane = ttk.PanedWindow(main_pane, orient=tk.VERTICAL)
        main_pane.add(left_pane, weight=2)

        rask_box = ttk.LabelFrame(left_pane, text="1. Сохраненные раскрои (база CCALC.RASKROI)", padding=4)
        left_pane.add(rask_box, weight=1)

        r_top = ttk.Frame(rask_box)
        r_top.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))
        ttk.Button(r_top, text="🔄 Обновить список раскроев", command=self.load_saved_raskrois_list).pack(side=tk.LEFT)

        r_cols = ("rnum", "date", "zaks", "bars", "parts")
        self.tree_raskrois = ttk.Treeview(rask_box, columns=r_cols, show="headings", selectmode="browse", height=8)
        self.tree_raskrois.heading("rnum", text="№ Раскроя")
        self.tree_raskrois.heading("date", text="Дата")
        self.tree_raskrois.heading("zaks", text="Заказы в раскрое")
        self.tree_raskrois.heading("bars", text="Хлыстов")
        self.tree_raskrois.heading("parts", text="Деталей")

        self.tree_raskrois.column("rnum", width=75, anchor=tk.CENTER)
        self.tree_raskrois.column("date", width=110, anchor=tk.CENTER)
        self.tree_raskrois.column("zaks", width=180, anchor=tk.W)
        self.tree_raskrois.column("bars", width=65, anchor=tk.CENTER)
        self.tree_raskrois.column("parts", width=65, anchor=tk.CENTER)

        sb_r = ttk.Scrollbar(rask_box, orient=tk.VERTICAL, command=self.tree_raskrois.yview)
        self.tree_raskrois.configure(yscrollcommand=sb_r.set)
        self.tree_raskrois.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_r.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_raskrois.bind("<<TreeviewSelect>>", self.on_select_raskroi)

        parts_box = ttk.LabelFrame(left_pane, text="2. Заготовки выбранного раскроя (KTN / Палки KSN)", padding=4)
        left_pane.add(parts_box, weight=2)

        p_cols = ("ktn", "stab", "zak", "det", "type", "loc", "len", "ang", "wcnt")
        self.tree_parts = ttk.Treeview(parts_box, columns=p_cols, show="headings", selectmode="browse")
        self.tree_parts.heading("ktn", text="KTN")
        self.tree_parts.heading("stab", text="KSN")
        self.tree_parts.heading("zak", text="Заказ")
        self.tree_parts.heading("det", text="Деталь")
        self.tree_parts.heading("type", text="Тип")
        self.tree_parts.heading("loc", text="Поз.")
        self.tree_parts.heading("len", text="L (мм)")
        self.tree_parts.heading("ang", text="Углы")
        self.tree_parts.heading("wcnt", text="Работ")

        self.tree_parts.column("ktn", width=52, anchor=tk.CENTER)
        self.tree_parts.column("stab", width=48, anchor=tk.CENTER)
        self.tree_parts.column("zak", width=95, anchor=tk.W)
        self.tree_parts.column("det", width=65, anchor=tk.W)
        self.tree_parts.column("type", width=65, anchor=tk.W)
        self.tree_parts.column("loc", width=40, anchor=tk.CENTER)
        self.tree_parts.column("len", width=58, anchor=tk.E)
        self.tree_parts.column("ang", width=55, anchor=tk.CENTER)
        self.tree_parts.column("wcnt", width=48, anchor=tk.CENTER)

        sb_p = ttk.Scrollbar(parts_box, orient=tk.VERTICAL, command=self.tree_parts.yview)
        self.tree_parts.configure(yscrollcommand=sb_p.set)
        self.tree_parts.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_p.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_parts.bind("<<TreeviewSelect>>", self.on_select_part)

        # --- ПРАВАЯ ПАНЕЛЬ: Графическая карта работ на заготовке + Текст файлов выгрузки ---
        right_pane = ttk.PanedWindow(main_pane, orient=tk.VERTICAL)
        main_pane.add(right_pane, weight=4)

        vis_box = ttk.LabelFrame(
            right_pane,
            text="3. Графическая карта операций ЧПУ на выбранной заготовке (STURTZ / RAPID)",
            padding=4
        )
        right_pane.add(vis_box, weight=3)

        self.lbl_part_banner = tk.Label(
            vis_box, text="Выберите сохраненный раскрой слева для расчета операций ЧПУ",
            bg="#1e293b", fg="#f8fafc", font=("Segoe UI", 9, "bold"), anchor="w", padx=8, pady=4
        )
        self.lbl_part_banner.pack(side=tk.TOP, fill=tk.X)

        self.canvas = tk.Canvas(vis_box, bg="#ffffff", highlightthickness=1, highlightbackground="#cbd5e1")
        sb_cv = ttk.Scrollbar(vis_box, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sb_cv.set)
        sb_cv.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.canvas.bind("<Configure>", lambda e: self.draw_selected_part_works())

        code_nb = ttk.Notebook(right_pane)
        right_pane.add(code_nb, weight=2)

        self.txt_sob = tk.Text(code_nb, font=("Consolas", 9), wrap="none")
        self.txt_soe = tk.Text(code_nb, font=("Consolas", 9), wrap="none")
        self.txt_ubz = tk.Text(code_nb, font=("Consolas", 9), wrap="none")

        code_nb.add(self.txt_sob, text=" 📄 STURTZ — Файл обработок (.sob) ")
        code_nb.add(self.txt_soe, text=" 🏷 STURTZ — Файл этикеток (.soe) ")
        code_nb.add(self.txt_ubz, text=" ⚙ RAPID MFC Evolution (.ubz) ")

    def _schedule_note_recalc(self, *_args):
        if self._note_after_id:
            try:
                self.after_cancel(self._note_after_id)
            except Exception:
                pass
        self._note_after_id = self.after(350, self._run_scheduled_recalc)

    def _run_scheduled_recalc(self):
        self._note_after_id = None
        if self.current_raskroi_num and self.current_rask_rows:
            self.recalculate_preview(reload_db=False)

    def choose_out_dir(self):
        d = filedialog.askdirectory(title="Выберите папку для сохранения файлов ЧПУ",
                                    initialdir=self.var_out_dir.get())
        if d:
            self.var_out_dir.set(d)

    def reset_rapid_barcode(self):
        self.barcode_mgr.reset()
        self.lbl_barcode.configure(text=f"След. штрих-код RAPID: {self.barcode_mgr.value}")
        if self.current_raskroi_num and self.current_rask_rows:
            self.recalculate_preview(reload_db=False)

    # ================== ЗАГРУЗКА СПИСКА СОХРАНЕННЫХ РАСКРОЕВ ИЗ CCALC.RASKROI ==================
    def load_saved_raskrois_list(self, select_raskroi_num=None):
        self.saved_raskrois.clear()
        self.tree_raskrois.delete(*self.tree_raskrois.get_children())
        self.barcode_mgr.reload()
        self.lbl_barcode.configure(text=f"След. штрих-код RAPID: {self.barcode_mgr.value}")

        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor(dictionary=True) as cur:
                cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'RASKROI'")
                if not cur.fetchone():
                    return
                cur.execute(f"""
                    SELECT
                        RASKROI_NUM,
                        MAX(CREATED_AT) AS created_at,
                        GROUP_CONCAT(DISTINCT ZAKNUM ORDER BY ZAKNUM SEPARATOR ', ') AS zaks,
                        COUNT(DISTINCT BAR_INDEX) AS bars_cnt,
                        COUNT(*) AS parts_cnt
                    FROM `{SRC_DB}`.`RASKROI`
                    GROUP BY RASKROI_NUM
                    ORDER BY RASKROI_NUM DESC
                """)
                self.saved_raskrois = cur.fetchall()

            target_iid = None
            for r in self.saved_raskrois:
                rnum = int(r['RASKROI_NUM'])
                dt_str = str(r.get('created_at') or '')[:16]
                iid = f"r_{rnum}"
                self.tree_raskrois.insert(
                    "", tk.END, iid=iid,
                    values=(rnum, dt_str, r.get('zaks', ''), r.get('bars_cnt', 0), r.get('parts_cnt', 0))
                )
                if select_raskroi_num is not None and int(select_raskroi_num) == rnum:
                    target_iid = iid

            if target_iid is None and self.tree_raskrois.get_children():
                target_iid = self.tree_raskrois.get_children()[0]

            if target_iid:
                self.tree_raskrois.selection_set(target_iid)
                self.on_select_raskroi()
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось загрузить список раскроев из {SRC_DB}.RASKROI:\n{e}")
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

    def on_select_raskroi(self, _event=None):
        sel = self.tree_raskrois.selection()
        if not sel:
            return
        vals = self.tree_raskrois.item(sel[0], "values")
        if not vals:
            return
        self.current_raskroi_num = int(vals[0])
        self.recalculate_preview(reload_db=True)

    def recalculate_preview(self, reload_db=True):
        if not self.current_raskroi_num:
            return

        if reload_db or not self.current_rask_rows:
            try:
                rask_rows, unknown_profiles = fetch_raskroi_data_for_cnc(self.current_raskroi_num)
            except Exception as e:
                messagebox.showerror("Ошибка БД", f"Не удалось загрузить данные раскроя № {self.current_raskroi_num}:\n{e}")
                return
            if not rask_rows:
                self.current_rask_rows = []
                return
            if unknown_profiles:
                dlg = ProfilePromptDialog(self, unknown_profiles)
                if not dlg.confirmed:
                    return
            self.current_rask_rows = rask_rows

        rask_rows = self.current_rask_rows
        note = self.var_note.get().strip()
        add_4501 = bool(self.var_add_4501.get())
        job_key = f"R{self.current_raskroi_num:05d}"

        sob_txt, soe_txt, st_debug = generate_cnc_from_raskroi_rows(
            rask_rows, self.current_raskroi_num, mode='STURTZ',
            order_note=note, user_order_key=job_key, add_w4501=add_4501, log=lambda m: None
        )
        # Используем клон менеджера с save_barcode=False, чтобы превью не сжигало штрих-коды
        preview_bm = self.barcode_mgr.clone()
        ubz_txt, _, rapid_debug = generate_cnc_from_raskroi_rows(
            rask_rows, self.current_raskroi_num, mode='RAPID',
            order_note=note, user_order_key=job_key, add_w4501=add_4501,
            barcode_mgr=preview_bm, save_barcode=False, log=lambda m: None
        )

        self.last_sob_text = sob_txt
        self.last_soe_text = soe_txt
        self.last_ubz_text = ubz_txt

        mode = self.var_cnc_mode.get()
        self.current_debug_parts = rapid_debug if mode == "RAPID" else st_debug

        for widget, content in ((self.txt_sob, sob_txt), (self.txt_soe, soe_txt), (self.txt_ubz, ubz_txt)):
            widget.configure(state="normal")
            widget.delete("1.0", tk.END)
            widget.insert("1.0", content)
            widget.configure(state="disabled")

        prev_sel = self.tree_parts.selection()
        prev_idx = prev_sel[0] if prev_sel else "0"

        self.tree_parts.delete(*self.tree_parts.get_children())
        for idx, p in enumerate(self.current_debug_parts):
            a1, a2 = p.get('angles', (45, 45))
            w_cnt = sum(len(w.get('positions_mm', [])) for w in p.get('works', []))
            self.tree_parts.insert(
                "", tk.END, iid=str(idx),
                values=(
                    f"KTN{p['ktn_num']:04d}",
                    f"KSN{p.get('ksn_stab', '001')}",
                    p.get('zaknum', ''),
                    p.get('code_detal', ''),
                    p.get('profile_type', ''),
                    p.get('location', ''),
                    f"{p.get('length_mm', 0):.0f}",
                    f"{a1:02d}/{a2:02d}",
                    w_cnt
                )
            )

        if self.current_debug_parts:
            target = prev_idx if self.tree_parts.exists(prev_idx) else "0"
            self.tree_parts.selection_set(target)
            self.on_select_part()

    def on_select_part(self, _event=None):
        self.draw_selected_part_works()

    # ================== ОТРИСОВКА КАРТЫ ОПЕРАЦИЙ ВЫБРАННОЙ ДЕТАЛИ ==================
    def draw_selected_part_works(self):
        self.canvas.delete("all")
        sel = self.tree_parts.selection()
        if not sel or not self.current_debug_parts:
            return
        idx = int(sel[0])
        if idx >= len(self.current_debug_parts):
            return

        part = self.current_debug_parts[idx]
        L = max(float(part.get('length_mm') or 1.0), 1.0)
        a1, a2 = part.get('angles', (45, 45))
        ptype = part.get('profile_type', 'рама')
        loc = part.get('location', 'L')
        loc_desc = LOCATION_MEANING.get(loc, loc)

        rapid_info = ""
        if part.get('rapid_extras'):
            ex = part['rapid_extras']
            rapid_info = f"  |  RAPID PRGNR: {ex['prgnr']}  |  Barcode: {ex['barcode']}  |  Steel L4: {ex['steel']}"

        self.lbl_part_banner.configure(
            text=f"Раскрой № {self.current_raskroi_num}  •  KTN{part['ktn_num']:04d} ({part.get('zaknum')} / {part.get('code_detal')})  •  "
                 f"{ptype.upper()} ({part.get('raw_art')} → {part.get('profile_code')})  •  "
                 f"L = {L:.1f} мм  •  Углы: {a1:02d}/{a2:02d}  •  Поз: {loc_desc}{rapid_info}"
        )

        cw = max(self.canvas.winfo_width(), 780)
        margin_l = 185
        margin_r = 35
        draw_w = cw - margin_l - margin_r

        y = 20
        self.canvas.create_line(margin_l, y + 12, margin_l + draw_w, y + 12, fill="#334155", width=2)
        for i in range(11):
            tx = margin_l + (i / 10.0) * draw_w
            mm_val = (i / 10.0) * L
            self.canvas.create_line(tx, y + 7, tx, y + 17, fill="#334155", width=2)
            self.canvas.create_text(tx, y, text=f"{mm_val:.0f}", font=("Consolas", 8, "bold"), fill="#334155")

        y += 24
        bar_h = 46
        bevel_l = 12 if abs(a1 - 90) > 1 else 0
        bevel_r = 12 if abs(a2 - 90) > 1 else 0
        fill_map = {'рама': '#dbeafe', 'створка': '#d1fae5', 'импост': '#fef3c7', 'штульп': '#f3e8ff'}
        out_map  = {'рама': '#1d4ed8', 'створка': '#047857', 'импост': '#b45309', 'штульп': '#6d28d9'}

        pts = [
            margin_l, y,
            margin_l + draw_w, y,
            margin_l + draw_w - bevel_r, y + bar_h,
            margin_l + bevel_l, y + bar_h
        ]
        self.canvas.create_polygon(pts, fill=fill_map.get(ptype, '#e2e8f0'),
                                   outline=out_map.get(ptype, '#334155'), width=2)

        self.canvas.create_text(margin_l - 8, y + bar_h / 2, anchor="e",
                                text=f"Угол Л: {a1:02d}", font=("Segoe UI", 8, "bold"), fill="#b91c1c")
        self.canvas.create_text(margin_l + draw_w + 8, y + bar_h / 2, anchor="w",
                                text=f"{a2:02d}", font=("Segoe UI", 8, "bold"), fill="#b91c1c")

        works_sorted = sorted(
            part.get('works', []),
            key=lambda x: min(x['positions_mm']) if x.get('positions_mm') else 99999
        )
        for w in works_sorted:
            col = WORK_COLORS.get(w['code'], '#1e293b')
            for pos_mm in w.get('positions_mm', []):
                px = margin_l + (pos_mm / L) * draw_w
                self.canvas.create_oval(px - 3, y + bar_h / 2 - 3, px + 3, y + bar_h / 2 + 3,
                                        fill=col, outline="white")

        y += bar_h + 16

        lane_h = 36
        for idx_w, w in enumerate(works_sorted):
            code = w['code']
            col = WORK_COLORS.get(code, '#334155')
            rapid_str = "+".join(w.get('rapid_opcodes', []))
            sub_str = f"RAPID:{rapid_str}" if rapid_str else f"tail:{w.get('tail', '00000')}"

            bg = "#f8fafc" if idx_w % 2 == 0 else "#ffffff"
            self.canvas.create_rectangle(8, y, cw - 8, y + lane_h, fill=bg, outline="#e2e8f0")
            self.canvas.create_rectangle(12, y + 6, 18, y + lane_h - 6, fill=col, outline="")

            self.canvas.create_text(
                24, y + 11, anchor="w",
                text=f"W{code} ({sub_str})",
                font=("Consolas", 8, "bold"), fill=col
            )
            self.canvas.create_text(
                24, y + 25, anchor="w",
                text=f"{w.get('name', '')[:24]} ({len(w['positions_mm'])} шт.)",
                font=("Segoe UI", 8), fill="#475569"
            )

            axis_y = y + lane_h / 2 + 2
            self.canvas.create_line(margin_l, axis_y, margin_l + draw_w, axis_y, fill="#cbd5e1", width=2)

            last_lx = -999
            for p_i, pos_mm in enumerate(w.get('positions_mm', [])):
                px = margin_l + (pos_mm / L) * draw_w
                self.canvas.create_oval(px - 4, axis_y - 4, px + 4, axis_y + 4, fill=col, outline="white")
                dy = -10 if (px - last_lx) >= 32 or p_i % 2 == 0 else 10
                if (px - last_lx) >= 32 or p_i % 2 == 0:
                    last_lx = px
                self.canvas.create_text(px, axis_y + dy, text=f"{pos_mm:.0f}",
                                        font=("Consolas", 8, "bold"), fill=col)

            y += lane_h

        self.canvas.configure(scrollregion=(0, 0, cw, y + 20))

    # ================== СОХРАНЕНИЕ ФАЙЛОВ ВЫГРУЗКИ (.sob, .soe, .ubz) НА ДИСК ==================
    def export_cnc_files_to_disk(self):
        if not self.current_raskroi_num:
            messagebox.showwarning("Выгрузка ЧПУ", "Сначала выберите сохраненный раскрой в списке слева.")
            return

        try:
            rask_rows, unknown_profiles = fetch_raskroi_data_for_cnc(self.current_raskroi_num)
        except Exception as e:
            messagebox.showerror("Ошибка БД", f"Не удалось прочитать данные раскроя:\n{e}")
            return

        if not rask_rows:
            messagebox.showwarning("Выгрузка ЧПУ", "В выбранном раскрое нет данных.")
            return

        if unknown_profiles:
            dlg = ProfilePromptDialog(self, unknown_profiles)
            if not dlg.confirmed:
                return

        self.current_rask_rows = rask_rows

        out_dir = self.var_out_dir.get().strip() or os.path.abspath("./cnc_export")
        os.makedirs(out_dir, exist_ok=True)

        note = self.var_note.get().strip()
        add_4501 = bool(self.var_add_4501.get())
        mode = self.var_cnc_mode.get()
        rnum = self.current_raskroi_num
        base_name = f"RASKROI_{rnum:04d}"
        job_key = f"R{rnum:05d}"

        saved_files = []
        try:
            if mode in ("STURTZ", "BOTH"):
                sob_txt, soe_txt, _ = generate_cnc_from_raskroi_rows(
                    rask_rows, rnum, mode='STURTZ',
                    order_note=note, user_order_key=job_key, add_w4501=add_4501, log=lambda m: None
                )
                sob_path = os.path.join(out_dir, f"{base_name}.sob")
                soe_path = os.path.join(out_dir, f"{base_name}.soe")
                # newline="" — строки уже содержат точные \r\n, двойной перевод строк исключен
                with open(sob_path, "w", encoding="utf-8", newline="") as f:
                    f.write(sob_txt)
                with open(soe_path, "w", encoding="utf-8", newline="") as f:
                    f.write(soe_txt)
                saved_files.extend([sob_path, soe_path])

            if mode in ("RAPID", "BOTH"):
                # Сдвигаем и сохраняем счётчик только после успешной записи .ubz на диск
                export_bm = self.barcode_mgr.clone()
                ubz_txt, _, _ = generate_cnc_from_raskroi_rows(
                    rask_rows, rnum, mode='RAPID',
                    order_note=note, user_order_key=job_key, add_w4501=add_4501,
                    barcode_mgr=export_bm, save_barcode=False, log=lambda m: None
                )
                ubz_path = os.path.join(out_dir, f"{base_name}.ubz")
                with open(ubz_path, "w", encoding="utf-8", newline="") as f:
                    f.write(ubz_txt)
                self.barcode_mgr.value = export_bm.value
                self.barcode_mgr.save()
                saved_files.append(ubz_path)
                self.lbl_barcode.configure(text=f"След. штрих-код RAPID: {self.barcode_mgr.value}")

            self.recalculate_preview(reload_db=False)
            messagebox.showinfo(
                "Файлы ЧПУ созданы",
                f"✅ Выгрузка ЧПУ для Раскроя № {rnum} успешно сформирована!\n\n"
                f"Сохраненные файлы:\n" + "\n".join(f"  • {p}" for p in saved_files)
            )
        except Exception as e:
            messagebox.showerror("Ошибка выгрузки ЧПУ", f"Не удалось сохранить файлы ЧПУ:\n{e}")