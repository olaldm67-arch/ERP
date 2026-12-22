#!/usr/bin/env -S python3
# -*- coding: utf-8 -*-

from typing import Optional
import tkinter as tk
from tkinter import ttk

from config import FONTS
from models import Detal, LabelInfo, Dimensions, ShiftStats, WorkerSession, DetailGroup
from services.label_info_service import shorten_text, clean_color, calc_display_length_mm


class DetalInfoPanel(tk.Frame):
    """
    Карточка информации о последней отсканированной детали (без заголовка LabelFrame):
      - Верхний блок: все текстовые данные как на этикетке модуля печати ERP (кроме графики QR-кода):
          * № заказа + код детали (K5.4 Н / Рчк) + дата отгрузки/машина;
          * материал профиля + цвет;
          * длина L:XXXX + углы + штрих-код детали текстом;
          * фурнитура + вид и направление открывания (строго по створке / изделию RAMAID);
          * уплотнитель (У:) и штапик (Ш:);
          * примечание производства.
      - Нижний блок: тип детали/изделия и расчётные габариты (Шир, Выс, Пр, Пл).
    """

    def __init__(self, parent: tk.Misc):
        super().__init__(
            parent,
            bg="#ffffff",
            highlightbackground="#cbd5e1",
            highlightcolor="#cbd5e1",
            highlightthickness=1,
            padx=10,
            pady=5,
        )

        # Строка 1 этикетки: Заказ + Код конструкции/детали (слева), Отгрузка/Машина (справа)
        row_top = tk.Frame(self, bg="#ffffff")
        row_top.pack(fill=tk.X, pady=(0, 2))

        self.lbl_zak = tk.Label(
            row_top, text="", font=("Arial", 26, "bold"), fg="#0f172a", bg="#ffffff", anchor="w"
        )
        self.lbl_zak.pack(side=tk.LEFT)

        self.lbl_role = tk.Label(
            row_top, text="", font=("Arial", 18, "bold"), fg="#1d4ed8", bg="#ffffff", anchor="w"
        )
        self.lbl_role.pack(side=tk.LEFT, padx=(10, 0))

        self.lbl_ship = tk.Label(
            row_top, text="", font=("Arial", 16, "bold"), fg="#b91c1c", bg="#ffffff", anchor="e"
        )
        self.lbl_ship.pack(side=tk.RIGHT)

        # Строка 2 этикетки: Профиль + Цвет
        self.lbl_mat = tk.Label(
            self, text="", font=("Arial", 16, "bold"), fg="#0f172a", bg="#ffffff",
            anchor="w", justify=tk.LEFT,
        )
        self.lbl_mat.pack(fill=tk.X, pady=1)

        # Строка 3 этикетки: Длина + Углы (слева), Штрих-код детали текстом (справа)
        row_len = tk.Frame(self, bg="#ffffff")
        row_len.pack(fill=tk.X, pady=1)

        self.lbl_len_ang = tk.Label(
            row_len, text="", font=("Arial", 18, "bold"), fg="#0f172a", bg="#ffffff", anchor="w"
        )
        self.lbl_len_ang.pack(side=tk.LEFT)

        self.lbl_barcode = tk.Label(
            row_len, text="", font=("Arial", 13, "bold"), fg="#475569", bg="#ffffff", anchor="e"
        )
        self.lbl_barcode.pack(side=tk.RIGHT)

        # Строка 4 этикетки: Фурнитура + вид и направление открывания
        self.lbl_frn = tk.Label(
            self, text="", font=("Arial", 15, "bold"), fg="#1e293b", bg="#ffffff",
            anchor="w", justify=tk.LEFT,
        )
        self.lbl_frn.pack(fill=tk.X, pady=1)

        # Строка 5 этикетки: Уплотнитель и Штапик
        self.lbl_seal = tk.Label(
            self, text="", font=("Arial", 14, "bold"), fg="#334155", bg="#ffffff",
            anchor="w", justify=tk.LEFT,
        )
        self.lbl_seal.pack(fill=tk.X, pady=1)

        # Строка 6 этикетки: Примечание производства
        self.lbl_prim = tk.Label(
            self, text="", font=("Arial", 14, "bold"), fg="#0f172a", bg="#ffffff",
            anchor="w", justify=tk.LEFT,
        )
        self.lbl_prim.pack(fill=tk.X, pady=(1, 4))

        # Разделитель перед типом и габаритами
        tk.Frame(self, height=1, bg="#e2e8f0").pack(fill=tk.X, pady=(2, 4))

        # Нижние строки (прежние строки 7 и 8): Тип и Габариты
        self.line4 = tk.Label(
            self, text="", font=FONTS["f2b"], fg="green", bg="#ffffff", anchor="w"
        )
        self.line4.pack(fill=tk.X, pady=1)

        self.line5 = tk.Label(
            self, text="", font=FONTS["f2b"], fg="darkred", bg="#ffffff",
            anchor="w", justify=tk.LEFT,
        )
        self.line5.pack(fill=tk.X, pady=1)

        self._wrap_labels = (self.lbl_mat, self.lbl_frn, self.lbl_seal, self.lbl_prim, self.line5)
        self.bind("<Configure>", self._on_resize)

    def _on_resize(self, event) -> None:
        wrap_w = max(240, int(event.width) - 24)
        for lbl in self._wrap_labels:
            lbl.configure(wraplength=wrap_w)

    def clear(self) -> None:
        for lbl in (
            self.lbl_zak,
            self.lbl_role,
            self.lbl_ship,
            self.lbl_mat,
            self.lbl_len_ang,
            self.lbl_barcode,
            self.lbl_frn,
            self.lbl_seal,
            self.lbl_prim,
            self.line4,
            self.line5,
        ):
            lbl.config(text="")

    def show_detal(
        self,
        detal: Detal,
        dims: Optional[Dimensions],
        override_type: Optional[str] = None,
        label_info: Optional[LabelInfo] = None,
    ) -> None:
        if label_info is None:
            label_info = LabelInfo(
                zaknum=str(detal.zaknum or ""),
                role=str(detal.konname or ""),
                detal_code=str(detal.code or ""),
                matname=shorten_text(detal.matname),
                matcolor=shorten_text(clean_color(detal.matcolor)),
                length_mm=calc_display_length_mm(
                    detal.length, gri=detal.gri, profiltype=detal.profiltype, matname=detal.matname
                ),
                angle_l=int(round(detal.angle_l)) if detal.angle_l is not None else None,
                angle_r=int(round(detal.angle_r)) if detal.angle_r is not None else None,
                primproizv=shorten_text(detal.primproizv),
            )

        # 1. Заказ + роль + дата отгрузки/машина
        self.lbl_zak.config(text=label_info.zaknum)
        self.lbl_role.config(text=label_info.role)
        self.lbl_ship.config(text=label_info.ship_car)

        # 2. Материал + цвет
        mat_parts = [x for x in (label_info.matname, label_info.matcolor) if x]
        self.lbl_mat.config(text="  ".join(mat_parts))

        # 3. Длина + углы + штрих-код детали текстом
        len_str = f"L:{label_info.length_mm}" if label_info.length_mm else ""
        if label_info.angle_l is not None or label_info.angle_r is not None:
            al = label_info.angle_l if label_info.angle_l is not None else 0
            ar = label_info.angle_r if label_info.angle_r is not None else 0
            ang_str = f"{al}° {ar}°"
        else:
            ang_str = ""
        self.lbl_len_ang.config(text="   ".join(x for x in (len_str, ang_str) if x))
        self.lbl_barcode.config(text=label_info.detal_code)

        # 4. Фурнитура + вид и направление открывания
        frn_parts = [x for x in (label_info.frn_name, label_info.frn_orient) if x]
        self.lbl_frn.config(text="   ".join(frn_parts))

        # 5. Уплотнитель и штапик
        l_seal = []
        if label_info.seal_color:
            l_seal.append(f"У: {label_info.seal_color}")
        if label_info.stap_name:
            l_seal.append(f"Ш: {label_info.stap_name}")
        self.lbl_seal.config(text="   ".join(l_seal))

        # 6. Примечание производства
        self.lbl_prim.config(text=label_info.primproizv)

        # 7. Тип
        if override_type:
            type_text = override_type
        elif detal.gri == DetailGroup.FRAME.value:
            type_text = "Тип: РАМА"
        elif detal.gri == DetailGroup.SASH.value:
            type_text = "Тип: СТВОРКА"
        elif detal.gri == DetailGroup.IMPOST.value:
            type_text = "Тип: ИМПОСТ"
        else:
            type_text = f"Тип: {detal.gri}"

        # 8. Габариты
        if dims is not None:
            w_m = (dims.width_mm - 6) / 1000.0
            h_m = (dims.height_mm - 6) / 1000.0
            dims_text = (
                f"Шир: {w_m:.3f} м  Выс: {h_m:.3f} м  "
                f"Пр: {dims.perimeter_m:.3f} м  Пл: {dims.area_m2:.3f} м²"
            )
        else:
            dims_text = "Габариты: данные отсутствуют"

        self.line4.config(text=type_text)
        self.line5.config(text=dims_text)


class StatsPanel(ttk.LabelFrame):
    """Панель статистики за смену."""

    def __init__(self, parent: tk.Misc):
        super().__init__(parent, text="Статистика за смену", padding=(8, 2, 8, 4))
        self.line1 = tk.Label(
            self, text="Количество изделий: 0", font=FONTS["f2"], anchor="w", bd=0, padx=0, pady=0
        )
        self.line2 = tk.Label(
            self, text="Суммарный периметр: 0.000 м", font=FONTS["f2"], anchor="w", bd=0, padx=0, pady=0
        )
        self.line3 = tk.Label(
            self, text="Суммарная площадь: 0.000 м²", font=FONTS["f2"], anchor="w", bd=0, padx=0, pady=0
        )

        for line in (self.line1, self.line2, self.line3):
            line.pack(fill=tk.X, padx=6, pady=0, anchor="w")

    def update_stats(self, stats: ShiftStats) -> None:
        self.line1.config(text=f"Количество изделий: {stats.count}")
        self.line2.config(text=f"Суммарный периметр: {stats.total_perimeter:.3f} м")
        self.line3.config(text=f"Суммарная площадь: {stats.total_area:.3f} м²")


class WorkersTablePanel(ttk.LabelFrame):
    """Таблица активных сотрудников на рабочем месте."""

    def __init__(self, parent: tk.Misc):
        super().__init__(parent, text="Сотрудники на рабочем месте", padding=5)

        style = ttk.Style()
        style.configure("Treeview", font=FONTS["f3"], rowheight=30)
        style.configure("Treeview.Heading", font=FONTS["f4"])

        container = tk.Frame(self)
        container.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(
            container, columns=("num", "fio", "start", "total"), show="headings", height=4
        )
        self.tree.heading("num", text="№")
        self.tree.heading("fio", text="ФИО")
        self.tree.heading("start", text="Начало")
        self.tree.heading("total", text="Всего")
        self.tree.column("num", width=30, anchor="center")
        self.tree.column("fio", width=250, anchor="w")
        self.tree.column("start", width=60, anchor="center")
        self.tree.column("total", width=60, anchor="center")
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(container, orient=tk.VERTICAL, command=self.tree.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.config(yscrollcommand=scrollbar.set)

    def update_workers(self, workers: list[WorkerSession]) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        for idx, w in enumerate(workers, start=1):
            self.tree.insert(
                "", "end", values=(idx, w.fio, w.formatted_start, w.formatted_total)
            )


class StatusIndicator(tk.Canvas):
    """Квадратный индикатор состояния сети, основной БД и БД чертежей CCALC (7x7 мм)."""

    def __init__(self, parent: tk.Misc):
        super().__init__(parent, width="7m", height="7m", highlightthickness=0, bd=0)
        px = self.winfo_fpixels("7m")
        self._rect = self.create_rectangle(
            1, 1, px - 1, px - 1, fill="#43a047", outline="#555555", width=2
        )

    def set_state(self, db_ok: bool, ccalc_ok: bool) -> None:
        if not db_ok:
            color = "#e53935"  # Красный: нет основной БД / сети
        elif not ccalc_ok:
            color = "#fdd835"  # Жёлтый: недоступна БД CCALC (чертежи)
        else:
            color = "#43a047"  # Зелёный: всё в порядке
        self.itemconfig(self._rect, fill=color)
