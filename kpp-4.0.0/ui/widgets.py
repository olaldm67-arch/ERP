#!/usr/bin/env -S python3
# -*- coding: utf-8 -*-

from typing import Callable, Optional
import tkinter as tk
from tkinter import ttk

from models import (
    Detal,
    LabelInfo,
    Dimensions,
    WorkerSession,
    WorksSummary,
)
from services.label_info_service import shorten_text, clean_color, calc_display_length_mm


class DetalInfoPanel(tk.Frame):
    """
    Карточка общей информации об изделии/детали (формат этикетки ERP без QR-кода,
    уменьшённые межстрочные интервалы + строки «Замок» и «Петли»):
      1. № заказа + код детали (K5.4 Н / Рчк) + дата отгрузки/машина;
      2. материал профиля + цвет;
      3. длина L-6 + углы + штрих-код детали текстом;
      4. фурнитура + вид и направление открывания;
      5. уплотнитель (У:) и штапик (Ш:);
      6. примечание производства;
      7. Замок (артикул и наименование);
      8. Петли (артикул, наименование, цвет).
    """

    BASE_FONT_SIZES = {
        "zak": 24,
        "role": 17,
        "ship": 15,
        "mat": 15,
        "len_ang": 16,
        "barcode": 12,
        "frn": 14,
        "seal": 13,
        "prim": 13,
        "lock": 13,
        "hinge": 13,
    }

    def __init__(self, parent: tk.Misc, on_layout_change: Optional[Callable[[], None]] = None):
        super().__init__(
            parent,
            bg="#ffffff",
            highlightbackground="#cbd5e1",
            highlightcolor="#cbd5e1",
            highlightthickness=1,
            padx=8,
            pady=3,
        )
        self._on_layout_change = on_layout_change
        self._font_scale = 1.0
        self._last_wrap_w = 0

        # Строка 1: Заказ + Код конструкции/детали (слева), Отгрузка/Машина (справа)
        row_top = tk.Frame(self, bg="#ffffff")
        row_top.pack(fill=tk.X, pady=0)

        self.lbl_zak = tk.Label(
            row_top, text="", font=("Arial", 24, "bold"), fg="#0f172a", bg="#ffffff",
            anchor="w", bd=0, padx=0, pady=0,
        )
        self.lbl_zak.pack(side=tk.LEFT)

        self.lbl_role = tk.Label(
            row_top, text="", font=("Arial", 17, "bold"), fg="#1d4ed8", bg="#ffffff",
            anchor="w", bd=0, padx=0, pady=0,
        )
        self.lbl_role.pack(side=tk.LEFT, padx=(8, 0))

        self.lbl_ship = tk.Label(
            row_top, text="", font=("Arial", 15, "bold"), fg="#b91c1c", bg="#ffffff",
            anchor="e", bd=0, padx=0, pady=0,
        )
        self.lbl_ship.pack(side=tk.RIGHT)

        # Строка 2: Профиль + Цвет
        self.lbl_mat = tk.Label(
            self, text="", font=("Arial", 15, "bold"), fg="#0f172a", bg="#ffffff",
            anchor="w", justify=tk.LEFT, bd=0, padx=0, pady=0,
        )
        self.lbl_mat.pack(fill=tk.X, pady=0)

        # Строка 3: Длина + Углы (слева), Штрих-код детали текстом (справа)
        row_len = tk.Frame(self, bg="#ffffff")
        row_len.pack(fill=tk.X, pady=0)

        self.lbl_len_ang = tk.Label(
            row_len, text="", font=("Arial", 16, "bold"), fg="#0f172a", bg="#ffffff",
            anchor="w", bd=0, padx=0, pady=0,
        )
        self.lbl_len_ang.pack(side=tk.LEFT)

        self.lbl_barcode = tk.Label(
            row_len, text="", font=("Arial", 12, "bold"), fg="#475569", bg="#ffffff",
            anchor="e", bd=0, padx=0, pady=0,
        )
        self.lbl_barcode.pack(side=tk.RIGHT)

        # Строка 4: Фурнитура + вид и направление открывания
        self.lbl_frn = tk.Label(
            self, text="", font=("Arial", 14, "bold"), fg="#1e293b", bg="#ffffff",
            anchor="w", justify=tk.LEFT, bd=0, padx=0, pady=0,
        )
        self.lbl_frn.pack(fill=tk.X, pady=0)

        # Строка 5: Уплотнитель и Штапик
        self.lbl_seal = tk.Label(
            self, text="", font=("Arial", 13, "bold"), fg="#334155", bg="#ffffff",
            anchor="w", justify=tk.LEFT, bd=0, padx=0, pady=0,
        )
        self.lbl_seal.pack(fill=tk.X, pady=0)

        # Строка 6: Примечание производства
        self.lbl_prim = tk.Label(
            self, text="", font=("Arial", 13, "bold"), fg="#0f172a", bg="#ffffff",
            anchor="w", justify=tk.LEFT, bd=0, padx=0, pady=0,
        )
        self.lbl_prim.pack(fill=tk.X, pady=0)

        # Строка 7: Замок (артикул и наименование)
        self.lbl_lock = tk.Label(
            self, text="Замок: —", font=("Arial", 13, "bold"), fg="#64748b", bg="#ffffff",
            anchor="w", justify=tk.LEFT, bd=0, padx=0, pady=0,
        )
        self.lbl_lock.pack(fill=tk.X, pady=0)

        # Строка 8: Петли (артикул, наименование, цвет)
        self.lbl_hinge = tk.Label(
            self, text="Петли: —", font=("Arial", 13, "bold"), fg="#64748b", bg="#ffffff",
            anchor="w", justify=tk.LEFT, bd=0, padx=0, pady=0,
        )
        self.lbl_hinge.pack(fill=tk.X, pady=0)

        self._font_map = {
            "zak": self.lbl_zak,
            "role": self.lbl_role,
            "ship": self.lbl_ship,
            "mat": self.lbl_mat,
            "len_ang": self.lbl_len_ang,
            "barcode": self.lbl_barcode,
            "frn": self.lbl_frn,
            "seal": self.lbl_seal,
            "prim": self.lbl_prim,
            "lock": self.lbl_lock,
            "hinge": self.lbl_hinge,
        }
        self._wrap_labels = (
            self.lbl_mat,
            self.lbl_frn,
            self.lbl_seal,
            self.lbl_prim,
            self.lbl_lock,
            self.lbl_hinge,
        )
        self.bind("<Configure>", self._on_resize)

    def _on_resize(self, event) -> None:
        wrap_w = max(220, int(event.width) - 20)
        if abs(wrap_w - self._last_wrap_w) >= 4:
            self._last_wrap_w = wrap_w
            for lbl in self._wrap_labels:
                lbl.configure(wraplength=wrap_w)

    def apply_font_scale(self, scale: float) -> None:
        """Масштабирует шрифты карточки для гарантированного размещения без прокрутки."""
        scale = max(0.55, min(1.05, float(scale)))
        if abs(scale - self._font_scale) < 0.01:
            return
        self._font_scale = scale
        for key, lbl in self._font_map.items():
            base_sz = self.BASE_FONT_SIZES[key]
            min_sz = 12 if key == "zak" else 8
            sz = max(min_sz, int(round(base_sz * scale)))
            lbl.configure(font=("Arial", sz, "bold"))
        self.configure(pady=2 if scale < 0.85 else 3)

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
        ):
            lbl.config(text="")
        self.lbl_lock.config(text="Замок: —", fg="#64748b")
        self.lbl_hinge.config(text="Петли: —", fg="#64748b")
        if self._on_layout_change:
            self._on_layout_change()

    def show_detal(
        self,
        detal: Detal,
        dims: Optional[Dimensions] = None,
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

        # 7. Замок (артикул и наименование)
        if label_info.lock_info:
            self.lbl_lock.config(text=f"Замок: {label_info.lock_info}", fg="#0f172a")
        else:
            self.lbl_lock.config(text="Замок: —", fg="#64748b")

        # 8. Петли (артикул, наименование, цвет)
        if label_info.hinge_info:
            self.lbl_hinge.config(text=f"Петли: {label_info.hinge_info}", fg="#0f172a")
        else:
            self.lbl_hinge.config(text="Петли: —", fg="#64748b")

        if self._on_layout_change:
            self._on_layout_change()


class WorksTablePanel(ttk.LabelFrame):
    """
    Таблица объёмов работ по рабочему месту (без прокрутки — высота и шрифт адаптируются автоматически).
    Колонки: Наименование | За ед. | За день | За месяц.
    """

    def __init__(self, parent: tk.Misc):
        super().__init__(parent, text="Работы за изделие", padding=(4, 2, 4, 3))
        self._row_count = 6
        self._density_key: Optional[tuple[int, int, int]] = None

        self._style = ttk.Style()
        self._style.configure("Works.Treeview", font=("Arial", 12), rowheight=24)
        self._style.configure("Works.Treeview.Heading", font=("Arial", 11, "bold"))

        self.tree = ttk.Treeview(
            self,
            columns=("name", "cur", "day", "month"),
            show="headings",
            height=self._row_count,
            style="Works.Treeview",
        )
        self.tree.heading("name", text="Наименование", anchor="w")
        self.tree.heading("cur", text="За ед.", anchor="e")
        self.tree.heading("day", text="За день", anchor="e")
        self.tree.heading("month", text="За месяц", anchor="e")

        self.tree.column("name", width=225, minwidth=150, anchor="w", stretch=True)
        self.tree.column("cur", width=70, minwidth=54, anchor="e", stretch=False)
        self.tree.column("day", width=78, minwidth=60, anchor="e", stretch=False)
        self.tree.column("month", width=90, minwidth=68, anchor="e", stretch=False)

        self.tree.tag_configure("count_row", background="#e2e8f0", font=("Arial", 12, "bold"))
        self.tree.tag_configure("active_work", background="#dbeafe", foreground="#0f172a", font=("Arial", 12, "bold"))
        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")

        self.tree.pack(fill=tk.BOTH, expand=True)

    @property
    def row_count(self) -> int:
        return max(1, self._row_count)

    def set_density(self, row_h: int, font_sz: int, head_sz: int) -> None:
        key = (int(row_h), int(font_sz), int(head_sz))
        if key == self._density_key:
            return
        self._density_key = key
        self._style.configure("Works.Treeview", font=("Arial", font_sz), rowheight=row_h)
        self._style.configure("Works.Treeview.Heading", font=("Arial", head_sz, "bold"))
        self.tree.tag_configure("count_row", background="#e2e8f0", font=("Arial", font_sz, "bold"))
        self.tree.tag_configure("active_work", background="#dbeafe", foreground="#0f172a", font=("Arial", font_sz, "bold"))

    @staticmethod
    def _fmt_val(val: Optional[float], fmt: str, is_current: bool = False) -> str:
        if val is None:
            return "—" if is_current else "0"
        if fmt == "int":
            return str(int(round(val)))
        return f"{val:.2f}"

    def update_works(self, summary: WorksSummary) -> None:
        hdr = f"Работы — {summary.stage_title}" if summary.stage_title else "Работы за изделие"
        if summary.note:
            hdr = f"{hdr} ({summary.note})"
        self.configure(text=hdr)

        for item in self.tree.get_children():
            self.tree.delete(item)

        self._row_count = max(1, len(summary.rows))
        self.tree.configure(height=self._row_count)

        for idx, row in enumerate(summary.rows):
            cur_s = self._fmt_val(row.current_val, row.fmt, is_current=True)
            day_s = self._fmt_val(row.day_val, row.fmt, is_current=False)
            mon_s = self._fmt_val(row.month_val, row.fmt, is_current=False)

            if row.code == "__COUNT__":
                tag = "count_row"
            elif row.current_val is not None and row.current_val > 0:
                tag = "active_work"
            else:
                tag = "even" if idx % 2 == 0 else "odd"

            self.tree.insert("", "end", values=(row.name, cur_s, day_s, mon_s), tags=(tag,))


class WorkersTablePanel(ttk.LabelFrame):
    """Таблица активных сотрудников на рабочем месте (6 строк минимум, без прокрутки)."""

    MIN_ROWS = 6

    def __init__(self, parent: tk.Misc):
        super().__init__(parent, text="Сотрудники на рабочем месте", padding=(4, 2, 4, 3))
        self._row_count = self.MIN_ROWS
        self._density_key: Optional[tuple[int, int, int]] = None

        self._style = ttk.Style()
        self._style.configure("Workers.Treeview", font=("Arial", 13), rowheight=24)
        self._style.configure("Workers.Treeview.Heading", font=("Arial", 12, "bold"))

        self.tree = ttk.Treeview(
            self,
            columns=("num", "fio", "start", "total"),
            show="headings",
            height=self._row_count,
            style="Workers.Treeview",
        )
        self.tree.heading("num", text="№", anchor="center")
        self.tree.heading("fio", text="ФИО", anchor="w")
        self.tree.heading("start", text="Начало", anchor="center")
        self.tree.heading("total", text="Всего", anchor="center")
        self.tree.column("num", width=34, minwidth=28, anchor="center", stretch=False)
        self.tree.column("fio", width=210, minwidth=130, anchor="w", stretch=True)
        self.tree.column("start", width=86, minwidth=74, anchor="center", stretch=False)
        self.tree.column("total", width=86, minwidth=72, anchor="center", stretch=False)

        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.pack(fill=tk.BOTH, expand=True)

    @property
    def row_count(self) -> int:
        return max(self.MIN_ROWS, self._row_count)

    def set_density(self, row_h: int, font_sz: int, head_sz: int) -> None:
        key = (int(row_h), int(font_sz), int(head_sz))
        if key == self._density_key:
            return
        self._density_key = key
        self._style.configure("Workers.Treeview", font=("Arial", font_sz), rowheight=row_h)
        self._style.configure("Workers.Treeview.Heading", font=("Arial", head_sz, "bold"))

    def update_workers(self, workers: list[WorkerSession]) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        self._row_count = max(self.MIN_ROWS, len(workers))
        self.tree.configure(height=self._row_count)
        for idx, w in enumerate(workers, start=1):
            tag = "even" if idx % 2 == 1 else "odd"
            self.tree.insert(
                "", "end", values=(idx, w.fio, w.formatted_start, w.formatted_total), tags=(tag,)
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
