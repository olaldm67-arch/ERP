#!/usr/bin/env -S python3
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import ttk
from typing import Callable, Optional
from config import FONTS
from models import Workplace


def show_auto_popup(
    parent: tk.Misc,
    message: str,
    level: str = "info",
    title: Optional[str] = None,
    timeout_ms: int = 5000,
    on_close: Optional[Callable[[], None]] = None,
) -> None:
    """Показывает модальное уведомление с автозакрытием."""
    if title is None:
        title = {"info": "Информация", "error": "Ошибка", "warn": "Предупреждение"}.get(
            level, "Информация"
        )

    win = tk.Toplevel(parent)
    win.title(title)
    win_w, win_h = 600, 200
    x = (win.winfo_screenwidth() - win_w) // 2
    y = (win.winfo_screenheight() - win_h) // 2
    win.geometry(f"{win_w}x{win_h}+{x}+{y}")
    win.resizable(False, False)
    win.transient(parent)
    win.grab_set()

    border_color = "red" if level in ("error", "warn") else "green"
    frame = tk.Frame(
        win,
        bd=5,
        relief="flat",
        highlightbackground=border_color,
        highlightcolor=border_color,
        highlightthickness=5,
    )
    frame.pack(fill=tk.BOTH, expand=True, padx=3, pady=3)

    tk.Label(
        frame, text=message, font=FONTS["f1b"], justify="center", wraplength=550
    ).pack(expand=True, padx=10, pady=10)

    def _close():
        if win.winfo_exists():
            win.destroy()
        if on_close:
            on_close()

    win.after(timeout_ms, _close)


class ConnectionDialog(tk.Toplevel):
    """Стартовое модальное окно ожидания БД с поддержкой сканирования 12345."""

    def __init__(self, parent: tk.Misc, on_scan_callback: Callable[[str], None]):
        super().__init__(parent)
        self.on_scan_callback = on_scan_callback

        self.title("Подключение к базе данных")
        self.geometry("600x250")
        self.transient(parent)
        self.grab_set()
        self.resizable(False, False)
        self.update_idletasks()
        x = (self.winfo_screenwidth() - 600) // 2
        y = (self.winfo_screenheight() - 250) // 2
        self.geometry(f"+{x}+{y}")

        frame = tk.Frame(self, bd=0, relief="flat")
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        self.status_label = tk.Label(
            frame, text="Подключение к БД...", font=FONTS["f1"], justify="center"
        )
        self.status_label.pack(pady=10)

        self.entry = tk.Entry(frame, font=FONTS["f1"], width=15)
        self.entry.pack(pady=10)
        self.entry.bind("<Return>", self._handle_enter)
        self.entry.bind("<KP_Enter>", self._handle_enter)
        self.entry.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.entry.bind("<Shift-Insert>", self._on_paste)
        self.entry.bind("<<Paste>>", self._on_paste)
        self.entry.focus_set()

    def _on_ctrl_key(self, event):
        keysym = (getattr(event, "keysym", "") or "").lower()
        keycode = getattr(event, "keycode", None)
        if keysym in ("v", "cyrillic_em") or keycode == 86:
            return self._on_paste(event)
        return None

    def _on_paste(self, _event=None):
        try:
            raw = self.clipboard_get()
        except tk.TclError:
            return "break"
        text = "".join(str(raw).splitlines()).strip()
        if text:
            try:
                if self.entry.selection_present():
                    self.entry.delete(tk.SEL_FIRST, tk.SEL_LAST)
            except tk.TclError:
                pass
            self.entry.insert(tk.INSERT, text)
        return "break"

    def _handle_enter(self, _event) -> None:
        code = self.entry.get().strip()
        self.entry.delete(0, tk.END)
        if code:
            self.on_scan_callback(code)

    def set_status(self, text: str) -> None:
        if self.winfo_exists():
            self.status_label.config(text=text)


class WorkplaceSelectDialog(tk.Toplevel):
    """Временное окно выбора рабочего места (подмена IP для настройки программы)."""

    GR_LABELS = {
        1: "1 (Рамы)",
        2: "2 (Рамы)",
        3: "3 (Створки)",
        4: "4 (Створки)",
        5: "5 (Рамы+Створки)",
        6: "6 (Рамы+Створки)",
    }

    def __init__(
        self,
        parent: tk.Misc,
        workplaces: list[Workplace],
        current_ip: int,
        real_ip: int,
        on_select: Callable[[Workplace], None],
        on_close: Optional[Callable[[], None]] = None,
    ):
        super().__init__(parent)
        self._workplaces = list(workplaces)
        self._by_ip = {w.ip: w for w in self._workplaces}
        self._current_ip = current_ip
        self._real_ip = real_ip
        self._on_select = on_select
        self._on_close = on_close

        self.title("Смена рабочего места (подмена IP)")
        self.transient(parent)
        self.grab_set()
        self.resizable(True, True)
        self.minsize(520, 260)

        # Рассчитываем высоту окна и строк так, чтобы все рабочие места помещались без прокрутки
        scr_h = max(600, self.winfo_screenheight())
        max_win_h = max(320, int(scr_h * 0.85))
        n_rows = max(1, len(self._workplaces))
        chrome_h = 150
        row_h = min(28, max(16, (max_win_h - chrome_h) // n_rows))
        font_sz = max(8, min(12, int(row_h * 0.48)))
        win_w = 620
        win_h = min(max_win_h, chrome_h + n_rows * row_h)

        self.update_idletasks()
        x = max(20, (self.winfo_screenwidth() - win_w) // 2)
        y = max(20, (scr_h - win_h) // 2)
        self.geometry(f"{win_w}x{win_h}+{x}+{y}")

        top_info = tk.Frame(self, bg="#f1f5f9", padx=12, pady=8)
        top_info.pack(side=tk.TOP, fill=tk.X)
        mode_note = (
            f"Исходный IP: {real_ip}   |   Активный IP: {current_ip}"
            + (" (подмена)" if current_ip != real_ip else "")
        )
        tk.Label(
            top_info,
            text=mode_note,
            font=("Arial", 11, "bold"),
            fg="#b45309" if current_ip != real_ip else "#1e293b",
            bg="#f1f5f9",
            anchor="w",
        ).pack(fill=tk.X)

        body = tk.Frame(self, padx=10, pady=8)
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        style = ttk.Style(self)
        style.configure("WpPick.Treeview", font=("Arial", font_sz), rowheight=row_h)
        style.configure("WpPick.Treeview.Heading", font=("Arial", max(8, font_sz - 1), "bold"))

        self.tree = ttk.Treeview(
            body,
            columns=("ip", "name", "gr", "rab_max"),
            show="headings",
            height=n_rows,
            selectmode="browse",
            style="WpPick.Treeview",
        )
        self.tree.heading("ip", text="IP", anchor="center")
        self.tree.heading("name", text="Рабочее место", anchor="w")
        self.tree.heading("gr", text="Группа (GR)", anchor="center")
        self.tree.heading("rab_max", text="Макс. сотр.", anchor="center")

        self.tree.column("ip", width=70, anchor="center", stretch=False)
        self.tree.column("name", width=250, anchor="w", stretch=True)
        self.tree.column("gr", width=165, anchor="center", stretch=False)
        self.tree.column("rab_max", width=95, anchor="center", stretch=False)

        self.tree.tag_configure("current", background="#dbeafe", font=("Arial", font_sz, "bold"))
        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")

        self.tree.pack(fill=tk.BOTH, expand=True)

        selected_iid = None
        for idx, wp in enumerate(self._workplaces):
            iid = str(wp.ip)
            gr_txt = self.GR_LABELS.get(wp.gr, str(wp.gr))
            tag = "current" if wp.ip == current_ip else ("even" if idx % 2 == 0 else "odd")
            self.tree.insert("", "end", iid=iid, values=(wp.ip, wp.name, gr_txt, wp.rab_max), tags=(tag,))
            if wp.ip == current_ip:
                selected_iid = iid

        if selected_iid is not None:
            self.tree.selection_set(selected_iid)
            self.tree.focus(selected_iid)
            self.tree.see(selected_iid)

        self.tree.bind("<Double-1>", self._confirm)
        self.tree.bind("<Return>", self._confirm)
        self.bind("<Escape>", self._cancel)
        self.protocol("WM_DELETE_WINDOW", self._cancel)

        btn_bar = tk.Frame(self, padx=10, pady=8)
        btn_bar.pack(side=tk.BOTTOM, fill=tk.X)

        if current_ip != real_ip and real_ip in self._by_ip:
            tk.Button(
                btn_bar,
                text=f"Вернуть исходный (IP {real_ip})",
                font=("Arial", 11),
                bg="#fef3c7",
                fg="#92400e",
                padx=10,
                pady=4,
                command=self._reset_to_real,
            ).pack(side=tk.LEFT)

        tk.Button(
            btn_bar,
            text="Отмена",
            font=("Arial", 11),
            padx=12,
            pady=4,
            command=self._cancel,
        ).pack(side=tk.RIGHT, padx=(6, 0))

        tk.Button(
            btn_bar,
            text="Выбрать",
            font=("Arial", 11, "bold"),
            bg="#2563eb",
            fg="#ffffff",
            activebackground="#1d4ed8",
            activeforeground="#ffffff",
            padx=14,
            pady=4,
            command=self._confirm,
        ).pack(side=tk.RIGHT)

        self.tree.focus_set()

    def _finish(self, chosen: Optional[Workplace] = None) -> None:
        if self.winfo_exists():
            self.destroy()
        if chosen is not None:
            self._on_select(chosen)
        if self._on_close is not None:
            self._on_close()

    def _confirm(self, _event=None) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        try:
            ip_val = int(sel[0])
        except ValueError:
            return
        wp = self._by_ip.get(ip_val)
        if wp is not None:
            self._finish(wp)

    def _reset_to_real(self) -> None:
        wp = self._by_ip.get(self._real_ip)
        if wp is not None:
            self._finish(wp)

    def _cancel(self, _event=None) -> None:
        self._finish(None)
