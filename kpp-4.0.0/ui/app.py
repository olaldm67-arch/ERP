#!/usr/bin/env -S python3
# -*- coding: utf-8 -*-

import os
import sys
from concurrent.futures import ThreadPoolExecutor
from typing import Optional
import tkinter as tk
from tkinter import ttk

from config import AppConfig, FONTS
from database.connection import Database
from models import Workplace, ActionResult
from services.worker_service import WorkerService
from services.detal_service import DetalService, DetalDisplayData
from ui.dialogs import ConnectionDialog, show_auto_popup
from ui.widgets import (
    DetalInfoPanel,
    StatsPanel,
    WorkersTablePanel,
    StatusIndicator,
)
from ui.construction_preview import ConstructionViewerPanel, check_ccalc_connection
from log import log_message, init_log


class Application:
    """Главное окно и тонкий координатор между UI и сервисами."""

    def __init__(
        self,
        root: tk.Tk,
        cfg: AppConfig,
        db: Database,
        worker_service: WorkerService,
        detal_service: DetalService,
    ):
        self.root = root
        self.cfg = cfg
        self.db = db
        self.worker_service = worker_service
        self.detal_service = detal_service

        self.workplace: Optional[Workplace] = None
        self.entry: Optional[tk.Entry] = None
        self.conn_dialog: Optional[ConnectionDialog] = None
        self._health_executor = ThreadPoolExecutor(max_workers=1)

        # Виджеты (инициализируются после подключения к БД)
        self.workplace_label: Optional[tk.Label] = None
        self.info_label: Optional[tk.Label] = None
        self.detal_panel: Optional[DetalInfoPanel] = None
        self.stats_panel: Optional[StatsPanel] = None
        self.workers_table: Optional[WorkersTablePanel] = None
        self.status_indicator: Optional[StatusIndicator] = None
        self.image_viewer: Optional[ConstructionViewerPanel] = None

        profile_tag = f" [Ноутбук: {self.cfg.db_host}]" if self.cfg.profile == "laptop" else ""
        self.root.title(f"Учёт рабочего времени и деталей{profile_tag}")
        self._apply_window_geometry()
        self.root.bind("<Button-1>", self._on_window_click)
        self.root.bind("<FocusOut>", self._on_focus_out)

        log_message("=== Запуск программы ===")
        log_message(
            f"Профиль: {self.cfg.profile} | БД: {self.cfg.db_host}:{self.cfg.db_port}/{self.cfg.db_name} "
            f"| CCALC: {self.cfg.ccalc_host}:{self.cfg.ccalc_port}/{self.cfg.ccalc_name}"
        )
        log_message(f"Определён IP: {self.cfg.my_ip}")

        self.conn_dialog = ConnectionDialog(self.root, on_scan_callback=self._on_pre_connect_scan)
        self._attempt_initial_connection()

    # === Подключение к БД при старте =========================================

    def _on_pre_connect_scan(self, code: str) -> None:
        if code == self.cfg.code_poweroff:
            self.shutdown_system()

    def _attempt_initial_connection(self) -> None:
        if not self.db.is_port_open(timeout=0.5):
            log_message(
                f"БД ({self.cfg.db_host}:{self.cfg.db_port}) недоступна, "
                f"повтор через {self.cfg.reconnect_ms // 1000} сек."
            )
            if self.conn_dialog:
                self.conn_dialog.set_status(f"Нет связи с БД ({self.cfg.db_host})...")
            self.root.after(self.cfg.reconnect_ms, self._attempt_initial_connection)
            return

        if not self.db.ensure_connected():
            self.root.after(self.cfg.reconnect_ms, self._attempt_initial_connection)
            return

        if self.conn_dialog:
            self.conn_dialog.destroy()
            self.conn_dialog = None

        self._init_workplace_and_ui()

    def _init_workplace_and_ui(self) -> None:
        try:
            self.workplace = self.worker_service.get_workplace(self.cfg.my_ip)
        except Exception as e:
            self._notify(f"Ошибка загрузки рабочего места: {e}", level="error")
            sys.exit(1)

        if not self.workplace:
            init_log(f"IP_{self.cfg.my_ip}", self.cfg.my_ip)
            self._notify(f"Рабочее место с IP {self.cfg.my_ip} не найдено в БД.", level="error")
            sys.exit(1)

        init_log(self.workplace.name, self.cfg.my_ip)
        log_message(
            f"Рабочее место: {self.workplace.name}, GR={self.workplace.gr}, "
            f"RAB_MAX={self.workplace.rab_max}"
        )

        self._build_main_ui()
        self._start_background_loops()

    # === Построение интерфейса ===============================================

    def _apply_window_geometry(self) -> None:
        """Подстраивает окно под реальный экран (в т.ч. ноутбук с DPI-масштабированием)."""
        sw = max(800, self.root.winfo_screenwidth())
        sh = max(600, self.root.winfo_screenheight())
        if sys.platform == "win32":
            w = min(1920, sw)
            h = min(1080, max(600, sh - 48))
            self.root.geometry(f"{w}x{h}+0+0")
            try:
                self.root.state("zoomed")
            except tk.TclError:
                pass
        else:
            w = min(1920, sw)
            h = min(1080, sh)
            self.root.geometry(f"{w}x{h}+0+0")
            try:
                self.root.attributes("-zoomed", True)
            except tk.TclError:
                pass

    def _update_window_title(self, occupied: int = 0) -> None:
        profile_tag = f" [Ноутбук: {self.cfg.db_host}]" if self.cfg.profile == "laptop" else ""
        if self.workplace is not None:
            self.root.title(
                f"Учёт рабочего времени и деталей{profile_tag}  —  "
                f"{self.workplace.name} | Максимум сотрудников: {self.workplace.rab_max} | Занято: {occupied}"
            )
        else:
            self.root.title(f"Учёт рабочего времени и деталей{profile_tag}")

    def _build_main_ui(self) -> None:
        # Первая статусная строка во всю ширину окна:
        # слева — название программы/профиль, в правом углу — рабочее место + максимум/занято
        top_status_bar = tk.Frame(self.root, bg="#e2e8f0", padx=12, pady=4)
        top_status_bar.pack(side=tk.TOP, fill=tk.X)
        tk.Frame(self.root, height=1, bg="#cbd5e1").pack(side=tk.TOP, fill=tk.X)

        profile_tag = f" [Ноутбук: {self.cfg.db_host}]" if self.cfg.profile == "laptop" else ""
        tk.Label(
            top_status_bar,
            text=f"Учёт рабочего времени и деталей{profile_tag}",
            font=("Arial", 12, "bold"),
            fg="#334155",
            bg="#e2e8f0",
        ).pack(side=tk.LEFT)

        self.info_label = tk.Label(
            top_status_bar,
            text=f"Максимум сотрудников: {self.workplace.rab_max} | Занято: 0",
            font=("Arial", 13, "bold"),
            fg="#1e293b",
            bg="#e2e8f0",
        )
        self.info_label.pack(side=tk.RIGHT)

        tk.Label(
            top_status_bar,
            text="|",
            font=("Arial", 13, "bold"),
            fg="#94a3b8",
            bg="#e2e8f0",
        ).pack(side=tk.RIGHT, padx=10)

        self.workplace_label = tk.Label(
            top_status_bar,
            text=self.workplace.name,
            font=("Arial", 15, "bold"),
            fg="#1d4ed8",
            bg="#e2e8f0",
        )
        self.workplace_label.pack(side=tk.RIGHT)

        self._update_window_title(occupied=0)

        paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        left_frame = ttk.Frame(paned)
        paned.add(left_frame, weight=1)

        self.image_viewer = ConstructionViewerPanel(paned, self.cfg)
        paned.add(self.image_viewer, weight=3)

        # Нижняя панель закрепляется ПЕРВОЙ (side=tk.BOTTOM), чтобы строка ввода штрих-кода
        # всегда оставалась видимой и не вытеснялась карточкой детали или таблицей на экранах ноутбуков.
        bottom_frame = tk.Frame(left_frame)
        bottom_frame.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=(4, 8))

        self.status_indicator = StatusIndicator(bottom_frame)
        self.status_indicator.pack(side=tk.LEFT, padx=(2, 6))

        tk.Label(
            bottom_frame, text=self.cfg.app_version, font=FONTS["f4"], fg="gray35"
        ).pack(side=tk.LEFT, padx=(0, 10))

        tk.Label(bottom_frame, text="Штрих-код:", font=FONTS["f4"]).pack(side=tk.LEFT, padx=(4, 6))

        self.entry = tk.Entry(bottom_frame, font=FONTS["f3"], width=18)
        self.entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 4))
        self.entry.bind("<Return>", self._on_scan)
        self.entry.bind("<KP_Enter>", self._on_scan)
        self.entry.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.entry.bind("<Shift-Insert>", self._on_paste_clipboard)
        self.entry.bind("<<Paste>>", self._on_paste_clipboard)
        self.entry.bind("<Button-3>", self._on_entry_context_menu)
        self.root.bind("<Control-KeyPress>", self._on_ctrl_key)
        self.entry.focus_set()

        # Карточка детали (начинается сразу сверху без прежней 2-й и 3-й строк)
        self.detal_panel = DetalInfoPanel(left_frame)
        self.detal_panel.pack(side=tk.TOP, fill=tk.X, padx=10, pady=(6, 4))

        self.stats_panel = StatsPanel(left_frame)
        self.stats_panel.pack(side=tk.TOP, fill=tk.X, padx=10, pady=3)

        self.workers_table = WorkersTablePanel(left_frame)
        self.workers_table.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(3, 4))

    def _start_background_loops(self) -> None:
        self.worker_service.close_stale_sessions(ip=self.workplace.ip, silent=False)
        self._refresh_dashboard()
        self.image_viewer.clear()

        self._loop_auto_update()
        self._loop_idle_check()
        self._loop_health_check()

    # === Обработка ввода и фокуса ============================================

    def _focus_entry(self) -> None:
        if self.entry is not None and self.entry.winfo_exists():
            self.entry.focus_set()

    def _on_window_click(self, event) -> None:
        if self.entry is not None and event.widget != self.entry:
            self._focus_entry()

    def _on_focus_out(self, _event) -> None:
        self.root.after(10, self._focus_entry)

    def _on_ctrl_key(self, event):
        """Обрабатывает Ctrl+V независимо от раскладки клавиатуры (EN/RU)."""
        keysym = (getattr(event, "keysym", "") or "").lower()
        keycode = getattr(event, "keycode", None)
        if keysym in ("v", "cyrillic_em") or keycode == 86:
            return self._on_paste_clipboard(event)
        return None

    def _on_paste_clipboard(self, _event=None):
        """Вставляет текст из буфера обмена в поле штрих-кода (очищая переносы строк)."""
        if self.entry is None or not self.entry.winfo_exists():
            return "break"
        try:
            raw = self.root.clipboard_get()
        except tk.TclError:
            return "break"
        text = "".join(str(raw).splitlines()).strip()
        if not text:
            return "break"
        self.entry.focus_set()
        try:
            if self.entry.selection_present():
                self.entry.delete(tk.SEL_FIRST, tk.SEL_LAST)
        except tk.TclError:
            pass
        self.entry.insert(tk.INSERT, text)
        return "break"

    def _on_entry_context_menu(self, event):
        """Контекстное меню ПКМ для поля штрих-кода (удобно на ноутбуке без сканера)."""
        if self.entry is None or not self.entry.winfo_exists():
            return "break"
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="Вставить (Ctrl+V)", command=self._on_paste_clipboard)
        menu.add_command(
            label="Вставить и отправить",
            command=lambda: (self._on_paste_clipboard(), self._on_scan(None)),
        )
        menu.add_separator()
        menu.add_command(label="Очистить", command=lambda: self.entry.delete(0, tk.END))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    def _on_scan(self, _event) -> None:
        if self.entry is None:
            return
        code = self.entry.get().strip()
        self.entry.delete(0, tk.END)
        if not code:
            self._focus_entry()
            return

        if code == self.cfg.code_poweroff:
            self.worker_service.close_all_on_workplace(self.workplace)
            self.shutdown_system()
            return

        if code.startswith(self.cfg.prefix_worker):
            result = self.worker_service.handle_worker_scan(code, self.workplace)
            self._apply_action_result(result, refresh_workers=True)
        else:
            result = self.detal_service.handle_detal_scan(code, self.workplace)
            self._apply_action_result(result, refresh_workers=result.success, refresh_stats=result.success)

        self._focus_entry()

    def _apply_action_result(
        self,
        result: ActionResult,
        refresh_workers: bool = False,
        refresh_stats: bool = False,
    ) -> None:
        if isinstance(result.payload, DetalDisplayData):
            data = result.payload
            self.detal_panel.show_detal(
                data.detal, data.dims, data.override_type, label_info=data.label_info
            )
            self.image_viewer.show_detal(data.detal)
        elif not result.success and result.payload is None:
            self.detal_panel.clear()

        if refresh_workers or refresh_stats:
            self._refresh_dashboard()

        self._notify(result.message, level=result.level, timeout_ms=result.timeout_ms)

    def _refresh_dashboard(self) -> None:
        try:
            workers, occupied = self.worker_service.get_dashboard_data(self.workplace.ip)
            self.workers_table.update_workers(workers)
            self.info_label.config(
                text=f"Максимум сотрудников: {self.workplace.rab_max} | Занято: {occupied}"
            )
            self._update_window_title(occupied=occupied)

            stats = self.detal_service.get_shift_stats(self.workplace.ip)
            self.stats_panel.update_stats(stats)
        except Exception as e:
            log_message(f"Ошибка обновления панели: {e}")

    # === Фоновые циклы =======================================================

    def _loop_auto_update(self) -> None:
        if self.db.ensure_connected():
            self.worker_service.close_stale_sessions(ip=self.workplace.ip, silent=True)
            self._refresh_dashboard()
        self.root.after(self.cfg.auto_update_ms, self._loop_auto_update)

    def _loop_idle_check(self) -> None:
        if self.worker_service.check_idle_and_close_if_needed(self.workplace.ip):
            self._refresh_dashboard()
            self.shutdown_system()
            return
        self.root.after(self.cfg.idle_check_ms, self._loop_idle_check)

    def _loop_health_check(self) -> None:
        """Проверка основной БД и БД чертежей CCALC в фоновом потоке без блокировки GUI."""
        def _probe():
            db_ok = self.db.is_port_open(timeout=0.4)
            if db_ok:
                self.db.ensure_connected()
            else:
                self.db.drop()

            ccalc_ok = check_ccalc_connection(self.cfg) if db_ok else False
            return db_ok, ccalc_ok

        def _on_done(future):
            if not self.root.winfo_exists():
                return
            db_ok, ccalc_ok = future.result()
            self.root.after(0, lambda: self._update_health_ui(db_ok, ccalc_ok))

        future = self._health_executor.submit(_probe)
        future.add_done_callback(_on_done)

    def _update_health_ui(self, db_ok: bool, ccalc_ok: bool) -> None:
        if self.status_indicator and self.status_indicator.winfo_exists():
            self.status_indicator.set_state(db_ok, ccalc_ok)
        self.root.after(self.cfg.reconnect_ms, self._loop_health_check)

    # === Уведомления и выключение ============================================

    def _notify(self, message: str, level: str = "info", timeout_ms: int = 5000) -> None:
        prefix = {"info": "", "error": "ОШИБКА", "warn": "ПРЕДУПРЕЖДЕНИЕ"}.get(level, "")
        log_message(f"{prefix}: {message}" if prefix else message)
        show_auto_popup(
            self.root,
            message=message,
            level=level,
            timeout_ms=timeout_ms,
            on_close=self._focus_entry,
        )

    def shutdown_system(self) -> None:
        log_message("=== Завершение программы ===")
        self._health_executor.shutdown(wait=False)
        if self.image_viewer and self.image_viewer.winfo_exists():
            self.image_viewer.destroy()
        self.db.close()
        os.system(self.cfg.power_off_cmd)
        self.root.destroy()