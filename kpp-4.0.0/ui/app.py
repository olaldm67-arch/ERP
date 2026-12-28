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
from models import Workplace, Detal, ActionResult, WorksSummary
from services.worker_service import WorkerService
from services.detal_service import DetalService, DetalDisplayData
from services.works_service import WorksService
from ui.dialogs import ConnectionDialog, WorkplaceSelectDialog, show_auto_popup
from ui.widgets import (
    DetalInfoPanel,
    WorksTablePanel,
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
        self._real_ip: int = int(cfg.my_ip)
        self._modal_open: bool = False
        self.entry: Optional[tk.Entry] = None
        self.conn_dialog: Optional[ConnectionDialog] = None
        self._health_executor = ThreadPoolExecutor(max_workers=1)
        self._works_executor = ThreadPoolExecutor(max_workers=1)
        self._works_req_id = 0
        self._current_detal: Optional[Detal] = None
        self._layout_job = None
        self._fitting_layout = False
        self.works_service = WorksService(cfg)

        # Виджеты (инициализируются после подключения к БД)
        self.left_frame: Optional[ttk.Frame] = None
        self.bottom_frame: Optional[tk.Frame] = None
        self.btn_switch_workplace: Optional[tk.Button] = None
        self.workplace_label: Optional[tk.Label] = None
        self.info_label: Optional[tk.Label] = None
        self.detal_panel: Optional[DetalInfoPanel] = None
        self.works_panel: Optional[WorksTablePanel] = None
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

    def _is_ip_spoofed(self) -> bool:
        return self.workplace is not None and self.workplace.ip != self._real_ip

    def _update_workplace_header(self) -> None:
        if self.workplace is None or self.workplace_label is None:
            return
        if self._is_ip_spoofed():
            self.workplace_label.config(
                text=f"{self.workplace.name} [IP {self.workplace.ip}]",
                fg="#b45309",
            )
        else:
            self.workplace_label.config(text=self.workplace.name, fg="#1d4ed8")

    def _update_window_title(self, occupied: int = 0) -> None:
        profile_tag = f" [Ноутбук: {self.cfg.db_host}]" if self.cfg.profile == "laptop" else ""
        if self.workplace is not None:
            spoof_tag = f" [подмена IP: {self.workplace.ip}]" if self._is_ip_spoofed() else ""
            self.root.title(
                f"Учёт рабочего времени и деталей{profile_tag}{spoof_tag}  —  "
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

        # Временная кнопка настройки (подмена IP) — СТРОГО скрыта на цеховых ПК 201..206
        if not self.cfg.is_shop_terminal:
            self.btn_switch_workplace = tk.Button(
                top_status_bar,
                text="⚙ Смена рабочего места",
                font=("Arial", 10, "bold"),
                bg="#fef3c7",
                fg="#92400e",
                activebackground="#fde68a",
                activeforeground="#78350f",
                relief=tk.GROOVE,
                bd=1,
                padx=8,
                pady=1,
                cursor="hand2",
                command=self._open_workplace_switcher,
            )
            self.btn_switch_workplace.pack(side=tk.RIGHT, padx=(0, 12))

        self._update_window_title(occupied=0)

        paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        left_frame = ttk.Frame(paned)
        self.left_frame = left_frame
        paned.add(left_frame, weight=1)

        self.image_viewer = ConstructionViewerPanel(paned, self.cfg)
        paned.add(self.image_viewer, weight=3)

        # Нижняя панель закрепляется ПЕРВОЙ (side=tk.BOTTOM), чтобы строка ввода штрих-кода
        # всегда оставалась видимой и не вытеснялась карточкой детали или таблицами.
        bottom_frame = tk.Frame(left_frame)
        self.bottom_frame = bottom_frame
        bottom_frame.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=(2, 6))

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

        # Карточка детали + таблица работ + таблица сотрудников (6 строк), все без прокрутки
        self.detal_panel = DetalInfoPanel(left_frame, on_layout_change=self._schedule_fit_left_panels)
        self.detal_panel.pack(side=tk.TOP, fill=tk.X, padx=8, pady=(4, 2))

        self.works_panel = WorksTablePanel(left_frame)
        self.works_panel.pack(side=tk.TOP, fill=tk.X, padx=8, pady=2)

        self.workers_table = WorkersTablePanel(left_frame)
        self.workers_table.pack(side=tk.TOP, fill=tk.X, padx=8, pady=(2, 2))

        left_frame.bind("<Configure>", lambda _e: self._schedule_fit_left_panels())

    def _start_background_loops(self) -> None:
        self.worker_service.close_stale_sessions(ip=self.workplace.ip, silent=False)
        self._refresh_dashboard()
        self.image_viewer.clear()

        self._loop_auto_update()
        self._loop_idle_check()
        self._loop_health_check()

    # === Обработка ввода и фокуса ============================================

    def _focus_entry(self) -> None:
        if self._modal_open:
            return
        if self.entry is not None and self.entry.winfo_exists():
            self.entry.focus_set()

    def _on_window_click(self, event) -> None:
        if self._modal_open:
            return
        if self.btn_switch_workplace is not None and event.widget == self.btn_switch_workplace:
            return
        if self.entry is not None and event.widget != self.entry:
            self._focus_entry()

    def _on_focus_out(self, _event) -> None:
        if not self._modal_open:
            self.root.after(10, self._focus_entry)

    def _open_workplace_switcher(self) -> None:
        """Открывает диалог выбора рабочего места (подмена IP). Запрещено на ПК 201..206."""
        if self.cfg.is_shop_terminal or self.workplace is None:
            return
        try:
            workplaces = self.worker_service.get_all_workplaces()
        except Exception as e:
            self._notify(f"Не удалось загрузить список рабочих мест: {e}", level="error")
            return
        if not workplaces:
            self._notify("В таблице WORKPLACE не найдено ни одного рабочего места.", level="warn")
            return

        self._modal_open = True

        def _on_close():
            self._modal_open = False
            self.root.after(20, self._focus_entry)

        WorkplaceSelectDialog(
            self.root,
            workplaces=workplaces,
            current_ip=self.workplace.ip,
            real_ip=self._real_ip,
            on_select=self._switch_workplace,
            on_close=_on_close,
        )

    def _switch_workplace(self, new_wp: Workplace) -> None:
        if self.cfg.is_shop_terminal or self.workplace is None:
            return
        if new_wp.ip == self.workplace.ip:
            return
        old_wp = self.workplace
        self.workplace = new_wp
        log_message(
            f"Смена рабочего места (подмена IP): {old_wp.name} (IP {old_wp.ip}) -> "
            f"{new_wp.name} (IP {new_wp.ip}, GR={new_wp.gr}, RAB_MAX={new_wp.rab_max})"
        )
        self._update_workplace_header()
        self._refresh_dashboard()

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
        need_works_refresh = False
        if isinstance(result.payload, DetalDisplayData):
            data = result.payload
            self._current_detal = data.detal
            self.detal_panel.show_detal(
                data.detal, data.dims, data.override_type, label_info=data.label_info
            )
            self.image_viewer.show_detal(data.detal)
            need_works_refresh = True
        elif not result.success and result.payload is None and not refresh_workers:
            self._current_detal = None
            self.detal_panel.clear()
            need_works_refresh = True

        if refresh_workers or refresh_stats:
            self._refresh_dashboard()
        elif need_works_refresh:
            self._refresh_works_async()

        self._notify(result.message, level=result.level, timeout_ms=result.timeout_ms)

    def _refresh_dashboard(self) -> None:
        try:
            workers, occupied = self.worker_service.get_dashboard_data(self.workplace.ip)
            self.workers_table.update_workers(workers)
            self._schedule_fit_left_panels()
            self.info_label.config(
                text=f"Максимум сотрудников: {self.workplace.rab_max} | Занято: {occupied}"
            )
            self._update_window_title(occupied=occupied)

            self._refresh_works_async()
        except Exception as e:
            log_message(f"Ошибка обновления панели: {e}")

    def _refresh_works_async(self) -> None:
        """Обновляет таблицу работ (За ед. / За день / За месяц) в фоновом потоке."""
        if self.workplace is None or self.works_panel is None:
            return
        self._works_req_id += 1
        req_id = self._works_req_id
        wp = self.workplace
        cur_det = self._current_detal

        def _worker():
            try:
                return self.works_service.get_works_summary(wp, current_detal=cur_det)
            except Exception as exc:
                log_message(f"Ошибка расчёта таблицы работ: {exc}")
                return None

        def _on_done(future):
            if not self.root.winfo_exists():
                return
            summary = future.result()
            if summary is not None:
                self.root.after(0, lambda: self._apply_works_summary(req_id, summary))

        fut = self._works_executor.submit(_worker)
        fut.add_done_callback(_on_done)

    def _apply_works_summary(self, req_id: int, summary: WorksSummary) -> None:
        if req_id != self._works_req_id:
            return
        if self.works_panel is not None and self.works_panel.winfo_exists():
            self.works_panel.update_works(summary)
            self._schedule_fit_left_panels()

    def _schedule_fit_left_panels(self) -> None:
        """Планирует пересчёт шрифтов и высоты строк левой панели (без прокрутки)."""
        if self._fitting_layout or self.left_frame is None:
            return
        if self._layout_job is not None:
            try:
                self.root.after_cancel(self._layout_job)
            except tk.TclError:
                pass
        self._layout_job = self.root.after(35, self._fit_left_panels)

    @staticmethod
    def _compute_left_layout_params(
        avail_h: int,
        n_works: int,
        n_workers: int,
        detal_heights_by_scale: list[tuple[float, int]],
        tables_chrome: int = 112,
    ) -> tuple[float, int, int, int]:
        """
        Подбирает (detal_scale, row_h, body_font_sz, head_font_sz) так, чтобы:
          • карточка детали (8 строк),
          • ВСЕ строки таблицы работ (n_works),
          • ВСЕ строки таблицы сотрудников (минимум 6)
        гарантированно помещались в avail_h без полос прокрутки.
        """
        total_rows = max(1, int(n_works) + int(n_workers))
        chosen_scale = detal_heights_by_scale[-1][0]
        chosen_row_h = 16

        for scale, detal_h in detal_heights_by_scale:
            tables_h = max(0, avail_h - detal_h - tables_chrome)
            row_h = tables_h // total_rows
            chosen_scale = scale
            chosen_row_h = row_h
            if row_h >= 21:
                break

        row_h = max(14, min(32, int(chosen_row_h)))
        body_sz = max(7, min(14, int(row_h * 0.48)))
        head_sz = max(7, min(13, body_sz))
        return chosen_scale, row_h, body_sz, head_sz

    def _fit_left_panels(self) -> None:
        """Динамически подстраивает шрифт карточки и высоту строк таблиц под реальную высоту окна."""
        self._layout_job = None
        if (
            self._fitting_layout
            or self.left_frame is None
            or self.detal_panel is None
            or self.works_panel is None
            or self.workers_table is None
            or self.bottom_frame is None
        ):
            return
        if not self.left_frame.winfo_exists():
            return

        total_h = self.left_frame.winfo_height()
        if total_h < 200:
            return

        self._fitting_layout = True
        try:
            self.left_frame.update_idletasks()
            bottom_h = max(36, self.bottom_frame.winfo_reqheight() + 10)
            avail_h = max(160, total_h - bottom_h - 14)

            n_works = self.works_panel.row_count
            n_workers = self.workers_table.row_count

            # Измеряем высоту карточки детали для ступеней масштаба, останавливаясь на первом комфортном
            scales = (1.0, 0.92, 0.84, 0.76, 0.68, 0.60)
            measured: list[tuple[float, int]] = []
            for sc in scales:
                self.detal_panel.apply_font_scale(sc)
                self.detal_panel.update_idletasks()
                dh = self.detal_panel.winfo_reqheight()
                measured.append((sc, dh))
                # Быстрый выход, если при текущем масштабе таблицы уже получают >= 21 px на строку
                if (avail_h - dh - 112) // max(1, n_works + n_workers) >= 21:
                    break

            best_scale, row_h, body_sz, head_sz = self._compute_left_layout_params(
                avail_h=avail_h,
                n_works=n_works,
                n_workers=n_workers,
                detal_heights_by_scale=measured,
                tables_chrome=112,
            )
            self.detal_panel.apply_font_scale(best_scale)
            self.works_panel.set_density(row_h=row_h, font_sz=body_sz, head_sz=head_sz)
            self.workers_table.set_density(row_h=row_h, font_sz=body_sz, head_sz=head_sz)
        finally:
            self._fitting_layout = False

    # === Фоновые циклы =======================================================

    def _loop_auto_update(self) -> None:
        if self.db.ensure_connected():
            if not self._is_ip_spoofed():
                self.worker_service.close_stale_sessions(ip=self.workplace.ip, silent=True)
            self._refresh_dashboard()
        self.root.after(self.cfg.auto_update_ms, self._loop_auto_update)

    def _loop_idle_check(self) -> None:
        if (not self._is_ip_spoofed()) and self.worker_service.check_idle_and_close_if_needed(self.workplace.ip):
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
        self._works_executor.shutdown(wait=False)
        if self.image_viewer and self.image_viewer.winfo_exists():
            self.image_viewer.destroy()
        self.db.close()
        os.system(self.cfg.power_off_cmd)
        self.root.destroy()