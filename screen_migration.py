# -*- coding: utf-8 -*-
"""
Модуль 7: screen_migration.py (Версия 6.0)
Визуальный интерфейс для запуска синхронизации MS Access и DBF в MySQL.
  - Полностью убрана выгрузка растровых JPG.
  - Поддержка работы в компактном всплывающем окне `MigrationDialog` поверх экрана «Заказы»
    с защитой от закрытия во время работы и автообновлением таблицы заказов после завершения.
  - Потокобезопасное обновление виджетов.
"""

import tkinter as tk
from tkinter import ttk, messagebox
import threading
import logging

import migration_engine


class TextHandler(logging.Handler):
    """Потокобезопасный перехватчик логов для вывода их в виджет Text Tkinter."""
    def __init__(self, text_widget):
        super().__init__()
        self.text_widget = text_widget
        self.closed = False

    def emit(self, record):
        if self.closed:
            return
        msg = self.format(record)
        try:
            if self.text_widget.winfo_exists():
                self.text_widget.after(0, self.append_text, msg)
        except (tk.TclError, RuntimeError):
            self.closed = True

    def append_text(self, msg):
        if self.closed:
            return
        try:
            if not self.text_widget.winfo_exists():
                self.closed = True
                return
            self.text_widget.configure(state="normal")
            self.text_widget.insert(tk.END, msg + "\n")
            self.text_widget.see(tk.END)
            self.text_widget.configure(state="disabled")
        except (tk.TclError, RuntimeError):
            self.closed = True


class MigrationFrame(ttk.Frame):
    def __init__(self, parent, on_back_to_vybor=None, on_migration_finished=None, on_close=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.on_migration_finished = on_migration_finished
        self.on_close = on_close
        self.is_running = False
        self._log_handler = None

        self._build_ui()
        self.bind("<Destroy>", self._on_destroy)

    def _build_ui(self):
        import config_db

        # --- ВЕРХНЯЯ ПАНЕЛЬ ---
        top_bar = ttk.Frame(self, padding=(10, 8))
        top_bar.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            ttk.Button(top_bar, text="← К Заказам", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 10))

        self.btn_start = tk.Button(
            top_bar,
            text="▶ ЗАПУСТИТЬ СИНХРОНИЗАЦИЮ БД",
            bg="#2563eb", fg="#ffffff",
            activebackground="#1d4ed8", activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT, padx=14, pady=5, cursor="hand2",
            command=self.start_migration
        )
        self.btn_start.pack(side=tk.LEFT)

        self.lbl_status = ttk.Label(top_bar, text="Готов к работе", font=("Segoe UI", 9, "bold"), foreground="#475569")
        self.lbl_status.pack(side=tk.LEFT, padx=12)

        if self.on_close:
            self.btn_close = ttk.Button(top_bar, text="✕ Закрыть", command=self.on_close)
            self.btn_close.pack(side=tk.RIGHT)

        env_bar = ttk.Frame(self, padding=(10, 2))
        env_bar.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(
            env_bar,
            text=f"Режим: {config_db.APP_ENV} ({config_db.DB_HOST})  |  Access: {config_db.ACCESS_DIR}  |  DBF: {config_db.DBF_DIR}",
            font=("Segoe UI", 8),
            foreground="#334155",
        ).pack(side=tk.LEFT)

        # --- ОБЛАСТЬ ЛОГОВ ---
        log_frame = ttk.LabelFrame(self, text=" Журнал синхронизации (Лог операций) ", padding=6)
        log_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(4, 8))

        self.txt_logs = tk.Text(log_frame, font=("Consolas", 9), bg="#0f172a", fg="#e2e8f0", wrap="word")
        sb_y = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.txt_logs.yview)
        self.txt_logs.configure(yscrollcommand=sb_y.set, state="disabled")

        self.txt_logs.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)

    def _safe_ui(self, callback):
        """Безопасно планирует обновление UI из фонового потока."""
        try:
            if self.winfo_exists():
                def _run():
                    try:
                        if self.winfo_exists():
                            callback()
                    except (tk.TclError, RuntimeError):
                        pass
                self.after(0, _run)
        except (tk.TclError, RuntimeError):
            pass

    def _detach_log_handler(self):
        if self._log_handler is not None:
            self._log_handler.closed = True
            log = logging.getLogger('sync')
            if self._log_handler in log.handlers:
                log.removeHandler(self._log_handler)
            self._log_handler = None

    def _on_destroy(self, event):
        if event.widget is self:
            self._detach_log_handler()

    def start_migration(self):
        if self.is_running:
            return

        confirm = messagebox.askyesno(
            "Подтверждение",
            "Запустить синхронизацию MS Access и миграцию DBF в MySQL?\n\n"
            "Во время работы не закрывайте окно.",
            parent=self.winfo_toplevel(),
        )
        if not confirm:
            return

        self.is_running = True
        self.btn_start.configure(state="disabled", bg="#94a3b8")
        if hasattr(self, "btn_close"):
            self.btn_close.configure(state="disabled")
        self.lbl_status.configure(text="Выполняется обновление БД (Access / DBF)...", foreground="#b45309")

        self.txt_logs.configure(state="normal")
        self.txt_logs.delete("1.0", tk.END)
        self.txt_logs.configure(state="disabled")

        # Подключаем перехватчик логов, не удаляя FileHandler-ы
        log = logging.getLogger('sync')
        self._detach_log_handler()
        for h in list(log.handlers):
            if isinstance(h, TextHandler):
                h.closed = True
                log.removeHandler(h)

        th = TextHandler(self.txt_logs)
        th.setFormatter(logging.Formatter('%(asctime)s | %(message)s', datefmt='%H:%M:%S'))
        log.addHandler(th)
        log.setLevel(logging.INFO)
        self._log_handler = th

        thread = threading.Thread(target=self._run_migration_thread, daemon=True)
        thread.start()

    def _run_migration_thread(self):
        log = logging.getLogger('sync')
        success = False
        try:
            rc = migration_engine.main()
            success = (rc == 0)

            if success:
                self._safe_ui(lambda: self.lbl_status.configure(
                    text="✅ Синхронизация БД успешно завершена", foreground="#15803d"
                ))
            else:
                self._safe_ui(lambda: self.lbl_status.configure(
                    text="❌ Миграция БД завершена с ошибками", foreground="#b91c1c"
                ))

        except Exception as e:
            self._safe_ui(lambda: self.lbl_status.configure(
                text="❌ Критическая ошибка выполнения", foreground="#b91c1c"
            ))
            log.exception(f"Критическая ошибка: {e}")

        finally:
            self.is_running = False

            def _finish_ui():
                self.btn_start.configure(state="normal", bg="#2563eb")
                if hasattr(self, "btn_close"):
                    self.btn_close.configure(state="normal")
                if self.on_migration_finished:
                    try:
                        self.on_migration_finished(success)
                    except Exception:
                        pass

            self._safe_ui(_finish_ui)


class MigrationDialog(tk.Toplevel):
    """Компактное всплывающее окно миграции БД поверх главного окна «Заказы»."""

    def __init__(self, parent, on_migration_finished=None):
        super().__init__(parent)
        self.title("Добавление данных — Синхронизация БД")
        self.transient(parent)
        self.minsize(640, 360)

        win_w, win_h = 800, 470
        scr_w, scr_h = self.winfo_screenwidth(), self.winfo_screenheight()
        try:
            px = parent.winfo_rootx() + (parent.winfo_width() - win_w) // 2
            py = parent.winfo_rooty() + (parent.winfo_height() - win_h) // 2
        except Exception:
            px, py = (scr_w - win_w) // 2, (scr_h - win_h) // 2
        px = max(20, min(px, scr_w - win_w - 20))
        py = max(20, min(py, scr_h - win_h - 45))
        self.geometry(f"{win_w}x{win_h}+{px}+{py}")

        self.frame = MigrationFrame(
            self,
            on_back_to_vybor=None,
            on_migration_finished=on_migration_finished,
            on_close=self.try_close,
        )
        self.frame.pack(fill=tk.BOTH, expand=True)

        self.protocol("WM_DELETE_WINDOW", self.try_close)
        self.bind("<Escape>", lambda _e: self.try_close())

    def try_close(self):
        if self.frame.is_running:
            messagebox.showwarning(
                "Синхронизация выполняется",
                "Дождитесь завершения синхронизации БД перед закрытием окна.",
                parent=self,
            )
            return
        self.destroy()
