# -*- coding: utf-8 -*-
"""
Модуль 7: screen_migration.py (Версия 5.8)
Визуальный интерфейс для запуска синхронизации MS Access и DBF в MySQL.
После обновления баз автоматически запускается выгрузка JPG из DBT.
Потокобезопасное обновление виджетов с защитой от закрытия окна во время работы.
"""

import tkinter as tk
from tkinter import ttk, messagebox
import threading
import logging

import migration_engine
import jpg_extractor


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
    def __init__(self, parent, on_back_to_vybor=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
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
            ttk.Button(top_bar, text="← К Выбору заказов", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 10))

        self.btn_start = tk.Button(
            top_bar,
            text="▶ ЗАПУСТИТЬ СИНХРОНИЗАЦИЮ БД",
            bg="#2563eb", fg="#ffffff",
            activebackground="#1d4ed8", activeforeground="#ffffff",
            font=("Segoe UI", 10, "bold"),
            relief=tk.FLAT, padx=16, pady=6, cursor="hand2",
            command=self.start_migration
        )
        self.btn_start.pack(side=tk.LEFT)

        self.lbl_status = ttk.Label(top_bar, text="Готов к работе", font=("Segoe UI", 9, "bold"), foreground="#475569")
        self.lbl_status.pack(side=tk.LEFT, padx=15)

        env_bar = ttk.Frame(self, padding=(10, 2))
        env_bar.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(
            env_bar,
            text=f"Режим: {config_db.APP_ENV} ({config_db.DB_HOST})  |  Access: {config_db.ACCESS_DIR}  |  DBF: {config_db.DBF_DIR}",
            font=("Segoe UI", 8),
            foreground="#334155",
        ).pack(side=tk.LEFT)

        # --- ОБЛАСТЬ ЛОГОВ ---
        log_frame = ttk.LabelFrame(self, text=" Журнал синхронизации (Лог операций) ", padding=8)
        log_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=5)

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
            "Запустить синхронизацию MS Access, миграцию DBF в MySQL и выгрузку эскизов JPG?\n\n"
            "Во время работы не закрывайте программу."
        )
        if not confirm:
            return

        self.is_running = True
        self.btn_start.configure(state="disabled", bg="#94a3b8")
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
        try:
            rc = migration_engine.main()

            if rc == 0:
                self._safe_ui(lambda: self.lbl_status.configure(
                    text="БД обновлена. Извлечение эскизов JPG...", foreground="#b45309"
                ))

                try:
                    jpg_extractor.extract_jpgs()
                    self._safe_ui(lambda: self.lbl_status.configure(
                        text="✅ Синхронизация БД и выгрузка JPG успешно завершены", foreground="#15803d"
                    ))
                except Exception as img_err:
                    log.error(f"❌ Ошибка при выгрузке JPG: {img_err}")
                    self._safe_ui(lambda: self.lbl_status.configure(
                        text="⚠ БД обновлена, но произошла ошибка при выгрузке JPG", foreground="#b45309"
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
            self._safe_ui(lambda: self.btn_start.configure(state="normal", bg="#2563eb"))