# -*- coding: utf-8 -*-
import atexit
import faulthandler
import os
import platform
import socket
import sys
import tempfile
import threading
import time
import traceback
from datetime import datetime

_START_TS = time.perf_counter()
_HOST = socket.gethostname()


def _open_log_file():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(base_dir, "logs"),
        os.path.join(tempfile.gettempdir(), "erp_startup_logs"),
    ]
    for folder in candidates:
        try:
            os.makedirs(folder, exist_ok=True)
            path = os.path.join(folder, f"startup_debug_{_HOST}.log")
            fh = open(path, "a", encoding="utf-8", errors="replace", buffering=1)
            return path, fh
        except OSError:
            continue
    return None, None


_LOG_PATH, _LOG_FILE = _open_log_file()


def _write(line: str) -> None:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3]
    dt = time.perf_counter() - _START_TS
    text = f"[{now}] [+{dt:07.3f}s] [PID:{os.getpid()}] {line}\n"
    if _LOG_FILE is not None:
        try:
            _LOG_FILE.write(text)
            _LOG_FILE.flush()
            os.fsync(_LOG_FILE.fileno())
        except OSError:
            pass
    try:
        if sys.stderr:
            sys.stderr.write(text)
            sys.stderr.flush()
    except Exception:
        pass


def step(message: str) -> None:
    _write(f"STEP: {message}")


def log_exception(context: str, exc_type, exc_value, exc_tb) -> None:
    _write(f"ERROR ({context}): {exc_type.__name__}: {exc_value}")
    tb_str = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
    if _LOG_FILE is not None:
        try:
            _LOG_FILE.write(tb_str + "\n")
            _LOG_FILE.flush()
            os.fsync(_LOG_FILE.fileno())
        except OSError:
            pass
    try:
        if sys.stderr:
            sys.stderr.write(tb_str + "\n")
            sys.stderr.flush()
    except Exception:
        pass


def attach_tk_hook(root) -> None:
    def _tk_exc(exc_type, exc_value, exc_tb):
        log_exception("Tkinter callback", exc_type, exc_value, exc_tb)
    root.report_callback_exception = _tk_exc
    step("Tkinter exception hook attached")


def init_debug() -> str | None:
    _write("=" * 72)
    _write("STARTUP DEBUG SESSION STARTED")
    _write(f"Log file: {_LOG_PATH}")
    _write(f"Host: {_HOST} | OS: {platform.platform()}")
    _write(f"Python: {sys.version.splitlines()[0]} | Arch: {platform.architecture()[0]}")
    _write(f"Executable: {sys.executable}")
    _write(f"CWD: {os.getcwd()}")
    _write(f"Script dir: {os.path.dirname(os.path.abspath(__file__))}")
    _write(f"ARGV: {sys.argv}")

    if _LOG_FILE is not None:
        try:
            faulthandler.enable(file=_LOG_FILE, all_threads=True)
        except Exception as e:
            _write(f"WARN: faulthandler.enable failed: {e}")

    sys.excepthook = lambda t, v, tb: log_exception("sys.excepthook", t, v, tb)
    threading.excepthook = lambda args: log_exception(
        f"thread:{args.thread.name if args.thread else 'unknown'}",
        args.exc_type,
        args.exc_value,
        args.exc_traceback,
    )

    atexit.register(lambda: _write("ATEXIT: Python interpreter shutting down"))
    step("Debug hooks initialized")
    return _LOG_PATH