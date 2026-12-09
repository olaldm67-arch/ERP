# -*- coding: utf-8 -*-
"""
Модуль 1: config_db.py (с поддержкой локального профиля local_settings.json и переключателя среды)
Настройки подключения к MySQL, парсинг дат и углов, всплывающие подсказки (ToolTip)
и генератор иконок квадратиков статуса заказа (адаптивный).
"""

import json
import re
from datetime import datetime, date
from pathlib import Path
import tkinter as tk
import mysql.connector

BASE_DIR = Path(__file__).resolve().parent
LOCAL_SETTINGS_FILE = BASE_DIR / "local_settings.json"

# ================== БАЗОВЫЙ ОФИСНЫЙ КОНФИГ (ПО УМОЛЧАНИЮ) ==================
OFFICE_DEFAULTS = {
    "env": "OFFICE",
    "db_host": "192.168.0.10",
    "db_port": 3306,
    "db_user": "workshop",
    "db_password": "w0rK5h0p",
    "db_charset": "utf8mb4",
    "src_db": "CCALC",
    "dst_db": "workshop",
    "access_dir": r"\\sp-roshan-03\ROLL\ROLL",
    "dbf_dir": r"\\sp-roshan-03\Ccalc6.80\Data",
    "cnc_out_dir": str(BASE_DIR / "CNC_OUT"),
}

APP_ENV     = OFFICE_DEFAULTS["env"]
DB_HOST     = OFFICE_DEFAULTS["db_host"]
DB_PORT     = OFFICE_DEFAULTS["db_port"]
DB_USER     = OFFICE_DEFAULTS["db_user"]
DB_PASSWORD = OFFICE_DEFAULTS["db_password"]
DB_CHARSET  = OFFICE_DEFAULTS["db_charset"]

SRC_DB = OFFICE_DEFAULTS["src_db"]
DST_DB = OFFICE_DEFAULTS["dst_db"]

ACCESS_DIR  = OFFICE_DEFAULTS["access_dir"]
DBF_DIR     = OFFICE_DEFAULTS["dbf_dir"]
CNC_OUT_DIR = OFFICE_DEFAULTS["cnc_out_dir"]
IS_LOCAL_MODE = False


def reload_config() -> None:
    """Перечитывает local_settings.json (если файл есть и enabled=true) или сбрасывает на офис."""
    global APP_ENV, DB_HOST, DB_PORT, DB_USER, DB_PASSWORD, DB_CHARSET
    global SRC_DB, DST_DB, ACCESS_DIR, DBF_DIR, CNC_OUT_DIR, IS_LOCAL_MODE

    cfg = dict(OFFICE_DEFAULTS)
    local_active = False

    if LOCAL_SETTINGS_FILE.is_file():
        try:
            with open(LOCAL_SETTINGS_FILE, "r", encoding="utf-8-sig") as f:
                raw = json.load(f)
            if isinstance(raw, dict) and raw.get("enabled", True):
                local_active = True
                for k in cfg:
                    if k in raw and raw[k] not in (None, ""):
                        cfg[k] = raw[k]
                if "env" not in raw:
                    cfg["env"] = "LAPTOP"
        except Exception as exc:
            print(f"[config_db] Ошибка чтения {LOCAL_SETTINGS_FILE}: {exc}")

    APP_ENV     = str(cfg["env"])
    DB_HOST     = str(cfg["db_host"])
    DB_PORT     = int(cfg["db_port"])
    DB_USER     = str(cfg["db_user"])
    DB_PASSWORD = str(cfg["db_password"])
    DB_CHARSET  = str(cfg["db_charset"])
    SRC_DB      = str(cfg["src_db"])
    DST_DB      = str(cfg["dst_db"])
    ACCESS_DIR  = str(cfg["access_dir"])
    DBF_DIR     = str(cfg["dbf_dir"])
    CNC_OUT_DIR = str(cfg["cnc_out_dir"])
    IS_LOCAL_MODE = local_active or (APP_ENV.upper() != "OFFICE")


def set_local_mode(enabled: bool) -> bool:
    """Переключает флаг enabled в local_settings.json (для быстрого возврата в офис)."""
    data = {
        "enabled": bool(enabled),
        "env": "LAPTOP",
        "db_host": "127.0.0.1",
        "db_port": 3306,
        "db_user": "workshop",
        "db_password": "w0rK5h0p",
        "src_db": "CCALC",
        "dst_db": "workshop",
        "access_dir": r"C:\LocalData\ROLL",
        "dbf_dir": r"C:\LocalData\CcalcData",
        "cnc_out_dir": r"C:\LocalData\CNC_OUT",
    }
    if LOCAL_SETTINGS_FILE.is_file():
        try:
            with open(LOCAL_SETTINGS_FILE, "r", encoding="utf-8-sig") as f:
                existing = json.load(f)
            if isinstance(existing, dict):
                data.update(existing)
                data["enabled"] = bool(enabled)
        except Exception:
            pass

    with open(LOCAL_SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    reload_config()
    return IS_LOCAL_MODE


reload_config()


def get_app_path(*parts: str) -> str:
    """Возвращает абсолютный путь внутри папки проекта ERP."""
    return str(BASE_DIR.joinpath(*parts))


# Параметры раскроя по умолчанию (в мм)
DEFAULT_BAR_LENGTH = 6000.0
DEFAULT_TRIM_LOSS  = 40.0
DEFAULT_SAW_KERF   = 5.0

# Пороги неликвидного остатка (в мм)
SCRAP_LIMIT_RAMA  = 350.0
SCRAP_LIMIT_OTHER = 250.0

# Фильтр заказов: дата отгрузки строго больше 01.08.2026
MIN_SHIP_DATE = date(2026, 8, 1)


def connect_db(db_name=None):
    """Создает и возвращает подключение к БД MySQL / MariaDB."""
    target_db = db_name if db_name is not None else SRC_DB
    return mysql.connector.connect(
        host=DB_HOST,
        port=DB_PORT,
        user=DB_USER,
        password=DB_PASSWORD,
        database=target_db,
        charset=DB_CHARSET,
        connection_timeout=10,
    )


def parse_db_date(val):
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if not s or s in ("\\N", "None", "nan", "NaT"):
        return None
    s_clean = s.split(".")[0].strip() if "-" in s else s
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y",
        "%d/%m/%Y",
        "%Y/%m/%d",
    ):
        try:
            return datetime.strptime(s_clean, fmt).date()
        except ValueError:
            pass
    m1 = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", s)
    if m1:
        try:
            return date(int(m1.group(3)), int(m1.group(2)), int(m1.group(1)))
        except ValueError:
            pass
    m2 = re.search(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m2:
        try:
            return date(int(m2.group(1)), int(m2.group(2)), int(m2.group(3)))
        except ValueError:
            pass
    return None


def format_date_obj(d_obj):
    return d_obj.strftime("%d.%m.%Y") if d_obj else ""


def is_non_zero_flag(val):
    if val is None:
        return False
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val != 0
    s = str(val).strip().lower()
    if not s or s in ("0", "0.0", "false", "нет", "none", "\\n", "nan", "—", "-"):
        return False
    return True


def clean_str(val):
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s in ("None", "\\N", "nan", "NaT") else s


def parse_angle_2digits(val, ptype=1):
    default_ang = 90 if str(ptype).strip() == "3" else 45
    if val is None:
        ang_int = default_ang
    else:
        s = str(val).strip().replace(",", ".")
        if not s or s in ("\\N", "None", "nan"):
            ang_int = default_ang
        else:
            try:
                ang_int = int(round(float(s)))
            except ValueError:
                ang_int = default_ang
    return ang_int, f"{ang_int:02d}"


class ToolTip:
    def __init__(self, widget):
        self.widget = widget
        self.tipwindow = None
        self.text = ""

    def show_at(self, text, x_root, y_root):
        if self.text == text and self.tipwindow:
            self.tipwindow.wm_geometry(f"+{x_root + 14}+{y_root + 12}")
            return
        self.hide()
        if not text:
            return
        self.text = text
        self.tipwindow = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x_root + 14}+{y_root + 12}")
        lbl = tk.Label(
            tw, text=text, justify=tk.LEFT,
            background="#fef08a", foreground="#0f172a",
            relief=tk.SOLID, borderwidth=1,
            font=("Segoe UI", 9, "bold"), padx=6, pady=3,
        )
        lbl.pack()

    def hide(self):
        tw = self.tipwindow
        self.tipwindow = None
        self.text = ""
        if tw:
            tw.destroy()


class StatusIconsGenerator:
    def __init__(self):
        self._cache = {}

    def get_icon(self, stages_tuple):
        key = tuple(bool(x) for x in stages_tuple)
        if key in self._cache:
            return self._cache[key]

        sq_size = 11
        gap = 3
        pad_x = 4
        pad_y = 3
        n = len(key)
        width = pad_x * 2 + n * sq_size + max(0, n - 1) * gap
        height = pad_y * 2 + sq_size

        img = tk.PhotoImage(width=width, height=height)
        img.put("#ffffff", to=(0, 0, width, height))

        for i, is_green in enumerate(key):
            x1 = pad_x + i * (sq_size + gap)
            y1 = pad_y
            x2 = x1 + sq_size
            y2 = y1 + sq_size

            border_color = "#15803d" if is_green else "#991b1b"
            fill_color   = "#22c55e" if is_green else "#ef4444"

            img.put(border_color, to=(x1, y1, x2, y2))
            img.put(fill_color, to=(x1 + 1, y1 + 1, x2 - 1, y2 - 1))

        self._cache[key] = img
        return img