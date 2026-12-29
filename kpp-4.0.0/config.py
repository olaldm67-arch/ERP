#!/usr/bin/env -S python3
# -*- coding: utf-8 -*-

import os
import sys
import json
import socket
import subprocess
import configparser
from dataclasses import dataclass

_BASE_DIR = os.path.dirname(os.path.abspath(__file__))
_CONFIG_PATH = os.path.join(_BASE_DIR, "config.ini")
_LOCAL_SETTINGS_PATH = os.path.join(_BASE_DIR, "local_settings.json")


# Диапазон IP цеховых терминалов (201..206), на которых кнопка подмены IP полностью скрыта
SHOP_TERMINAL_IPS = frozenset(range(201, 207))


@dataclass(frozen=True)
class AppConfig:
    platform: str
    profile: str
    my_ip: int
    power_off_cmd: str

    db_host: str
    db_port: int
    db_user: str
    db_password: str
    db_name: str
    db_charset: str

    ccalc_host: str
    ccalc_port: int
    ccalc_user: str
    ccalc_password: str
    ccalc_name: str
    ccalc_charset: str

    app_version: str
    code_poweroff: str
    prefix_worker: str
    auto_update_ms: int
    reconnect_ms: int

    idle_after_hour: int
    idle_timeout_sec: int
    idle_check_ms: int
    is_shop_terminal: bool = False


FONTS = {
    "title":  ("Play", 36, "bold"),
    "f1":     ("Arial", 20),
    "f2":     ("Arial", 18),
    "f3":     ("Arial", 16),
    "f4":     ("Arial", 14),
    "f1b":    ("Arial", 20, "bold"),
    "f2b":    ("Arial", 18, "bold"),
    "f3b":    ("Arial", 16, "bold"),
    "f4b":    ("Arial", 14, "bold"),
}


def _get_local_ips() -> list:
    """Возвращает список локальных IPv4-адресов текущей машины (без 127.0.0.1)."""
    ips = set()
    try:
        hostname = socket.gethostname()
        for info in socket.getaddrinfo(hostname, None, socket.AF_INET):
            ip = info[4][0]
            if ip and not ip.startswith("127."):
                ips.add(ip)
    except Exception:
        pass
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("192.168.0.10", 3306))
            ip = s.getsockname()[0]
            if ip and not ip.startswith("127."):
                ips.add(ip)
    except Exception:
        pass
    return sorted(ips)


def _is_tcp_reachable(host: str, port: int, timeout: float = 0.4) -> bool:
    """Быстрая проверка доступности TCP-порта."""
    try:
        with socket.create_connection((host, port), timeout=timeout):
            return True
    except OSError:
        return False


def _read_local_settings_profile(settings_path: str = _LOCAL_SETTINGS_PATH) -> str:
    """
    Читает переопределение профиля из local_settings.json (совместимо с основной ERP):
    поддерживает ключи "profile" / "mode" / "env" со значениями:
      office / офис, laptop / ноутбук / local, auto / авто.
    """
    if not os.path.isfile(settings_path):
        return ""
    try:
        with open(settings_path, "r", encoding="utf-8-sig") as f:
            raw = json.load(f)
        if isinstance(raw, dict):
            for key in ("profile", "mode", "env"):
                val = str(raw.get(key) or "").strip().lower()
                if val in ("office", "офис"):
                    return "office"
                if val in ("laptop", "ноутбук", "local", "локальный"):
                    return "laptop"
                if val in ("auto", "авто"):
                    return "auto"
    except Exception:
        pass
    return ""


def _resolve_profile(
    parser: configparser.ConfigParser,
    office_host: str,
    office_port: int,
    local_settings_path: str = _LOCAL_SETTINGS_PATH,
) -> str:
    """
    Определяет активный профиль ('office' или 'laptop'):
      1) переменная окружения KPP_PROFILE;
      2) файл local_settings.json (как в основной ERP);
      3) параметр [app] profile в config.ini;
      4) автоопределение (если указан 'auto'):
         - если локальный IP == office_ip (192.168.0.99) или в подсети office_subnet (192.168.0.) -> 'office';
         - иначе если офисный сервер БД доступен по TCP -> 'office';
         - иначе -> 'laptop'.
    """
    env_prof = str(os.environ.get("KPP_PROFILE") or "").strip().lower()
    if env_prof in ("office", "офис"):
        return "office"
    if env_prof in ("laptop", "ноутбук", "local"):
        return "laptop"

    json_prof = _read_local_settings_profile(local_settings_path)
    if json_prof in ("office", "laptop"):
        return json_prof

    ini_prof = parser.get("app", "profile", fallback="auto").strip().lower()
    if ini_prof in ("office", "офис"):
        return "office"
    if ini_prof in ("laptop", "ноутбук", "local"):
        return "laptop"

    # Автоопределение (по аналогии с основной ERP)
    office_ip = parser.get("app", "office_ip", fallback="192.168.0.99").strip()
    office_subnet = parser.get("app", "office_subnet", fallback="192.168.0.").strip()
    local_ips = _get_local_ips()

    if office_ip and office_ip in local_ips:
        return "office"
    if office_subnet and any(ip.startswith(office_subnet) for ip in local_ips):
        return "office"
    if _is_tcp_reachable(office_host, office_port, timeout=0.4):
        return "office"
    return "laptop"


def _detect_local_ip_octet(target_host: str, target_port: int = 3306) -> int:
    """
    Определяет последний октет локального IP через таблицу маршрутизации ОС
    по направлению к серверу БД (пакеты в сеть не отправляются).
    """
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect((target_host, target_port))
            local_ip = s.getsockname()[0]
            return int(local_ip.split(".")[-1])
    except Exception:
        pass

    # Резервный вариант
    try:
        out = subprocess.run(
            ["hostname", "-I"], capture_output=True, text=True, check=True
        ).stdout.strip()
        if out:
            last_ip = out.split()[-1]
            return int(last_ip.split(".")[-1])
    except Exception:
        pass

    return 0


def _detect_all_local_octets(target_host: str, target_port: int = 3306) -> set[int]:
    """Возвращает множество последних октетов всех реальных не-loopback IPv4 адресов текущего ПК."""
    octets: set[int] = set()
    for ip_str in _get_local_ips():
        try:
            octets.add(int(ip_str.split(".")[-1]))
        except Exception:
            pass

    route_oct = _detect_local_ip_octet(target_host, target_port)
    if route_oct > 0:
        octets.add(route_oct)

    if sys.platform == "linux":
        try:
            out = subprocess.run(
                ["hostname", "-I"], capture_output=True, text=True, check=True
            ).stdout.strip()
            for tok in out.split():
                if "." in tok and not tok.startswith("127."):
                    try:
                        octets.add(int(tok.split(".")[-1]))
                    except Exception:
                        pass
        except Exception:
            pass

    return octets


def is_shop_terminal_machine(my_ip: int, local_octets: set[int]) -> bool:
    """
    Возвращает True, если программа запущена на цеховом компьютере (IP .201 .. .206).
    Проверяет и итоговый стартовый my_ip, и все реальные сетевые интерфейсы ПК.
    """
    if int(my_ip or 0) in SHOP_TERMINAL_IPS:
        return True
    return bool(set(local_octets or ()) & SHOP_TERMINAL_IPS)


def load_config(
    config_path: str = _CONFIG_PATH,
    local_settings_path: str = _LOCAL_SETTINGS_PATH,
) -> AppConfig:
    """Загружает конфигурацию из INI-файла с поддержкой профилей Офис / Ноутбук."""
    parser = configparser.ConfigParser()
    if os.path.exists(config_path):
        parser.read(config_path, encoding="utf-8")

    platform = sys.platform
    hostname = socket.gethostname()

    office_host = (
        parser.get("database", "host_dev", fallback="192.168.88.200")
        if hostname == "cybstation"
        else parser.get("database", "host", fallback="192.168.0.10")
    )
    office_port = parser.getint("database", "port", fallback=3306)

    profile = _resolve_profile(
        parser,
        office_host=office_host,
        office_port=office_port,
        local_settings_path=local_settings_path,
    )

    if profile == "laptop":
        db_host = parser.get("database_laptop", "host", fallback="127.0.0.1")
        db_port = parser.getint("database_laptop", "port", fallback=3306)
        db_user = parser.get(
            "database_laptop", "user",
            fallback=parser.get("database", "user", fallback="workshop"),
        )
        db_password = parser.get(
            "database_laptop", "password",
            fallback=parser.get("database", "password", fallback="w0rK5h0p"),
        )
        db_name = parser.get(
            "database_laptop", "name",
            fallback=parser.get("database", "name", fallback="workshop"),
        )
        db_charset = parser.get(
            "database_laptop", "charset",
            fallback=parser.get("database", "charset", fallback="utf8"),
        )

        ccalc_host = parser.get("ccalc_database_laptop", "host", fallback=db_host)
        ccalc_port = parser.getint("ccalc_database_laptop", "port", fallback=db_port)
        ccalc_user = parser.get("ccalc_database_laptop", "user", fallback=db_user)
        ccalc_password = parser.get("ccalc_database_laptop", "password", fallback=db_password)
        ccalc_name = parser.get(
            "ccalc_database_laptop", "name",
            fallback=parser.get("ccalc_database", "name", fallback="CCALC"),
        )
        ccalc_charset = parser.get(
            "ccalc_database_laptop", "charset",
            fallback=parser.get("ccalc_database", "charset", fallback="utf8mb4"),
        )
    else:
        db_host = office_host
        db_port = office_port
        db_user = parser.get("database", "user", fallback="workshop")
        db_password = parser.get("database", "password", fallback="w0rK5h0p")
        db_name = parser.get("database", "name", fallback="workshop")
        db_charset = parser.get("database", "charset", fallback="utf8")

        ccalc_host = (
            parser.get("ccalc_database", "host_dev", fallback=db_host)
            if hostname == "cybstation"
            else parser.get("ccalc_database", "host", fallback=db_host)
        )
        ccalc_port = parser.getint("ccalc_database", "port", fallback=db_port)
        ccalc_user = parser.get("ccalc_database", "user", fallback=db_user)
        ccalc_password = parser.get("ccalc_database", "password", fallback=db_password)
        ccalc_name = parser.get("ccalc_database", "name", fallback="CCALC")
        ccalc_charset = parser.get("ccalc_database", "charset", fallback="utf8mb4")

    if platform == "linux":
        power_off_cmd = "systemctl poweroff"
        if profile == "laptop":
            my_ip = parser.getint(
                "app", "my_ip_laptop",
                fallback=parser.getint("app", "my_ip", fallback=99),
            )
        else:
            my_ip = parser.getint("app", "my_ip", fallback=0) or _detect_local_ip_octet(db_host, db_port)
    elif platform == "win32":
        power_off_cmd = "shutdown -t 00 -S"
        if profile == "laptop":
            my_ip = parser.getint(
                "app", "my_ip_laptop",
                fallback=parser.getint("app", "my_ip", fallback=99),
            )
        else:
            my_ip = parser.getint("app", "my_ip", fallback=99)
    else:
        raise RuntimeError(f"Неподдерживаемая ОС: {platform}")

    local_octets = _detect_all_local_octets(db_host, db_port)
    is_shop_terminal = is_shop_terminal_machine(my_ip, local_octets)

    return AppConfig(
        platform=platform,
        profile=profile,
        my_ip=my_ip,
        power_off_cmd=power_off_cmd,
        db_host=db_host,
        db_port=db_port,
        db_user=db_user,
        db_password=db_password,
        db_name=db_name,
        db_charset=db_charset,
        ccalc_host=ccalc_host,
        ccalc_port=ccalc_port,
        ccalc_user=ccalc_user,
        ccalc_password=ccalc_password,
        ccalc_name=ccalc_name,
        ccalc_charset=ccalc_charset,
        app_version=parser.get("app", "version", fallback="v 4.3.7"),
        code_poweroff=parser.get("app", "code_poweroff", fallback="12345"),
        prefix_worker=parser.get("app", "prefix_worker", fallback="2200"),
        auto_update_ms=parser.getint("app", "auto_update_ms", fallback=60_000),
        reconnect_ms=parser.getint("app", "reconnect_ms", fallback=5_000),
        idle_after_hour=parser.getint("idle", "after_hour", fallback=17),
        idle_timeout_sec=parser.getint("idle", "timeout_sec", fallback=3600),
        idle_check_ms=parser.getint("idle", "check_ms", fallback=60_000),
        is_shop_terminal=is_shop_terminal,
    )
