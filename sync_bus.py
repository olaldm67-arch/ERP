# -*- coding: utf-8 -*-
"""
Модуль 23: sync_bus.py (Версия 1.1 — добавлена область UCHET)
Шина многопользовательской синхронизации и блокировок через MySQL (`CCALC.ERP_SYNC_STATE`):
  - Хранит ревизии (`rev`), время и автора последнего изменения по областям:
    ORDERS, SVOD, RASKROI, LIST11, NOM.
  - Различает собственные изменения и изменения с других рабочих мест (`CLIENT_ID`),
    чтобы не перегружать экран после собственного клика, но мгновенно подхватывать
    изменения коллег раз в N секунд.
  - Серверная проверка свежести (`is_area_fresh` через MySQL `NOW()`), чтобы только один ПК
    в офисе читал `2010.mdb` каждые 20 минут, а остальные подхватывали результат из MySQL.
  - Обёртки для именованных блокировок `GET_LOCK` / `RELEASE_LOCK`.
"""

import os
import socket
import uuid

from config_db import SRC_DB, connect_db, clean_str

SYNC_AREAS = ("ORDERS", "SVOD", "RASKROI", "LIST11", "NOM", "UCHET")

try:
    _HOST_TAG = socket.gethostname()[:24]
except Exception:
    _HOST_TAG = "PC"

CLIENT_ID = f"{_HOST_TAG}:{os.getpid()}:{uuid.uuid4().hex[:6]}"

_CURRENT_USER_NAME = ""
_SYNC_TABLE_ENSURED = False


def set_current_user_name(username: str) -> None:
    global _CURRENT_USER_NAME
    _CURRENT_USER_NAME = clean_str(username)[:64]


def get_current_user_name() -> str:
    return _CURRENT_USER_NAME or _HOST_TAG


def ensure_sync_state_table(conn=None, force: bool = False) -> None:
    global _SYNC_TABLE_ENSURED
    if _SYNC_TABLE_ENSURED and not force:
        return

    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        with conn.cursor(buffered=True) as cur:
            cur.execute(f"""
                CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ERP_SYNC_STATE` (
                    `area` VARCHAR(32) NOT NULL PRIMARY KEY,
                    `rev` BIGINT NOT NULL DEFAULT 1,
                    `updated_at` DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    `updated_by` VARCHAR(64) NOT NULL DEFAULT '',
                    `last_client_id` VARCHAR(64) NOT NULL DEFAULT '',
                    `note` VARCHAR(255) NOT NULL DEFAULT ''
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
            """)
            cur.executemany(
                f"INSERT IGNORE INTO `{SRC_DB}`.`ERP_SYNC_STATE` (`area`, `rev`, `updated_by`, `last_client_id`, `note`) "
                f"VALUES (%s, 1, '', '', '')",
                [(a,) for a in SYNC_AREAS],
            )
        if own_conn:
            conn.commit()
        _SYNC_TABLE_ENSURED = True
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def bump_sync_state(areas, updated_by=None, note: str = "", conn=None, client_id=None) -> None:
    """
    Увеличивает счётчик ревизии `rev` для одной или нескольких областей.
    Если передан `conn` — выполняется внутри открытой транзакции вызывающего кода
    (коммит делает вызывающий код); если `conn is None` — открывает и коммитит сам.
    """
    if isinstance(areas, str):
        area_list = [areas.strip().upper()]
    else:
        area_list = sorted({str(a).strip().upper() for a in (areas or []) if str(a).strip()})
    if not area_list:
        return

    user_str = clean_str(updated_by) if updated_by is not None else get_current_user_name()
    cid_str = clean_str(client_id) if client_id is not None else CLIENT_ID
    note_str = clean_str(note)[:255]

    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        ensure_sync_state_table(conn=conn)
        sql = f"""
            INSERT INTO `{SRC_DB}`.`ERP_SYNC_STATE`
                (`area`, `rev`, `updated_at`, `updated_by`, `last_client_id`, `note`)
            VALUES (%s, 2, NOW(), %s, %s, %s)
            ON DUPLICATE KEY UPDATE
                `rev` = `rev` + 1,
                `updated_at` = NOW(),
                `updated_by` = VALUES(`updated_by`),
                `last_client_id` = VALUES(`last_client_id`),
                `note` = VALUES(`note`)
        """
        with conn.cursor(buffered=True) as cur:
            cur.executemany(
                sql,
                [(a[:32], user_str[:64], cid_str[:64], note_str) for a in area_list],
            )
        if own_conn:
            conn.commit()
    except Exception:
        if own_conn and conn:
            try:
                conn.rollback()
            except Exception:
                pass
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_sync_state(conn=None) -> dict:
    """Возвращает {area: {'rev': int, 'updated_at': datetime, 'updated_by': str, 'last_client_id': str, 'note': str}}."""
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        ensure_sync_state_table(conn=conn)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(
                f"SELECT `area`, `rev`, `updated_at`, `updated_by`, `last_client_id`, `note` "
                f"FROM `{SRC_DB}`.`ERP_SYNC_STATE`"
            )
            out = {}
            for r in cur.fetchall():
                a = clean_str(r.get("area")).upper()
                if a:
                    out[a] = {
                        "rev": int(r.get("rev") or 0),
                        "updated_at": r.get("updated_at"),
                        "updated_by": clean_str(r.get("updated_by")),
                        "last_client_id": clean_str(r.get("last_client_id")),
                        "note": clean_str(r.get("note")),
                    }
            return out
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def is_area_fresh(area: str, max_age_minutes: float, conn=None) -> bool:
    """
    Проверяет по серверному времени MySQL (`NOW()`), обновлялась ли область `area`
    менее `max_age_minutes` минут назад (rev > 1).
    """
    if max_age_minutes is None or float(max_age_minutes) <= 0:
        return False
    max_sec = int(float(max_age_minutes) * 60)
    own_conn = conn is None
    if own_conn:
        conn = connect_db(SRC_DB)
    try:
        ensure_sync_state_table(conn=conn)
        with conn.cursor(buffered=True) as cur:
            cur.execute(
                f"SELECT `rev`, TIMESTAMPDIFF(SECOND, `updated_at`, NOW()) AS age_sec "
                f"FROM `{SRC_DB}`.`ERP_SYNC_STATE` WHERE `area` = %s",
                (clean_str(area).upper(),),
            )
            row = cur.fetchone()
            if not row:
                return False
            rev, age_sec = int(row[0] or 0), row[1]
            if rev <= 1 or age_sec is None:
                return False
            return 0 <= int(age_sec) < max_sec
    except Exception:
        return False
    finally:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass


def acquire_named_lock(cur, lock_name: str, timeout_sec: int = 0) -> bool:
    cur.execute("SELECT GET_LOCK(%s, %s)", (str(lock_name), int(timeout_sec)))
    row = cur.fetchone()
    if isinstance(row, dict):
        val = next(iter(row.values()), 0)
    else:
        val = row[0] if row else 0
    return bool(val and int(val) == 1)


def release_named_lock(conn, lock_name: str) -> None:
    if not conn:
        return
    try:
        with conn.cursor(buffered=True) as cur:
            cur.execute("SELECT RELEASE_LOCK(%s)", (str(lock_name),))
    except Exception:
        pass
