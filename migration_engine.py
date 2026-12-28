# -*- coding: utf-8 -*-
# ============================================================
#  migration_engine.py (Версия 3.2 — Шпросы/остекление исключены из workshop.CCALC; Многопользовательская координация:
#    • LIST11 обновляется напрямую из 2010.mdb [Лист1] под GET_LOCK + проверка свежести
#    • Новые заказы попадают в LIST1 из BASE1 + BASE4 + LIST11 с заявка = 999
#    • При обновлении NOM из УЧЕТ.mdb сохраняется столбец PACET (да/нет)
#    • Полная миграция защищена GET_LOCK и уведомляет другие ПК через sync_bus
#    • Синхронизация workshop.CCALC по ZAKNUM с индексом idx_ccalc_zaknum)
# ============================================================

import sys
import time
import logging
import decimal
from datetime import datetime, date
from pathlib import Path

import pyodbc
from dbfread import DBF

import config_db
from sync_bus import (
    bump_sync_state,
    is_area_fresh,
    acquire_named_lock,
    release_named_lock,
)

MIGRATE_TABLES = ['BASE1', 'BASE3', 'BASE4', 'BASE6',
                  'BASE7', 'BASE8', 'BASE10', 'BASE14']

BATCH_SIZE = 1000
IO_BUFFER_SIZE = 8 * 1024 * 1024

ACCESS_SYNC_LOCK = 'erp_access_sync_lock'
FULL_MIGRATION_LOCK = 'erp_full_migration_lock'

# Поля LIST1, управляемые в ERP (main_erp.py / screen_svodnaya.py / screen_raskroy.py):
LIST1_PROTECTED_COLS = {
    'списан', 'заявка', 'дат', 'stage_1', 'stage_2', 'stage_3', 'stage_4', 'stage_5', 'raskroi_num'
}

REQUIRED_INDEXES = [
    ('NOM',       'idx_nom_matart',       '`MATART`(50)',          True),
    ('LIST1',     'idx_list1_zayavka',    '`заявка`',              True),
    ('BASE1',     'idx_base1_zaknum',     '`ZAKNUM`',              True),
    ('BASE3',     'idx_base3_zaknum',     '`ZAKNUM`',              True),
    ('BASE4',     'idx_base4_zak_kon',    '`ZAKNUM`, `KONNAME`(50)', True),
    ('BASE6',     'idx_base6_zaknum',     '`ZAKNUM`',              True),
    ('BASE7',     'idx_base7_zaknum',     '`ZAKNUM`',              True),
    ('BASE7',     'idx_base7_barcode',    '`BARCODE`',             True),
    ('BASE8',     'idx_base8_zaknum',     '`ZAKNUM`',              True),
    ('BASE10',    'idx_base10_zaknum',    '`ZAKNUM`',              True),
    ('BASE14',    'idx_base14_zaknum',    '`ZAKNUM`',              True),
    ('CCALC',     'idx_ccalc_detal',      '`DETAL`',               False),
    ('CCALC',     'idx_ccalc_zaknum',     '`ZAKNUM`',              False),
    ('CCALC_FRN', 'idx_ccalc_frn_zaknum', '`ZAKNUM`',              False),
    ('CCALC_SP',  'idx_ccalc_sp_zaknum',  '`ZAKNUM`',              False),
    ('CCALC_TBL', 'idx_ccalc_tbl_zaknum', '`ZAKNUM`',              False),
]


def _get_dbf_dir() -> Path:
    return Path(config_db.DBF_DIR)


def _get_access_paths():
    acc_dir = Path(config_db.ACCESS_DIR)
    mdb_2010 = acc_dir / '2010.mdb'
    mdb_uchet = acc_dir / 'УЧЕТ.mdb'
    return acc_dir, mdb_2010, mdb_uchet


def _find_col(cols, exact_list, substr_list=()):
    cmap = {c.strip().lower(): c for c in cols}
    for cand in exact_list:
        if cand.lower() in cmap:
            return cmap[cand.lower()]
    for c in cols:
        cl = c.strip().lower()
        if any(sub.lower() in cl for sub in substr_list):
            return c
    return None


def _get_reports_sql():
    src = config_db.SRC_DB
    dst = config_db.DST_DB

    sql_ccalc = f"""
    INSERT INTO `{dst}`.`CCALC`
        (ZAKNUM, KONNAME, NUMIZDELIE, DETAL, PRIMPROIZV, BCI, PROFILTYPE,
         KONID, GRI, RAMAID, MATNAME, MATART, ELEMID, OBJID, MATCOLOR,
         LENGTH, ZAKID, ANGLE_L, ANGLE_R, STAR, ORIENT, ORIENT2,
         IMPOST, RUCHKA, ZAMOK, DUGA)
    SELECT
        b7.ZAKNUM, b7.KONNAME, b7.NUMIZDELIE,
        b7.BARCODE          AS DETAL,
        b4.PRIMPROIZV       AS PRIMPROIZV,
        b7.BARCODEIZD       AS BCI,
        b7.PROFILTYPE, b7.KONID,
        COALESCE(
            n.`Вариант`,
            CASE
                WHEN LOWER(b7.MATNAME) LIKE '%рама%'    THEN 'r'
                WHEN LOWER(b7.MATNAME) LIKE '%створка%' THEN 's'
                WHEN LOWER(b7.MATNAME) LIKE '%импост%'  THEN '3'
            END
        )                   AS GRI,
        b7.RAMAID, b7.MATNAME, b7.MATART, b7.ELEMID, b7.OBJID,
        b7.MATCOLOR, b7.LENGTH, b7.ZAKID,
        b7.ANGLE_L, b7.ANGLE_R, b7.STAR,
        b7.ORIENT, b7.ORIENT2, b7.IMPOST,
        b7.RUCHKA, b7.ZAMOK, b7.DUGA
    FROM `{src}`.`BASE7` b7
    LEFT JOIN (
        SELECT MATART, MAX(`Вариант`) AS `Вариант`
        FROM `{src}`.`NOM`
        WHERE MATART IS NOT NULL
        GROUP BY MATART
    ) n ON n.MATART = b7.MATART
    LEFT JOIN (
        SELECT ZAKNUM, KONNAME, MAX(PRIMPROIZV) AS PRIMPROIZV
        FROM `{src}`.`BASE4`
        WHERE ZAKNUM IS NOT NULL
        GROUP BY ZAKNUM, KONNAME
    ) b4 ON b4.ZAKNUM = b7.ZAKNUM
        AND b4.KONNAME = b7.KONNAME
    WHERE b7.PROFILTYPE IN (1, 2, 3)
      AND LOWER(COALESCE(b7.MATNAME, '')) NOT LIKE '%уплотн%'
      AND LOWER(COALESCE(b7.RAZDEL, '')) != 'остекление'
      AND LOWER(COALESCE(b7.MATNAME, '')) NOT LIKE '%шпрос%'
      AND LOWER(COALESCE(b7.MATNAME, '')) NOT LIKE '%раскладк%'
      AND LOWER(COALESCE(b7.MATNAME, '')) NOT LIKE '%фальш%'
      AND LOWER(COALESCE(b7.MATART, '')) NOT LIKE '%шпр%'
      AND NOT EXISTS (
          SELECT 1 FROM `{dst}`.`CCALC` c WHERE c.ZAKNUM = b7.ZAKNUM
      )
    """

    sql_frn = f"""
    INSERT INTO `{dst}`.`CCALC_FRN`
        (ZAKNUM, ZAKID, ADRESS, KONNUM, KONID, KONNAME, NAME, NAMEID,
         L, H, CODE_DETAL, BK, BO, ML, MP, TYPENAME, TYPEID, NAPRNAME, NAPRID)
    SELECT
        b.ZAKNUM, b.ZAKID, b.ADRESS, b.KONNUM, b.KONID, b.KONNAME,
        b.NAME, b.NAMEID, b.L, b.H, b.CODE_DETAL,
        b.BK, b.BO, b.ML, b.MP,
        b.TypeName, b.TYPEID, b.NAPRNAME, b.NAPRID
    FROM `{src}`.`BASE8` b
    WHERE NOT EXISTS (
        SELECT 1 FROM `{dst}`.`CCALC_FRN` c WHERE c.ZAKNUM = b.ZAKNUM
    )
    """

    sql_sp = f"""
    INSERT IGNORE INTO `{dst}`.`CCALC_SP`
        (BCP, BARCODEIZD, KONNUM, ELEMID, ZAKNUM, KONNAME,
         KONID, SPNAME, L, H, KOLVO, dat)
    SELECT
        CONCAT_WS(' ', b7.BARCODEIZD, b6.KONNUM, b6.ELEMID) AS BCP,
        b7.BARCODEIZD, b6.KONNUM, b6.ELEMID,
        b6.ZAKNUM, b6.KONNAME,
        0              AS KONID,
        b6.SPNAME, b6.L, b6.H, b6.KOLVO,
        NOW()          AS dat
    FROM (
        SELECT DISTINCT ZAKNUM, KONNAME, RAMAID, BARCODEIZD
        FROM `{src}`.`BASE7`
    ) b7
    INNER JOIN `{src}`.`BASE6` b6
         ON b6.RAMAID  = b7.RAMAID
        AND b6.KONNAME = b7.KONNAME
        AND b6.ZAKNUM  = b7.ZAKNUM
    WHERE NOT EXISTS (
        SELECT 1 FROM `{dst}`.`CCALC_SP` c WHERE c.ZAKNUM = b6.ZAKNUM
    )
    """

    sql_tbl = f"""
    INSERT INTO `{dst}`.`CCALC_TBL`
        (GR, ZAKNUM, ZAKID, ADRESS, KONNUM, KONID, KONNAME,
         ART, MATART, MATNAME, MATCOLOR, MATCOLORID, MATID,
         L, L4CALC, ELEMID, OBJID, SOURCETYPE, SOURCEID, RAMAID)
    SELECT
        n.`Вариант`  AS GR,
        b.ZAKNUM, b.ZAKID, b.ADRESS, b.KONNUM, b.KONID, b.KONNAME,
        b.ART, b.MATART, b.MATNAME, b.MATCOLOR, b.MATCOLORID, b.MATID,
        b.L, b.L4CALC, b.ELEMID, b.OBJID, b.SOURCETYPE, b.SOURCEID, b.RAMAID
    FROM `{src}`.`BASE14` b
    LEFT JOIN (
        SELECT MATART, MAX(`Вариант`) AS `Вариант`
        FROM `{src}`.`NOM`
        WHERE MATART IS NOT NULL
        GROUP BY MATART
    ) n ON n.MATART = b.MATART
    WHERE b.KONID > 0
      AND NOT EXISTS (
          SELECT 1 FROM `{dst}`.`CCALC_TBL` c WHERE c.ZAKNUM = b.ZAKNUM
      )
    """

    return [
        ('CCALC',     sql_ccalc),
        ('CCALC_FRN', sql_frn),
        ('CCALC_SP',  sql_sp),
        ('CCALC_TBL', sql_tbl),
    ]


# ================== СЛУЖЕБНОЕ ==================
log = logging.getLogger('sync')


def setup_logging():
    log_dir = Path(config_db.get_app_path('logs'))
    log_dir.mkdir(parents=True, exist_ok=True)
    log_path = log_dir / f'ccalc_sync_{datetime.now():%Y%m%d}.log'

    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass

    fmt = logging.Formatter('%(asctime)s | %(message)s', datefmt='%H:%M:%S')
    log.setLevel(logging.INFO)
    log.propagate = False

    resolved_target = str(log_path.resolve())
    has_file_handler = any(
        isinstance(h, logging.FileHandler) and getattr(h, 'baseFilename', '') == resolved_target
        for h in log.handlers
    )
    if not has_file_handler:
        fh = logging.FileHandler(log_path, encoding='utf-8')
        fh.setFormatter(fmt)
        log.addHandler(fh)

    has_non_file = any(not isinstance(h, logging.FileHandler) for h in log.handlers)
    if not has_non_file:
        sh = logging.StreamHandler(sys.stdout)
        sh.setFormatter(fmt)
        log.addHandler(sh)

    return log_path


def connect(db):
    conn = config_db.connect_db(db)
    conn.autocommit = False
    return conn


def clean_value(v):
    if v is None or isinstance(v, (bytes, bytearray)):
        return None
    if isinstance(v, str):
        return v.replace('\x00', '').strip()[:65535]
    return v


def find_dbf(table):
    dbf_dir = _get_dbf_dir()
    for ext in ('.DBF', '.dbf'):
        p = dbf_dir / f'{table}{ext}'
        if p.exists():
            return p
    return None


def ensure_indexes():
    log.info('─' * 60)
    log.info('▶ ПРОВЕРКА ИНДЕКСОВ БД')
    conn = connect(config_db.SRC_DB)
    try:
        with conn.cursor() as cur:
            for tbl_name, idx_name, cols_expr, is_src in REQUIRED_INDEXES:
                db_name = config_db.SRC_DB if is_src else config_db.DST_DB
                cur.execute("""
                    SELECT COUNT(1) FROM information_schema.tables
                    WHERE table_schema = %s AND table_name = %s
                """, (db_name, tbl_name))
                if cur.fetchone()[0] == 0:
                    continue

                cur.execute("""
                    SELECT COUNT(1) FROM information_schema.statistics
                    WHERE table_schema = %s AND table_name = %s AND index_name = %s
                """, (db_name, tbl_name, idx_name))
                if cur.fetchone()[0] == 0:
                    try:
                        log.info(f'   Создаю индекс {idx_name} на `{db_name}`.`{tbl_name}`...')
                        cur.execute(f"CREATE INDEX `{idx_name}` ON `{db_name}`.`{tbl_name}` ({cols_expr})")
                        conn.commit()
                    except Exception as e:
                        conn.rollback()
                        log.warning(f'   Не удалось создать индекс {idx_name}: {e}')
    finally:
        conn.close()


# ================== МИГРАЦИЯ ACCESS (2010.mdb -> LIST11, УЧЕТ.mdb -> NOM) ==================
def get_mysql_type(type_code, display_size):
    if type_code == int:
        return "INT"
    elif type_code in (float, decimal.Decimal):
        return "DOUBLE"
    elif type_code == datetime:
        return "DATETIME"
    elif type_code == date:
        return "DATE"
    elif type_code == bool:
        return "TINYINT(1)"
    else:
        if display_size and display_size > 255:
            return "TEXT"
        return "VARCHAR(255)"


def _open_access_conn(mdb_path: Path):
    drivers = [
        r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};',
        r'DRIVER={Microsoft Access Driver (*.mdb)};',
    ]
    last_err = None
    for driver in drivers:
        try:
            return pyodbc.connect(f'{driver}DBQ={mdb_path};', autocommit=True)
        except pyodbc.Error as e:
            last_err = e
    raise RuntimeError(
        f'Не удалось подключиться к {mdb_path.name} (проверьте разрядность Python 32/64 и драйвер Access ODBC): {last_err}'
    )


def _sync_single_access_table(my_conn, mdb_path: Path, acc_tbl: str, my_tbl: str,
                              preserve_nom_pacet=False, upsert_on_zak=False, silent=False):
    src_db = config_db.SRC_DB
    if not mdb_path.exists():
        raise FileNotFoundError(f'Файл Access не найден: {mdb_path}')

    t0 = time.time()
    acc_conn = _open_access_conn(mdb_path)
    acc_cur = None
    try:
        acc_cur = acc_conn.cursor()
        acc_cur.execute(f'SELECT * FROM [{acc_tbl}]')
        rows = acc_cur.fetchall()
        desc = acc_cur.description
    finally:
        if acc_cur:
            try:
                acc_cur.close()
            except Exception:
                pass
        try:
            acc_conn.close()
        except Exception:
            pass

    if not rows:
        if not silent:
            log.warning(f'   Таблица {mdb_path.name} [{acc_tbl}] пуста.')
        return 0

    valid_cols = []
    valid_indices = []
    for idx, col in enumerate(desc):
        c_name = col[0]
        if c_name.lower().startswith('s_'):
            continue
        if preserve_nom_pacet and c_name.strip().lower() == 'pacet':
            continue
        valid_cols.append((c_name, col[1], col[2]))
        valid_indices.append(idx)

    if not valid_cols:
        return 0

    with my_conn.cursor(buffered=True) as my_cur:
        col_defs = [f"`{c_name}` {get_mysql_type(c_type, d_size)}" for c_name, c_type, d_size in valid_cols]
        my_cur.execute(
            f"CREATE TABLE IF NOT EXISTS `{src_db}`.`{my_tbl}` "
            f"({', '.join(col_defs)}) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;"
        )

        my_cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`{my_tbl}`")
        existing_cols = {r[0].strip().lower(): r[0] for r in my_cur.fetchall()}
        for c_name, c_type, d_size in valid_cols:
            if c_name.strip().lower() not in existing_cols:
                try:
                    my_cur.execute(
                        f"ALTER TABLE `{src_db}`.`{my_tbl}` ADD COLUMN `{c_name}` {get_mysql_type(c_type, d_size)}"
                    )
                    existing_cols[c_name.strip().lower()] = c_name
                except Exception:
                    pass

        saved_pacet_arts = set()
        if preserve_nom_pacet:
            if 'pacet' not in existing_cols:
                my_cur.execute(f"ALTER TABLE `{src_db}`.`{my_tbl}` ADD COLUMN `PACET` TINYINT(1) NOT NULL DEFAULT 0")
            try:
                my_cur.execute(
                    f"SELECT DISTINCT TRIM(`MATART`) FROM `{src_db}`.`{my_tbl}` "
                    f"WHERE `PACET` = 1 AND `MATART` IS NOT NULL AND TRIM(`MATART`) != ''"
                )
                saved_pacet_arts = {str(r[0]).strip() for r in my_cur.fetchall() if r[0]}
            except Exception:
                saved_pacet_arts = set()

        col_names = [f"`{existing_cols.get(c[0].strip().lower(), c[0])}`" for c in valid_cols]
        placeholders = ", ".join(["%s"] * len(col_names))

        primary_col = next(
            (existing_cols.get(c[0].strip().lower(), c[0])
             for c in valid_cols if c[0].strip().lower() in ('заказчи', 'заказчик', 'zaknum')),
            None
        )
        primary_pos = (
            next(i for i, c in enumerate(valid_cols) if c[0].strip().lower() in ('заказчи', 'заказчик', 'zaknum'))
            if primary_col else None
        )

        if upsert_on_zak and primary_col:
            my_cur.execute(f"DELETE FROM `{src_db}`.`{my_tbl}`")
            upd_parts = [
                f"{cn} = VALUES({cn})"
                for cn in col_names
                if cn.strip('`').lower() != primary_col.lower()
            ]
            if not upd_parts:
                upd_parts = [f"`{primary_col}` = `{primary_col}`"]
            insert_sql = (
                f"INSERT INTO `{src_db}`.`{my_tbl}` ({', '.join(col_names)}) "
                f"VALUES ({placeholders}) "
                f"ON DUPLICATE KEY UPDATE {', '.join(upd_parts)}"
            )
        else:
            my_cur.execute(f"DELETE FROM `{src_db}`.`{my_tbl}`")
            insert_sql = (
                f"INSERT INTO `{src_db}`.`{my_tbl}` ({', '.join(col_names)}) "
                f"VALUES ({placeholders})"
            )

        batch = []
        written = 0
        for row in rows:
            cleaned_row = tuple(clean_value(row[i]) for i in valid_indices)
            if upsert_on_zak and primary_pos is not None:
                pk_val = cleaned_row[primary_pos]
                if pk_val is None or str(pk_val).strip() == '':
                    continue
            batch.append(cleaned_row)
            written += 1
            if len(batch) >= BATCH_SIZE:
                my_cur.executemany(insert_sql, batch)
                batch = []
        if batch:
            my_cur.executemany(insert_sql, batch)

        if preserve_nom_pacet and saved_pacet_arts:
            pacet_list = sorted(saved_pacet_arts)
            for i in range(0, len(pacet_list), 500):
                chunk = pacet_list[i:i + 500]
                ph = ", ".join(["%s"] * len(chunk))
                my_cur.execute(
                    f"UPDATE `{src_db}`.`{my_tbl}` SET `PACET` = 1 WHERE TRIM(`MATART`) IN ({ph})",
                    tuple(chunk),
                )
            if not silent:
                log.info(f'         Сохранено отметок NOM.PACET: {len(pacet_list):,}')

        my_conn.commit()
        if not silent:
            log.info(f'      [{acc_tbl}] -> `{my_tbl}`: {written:,} зап. за {time.time() - t0:.1f} сек')
        return written


def sync_list11_from_2010(silent=False, skip_if_fresh_minutes=None, updated_by=None):
    """
    Обновляет CCALC.LIST11 напрямую из 2010.mdb [Лист1] под GET_LOCK и подтягивает
    актуальные «Дата отгрузки» / «Отливы» (номер машины) в CCALC.LIST1,
    не затрагивая защищённые поля ERP (заявка, списан, stage_1..5, RASKROI_NUM).
      - Если передан `skip_if_fresh_minutes` и другой ПК уже обновил LIST11 недавно,
        чтение 2010.mdb по сети пропускается.
      - После успешного обновления уведомляет все рабочие места через `ERP_SYNC_STATE`.
    """
    t0 = time.time()
    _, mdb_2010, _ = _get_access_paths()
    src_db = config_db.SRC_DB

    my_conn = connect(src_db)
    got_lock = False
    try:
        with my_conn.cursor(buffered=True) as cur_l:
            got_lock = acquire_named_lock(cur_l, ACCESS_SYNC_LOCK, 0 if silent else 10)
        if not got_lock:
            if silent:
                return {'skipped': True, 'reason': 'locked', 'ship_date': 0, 'zayavka': 0, 'list11_rows': 0, 'list1_updated': 0}
            raise RuntimeError("Другой компьютер сейчас обновляет отгрузки из 2010.mdb. Повторите через несколько секунд.")

        if skip_if_fresh_minutes and is_area_fresh('LIST11', skip_if_fresh_minutes, conn=my_conn):
            return {'skipped': True, 'reason': 'fresh', 'ship_date': 0, 'zayavka': 0, 'list11_rows': 0, 'list1_updated': 0}

        if not silent:
            log.info('=' * 60)
            log.info(f'▶ ОБНОВЛЕНИЕ ОТГРУЗОК: 2010.mdb [Лист1] -> {src_db}.LIST11')

        written = _sync_single_access_table(
            my_conn, mdb_2010, 'Лист1', 'LIST11',
            preserve_nom_pacet=False, upsert_on_zak=True, silent=silent,
        )

        updated_l1 = 0
        with my_conn.cursor(buffered=True) as cur:
            cur.execute(f"SHOW TABLES FROM `{src_db}` LIKE 'LIST1'")
            if cur.fetchone():
                cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`LIST1`")
                c1 = [r[0] for r in cur.fetchall()]
                cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`LIST11`")
                c11 = [r[0] for r in cur.fetchall()]

                c1_zak = _find_col(c1, ['Заказчи', 'Заказчик', 'ZAKNUM'], ['заказч', 'zakaz'])
                c11_zak = _find_col(c11, ['Заказчи', 'Заказчик', 'ZAKNUM'], ['заказч', 'zakaz'])
                c1_ship = _find_col(c1, ['Дата отгрузки', 'дата отгрузки'], ['отгруз'])
                c11_ship = _find_col(c11, ['Дата отгрузки', 'дата отгрузки'], ['отгруз'])
                c1_car = _find_col(c1, ['Отливы', 'отливы'], [])
                c11_car = _find_col(c11, ['Отливы', 'отливы'], [])

                if c1_zak and c11_zak and (c1_ship and c11_ship):
                    set_parts = [f"t1.`{c1_ship}` = t11.`{c11_ship}`"]
                    if c1_car and c11_car:
                        set_parts.append(f"t1.`{c1_car}` = t11.`{c11_car}`")
                    cur.execute(
                        f"UPDATE `{src_db}`.`LIST1` t1 "
                        f"INNER JOIN `{src_db}`.`LIST11` t11 ON t1.`{c1_zak}` = t11.`{c11_zak}` "
                        f"SET {', '.join(set_parts)}"
                    )
                    updated_l1 = cur.rowcount

        bump_sync_state(
            ['LIST11', 'ORDERS'],
            updated_by=updated_by,
            note=f'Обновление LIST11 (2010.mdb: {written} строк)',
            conn=my_conn,
        )
        my_conn.commit()

        if not silent:
            log.info(
                f'✅ LIST11 обновлён за {time.time() - t0:.1f} сек | '
                f'Строк в LIST11: {written:,} | Обновлено отгрузок в LIST1: {updated_l1:,}'
            )
        return {
            'skipped': False,
            'ship_date': written,
            'zayavka': 0,
            'list11_rows': written,
            'list1_updated': updated_l1,
        }
    except Exception:
        try:
            my_conn.rollback()
        except Exception:
            pass
        raise
    finally:
        if got_lock:
            release_named_lock(my_conn, ACCESS_SYNC_LOCK)
        my_conn.close()


# Алиас для совместимости с внешними модулями
sync_list11_from_2010_mdb = sync_list11_from_2010


def force_update_ship_date_and_zayavka():
    """Совместимость с кнопками обновления Access в main_erp.py / screen_workshop.py."""
    return sync_list11_from_2010(silent=False)


def run_access_migration():
    src_db = config_db.SRC_DB
    acc_dir, mdb_2010, mdb_uchet = _get_access_paths()

    log.info('=' * 60)
    log.info(f'▶ МИГРАЦИЯ ACCESS -> {src_db} (источник: {acc_dir})')
    has_errors = False

    # 1. 2010.mdb [Лист1] -> LIST11 (без СПИСАНИЕ 2007.mdb)
    try:
        sync_list11_from_2010(silent=False)
    except Exception as e:
        log.error(f'❌ Ошибка обновления LIST11 из {mdb_2010.name}: {e}')
        has_errors = True

    # 2. УЧЕТ.mdb [ном] -> NOM (с сохранением столбца PACET)
    my_conn = None
    try:
        my_conn = connect(src_db)
        log.info(f'   Открываю базу {mdb_uchet.name}...')
        _sync_single_access_table(
            my_conn, mdb_uchet, 'ном', 'NOM',
            preserve_nom_pacet=True, upsert_on_zak=False,
        )
        bump_sync_state(['NOM'], note='Обновление справочника NOM (УЧЕТ.mdb)', conn=my_conn)
        my_conn.commit()
    except Exception as e:
        if my_conn:
            try:
                my_conn.rollback()
            except Exception:
                pass
        log.error(f'❌ Ошибка обновления NOM из {mdb_uchet.name}: {e}')
        has_errors = True
    finally:
        if my_conn:
            try:
                my_conn.close()
            except Exception:
                pass

    return not has_errors


# ================== СИНХРОНИЗАЦИЯ LIST1 ИЗ BASE1 (+ BASE4 / LIST11), НОВЫЕ -> 999 ==================
def sync_list1_from_base1():
    """
    Добавляет в CCALC.LIST1 все новые заказы из CCALC.BASE1 (которых ещё нет в LIST1)
    с номером сводной `заявка = 999` (не распределены) и подтягивает данные из BASE4 и LIST11.
    Существующие строки LIST1 в защищённых полях (заявка, списан, stage_1..5) НЕ трогаются.
    """
    src_db = config_db.SRC_DB
    log.info('─' * 60)
    log.info(f'▶ СИНХРОНИЗАЦИЯ ЗАКАЗОВ: {src_db}.BASE1 -> {src_db}.LIST1 (новые -> заявка = 999)')
    t0 = time.time()

    conn = connect(src_db)
    try:
        with conn.cursor(buffered=True) as cur:
            cur.execute(f"SHOW TABLES FROM `{src_db}` LIKE 'BASE1'")
            if not cur.fetchone():
                log.warning('   Таблица BASE1 не найдена — пропуск.')
                return 0
            cur.execute(f"SHOW TABLES FROM `{src_db}` LIKE 'LIST1'")
            if not cur.fetchone():
                log.warning('   Таблица LIST1 не найдена — пропуск.')
                return 0

            cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`LIST1`")
            c1 = [r[0] for r in cur.fetchall()]
            c1_zak = _find_col(c1, ['Заказчи', 'Заказчик', 'ZAKNUM'], ['заказч', 'zakaz']) or c1[0]
            c1_zay = _find_col(c1, ['заявка', 'Заявка'], ['заявк'])
            c1_date = _find_col(c1, ['Дата заявки', 'дата заявки'], ['дата заяв'])
            c1_prof = _find_col(c1, ['Проф', 'проф'], ['проф'])
            c1_kol = _find_col(c1, ['Кол-во', 'кол-во'], ['кол-во'])
            c1_mkv = _find_col(c1, ['мкв', 'Мкв'], ['мкв'])
            c1_ship = _find_col(c1, ['Дата отгрузки', 'дата отгрузки'], ['отгруз'])
            c1_kom = _find_col(c1, ['комент', 'Комент'], ['комен'])
            c1_car = _find_col(c1, ['Отливы', 'отливы'], [])

            cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`BASE1`")
            cb1 = [r[0] for r in cur.fetchall()]
            b1_date = _find_col(cb1, ['ZAKDATE', 'DATEZAK', 'DATAZAK', 'DATE', 'DATA'], ['date', 'data'])
            b1_prof = _find_col(cb1, ['PROIZVOD', 'PROF', 'SYSTEMNAME'], ['proizv', 'prof'])
            b1_kom = _find_col(cb1, ['PRIM', 'KOMENT', 'COMMENT', 'PRIMPROIZV'], ['prim', 'koment'])

            sel_b1_date = f"MAX(b1.`{b1_date}`)" if b1_date else "CURDATE()"
            sel_b1_prof = f"MAX(b1.`{b1_prof}`)" if b1_prof else "''"
            sel_b1_kom = f"MAX(b1.`{b1_kom}`)" if b1_kom else "''"

            cur.execute(f"""
                SELECT
                    TRIM(b1.ZAKNUM) AS ZAKNUM,
                    {sel_b1_date} AS D_ZAY,
                    {sel_b1_prof} AS PROF_B1,
                    {sel_b1_kom} AS KOM_B1
                FROM `{src_db}`.`BASE1` b1
                WHERE b1.ZAKNUM IS NOT NULL AND TRIM(b1.ZAKNUM) != ''
                  AND NOT EXISTS (
                      SELECT 1 FROM `{src_db}`.`LIST1` l1
                      WHERE TRIM(l1.`{c1_zak}`) = TRIM(b1.ZAKNUM)
                  )
                GROUP BY TRIM(b1.ZAKNUM)
            """)
            new_rows = cur.fetchall()
            if not new_rows:
                log.info(f'   Новых заказов в BASE1 нет (проверено за {time.time() - t0:.1f} сек)')
                return 0

            new_zaks = [str(r[0]).strip() for r in new_rows if r[0]]
            ph = ", ".join(["%s"] * len(new_zaks))

            b4_map = {}
            try:
                cur.execute(
                    f"SELECT TRIM(ZAKNUM), SUM(COALESCE(KOLVO, 0)), SUM(COALESCE(PLMKV, 0)) "
                    f"FROM `{src_db}`.`BASE4` WHERE TRIM(ZAKNUM) IN ({ph}) GROUP BY TRIM(ZAKNUM)",
                    tuple(new_zaks),
                )
                for zk, kv, mkv in cur.fetchall():
                    b4_map[str(zk).strip()] = (int(round(float(kv or 0))), float(mkv or 0.0))
            except Exception:
                pass

            b3_prof = {}
            try:
                cur.execute(
                    f"SELECT TRIM(ZAKNUM), MAX(NULLIF(TRIM(PROIZVOD), '')) "
                    f"FROM `{src_db}`.`BASE3` WHERE TRIM(ZAKNUM) IN ({ph}) GROUP BY TRIM(ZAKNUM)",
                    tuple(new_zaks),
                )
                for zk, pr in cur.fetchall():
                    if pr:
                        b3_prof[str(zk).strip()] = str(pr).strip()
            except Exception:
                pass

            l11_map = {}
            try:
                cur.execute(f"SHOW TABLES FROM `{src_db}` LIKE 'LIST11'")
                if cur.fetchone():
                    cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`LIST11`")
                    c11 = [r[0] for r in cur.fetchall()]
                    c11_zak = _find_col(c11, ['Заказчи', 'Заказчик', 'ZAKNUM'], ['заказч', 'zakaz'])
                    c11_ship = _find_col(c11, ['Дата отгрузки', 'дата отгрузки'], ['отгруз'])
                    c11_prof = _find_col(c11, ['Проф', 'проф'], ['проф'])
                    c11_kom = _find_col(c11, ['комент', 'Комент'], ['комен'])
                    c11_car = _find_col(c11, ['Отливы', 'отливы'], [])
                    if c11_zak:
                        s_sh = f"MAX(`{c11_ship}`)" if c11_ship else "NULL"
                        s_pr = f"MAX(`{c11_prof}`)" if c11_prof else "''"
                        s_km = f"MAX(`{c11_kom}`)" if c11_kom else "''"
                        s_cr = f"MAX(`{c11_car}`)" if c11_car else "NULL"
                        cur.execute(
                            f"SELECT TRIM(`{c11_zak}`), {s_sh}, {s_pr}, {s_km}, {s_cr} "
                            f"FROM `{src_db}`.`LIST11` WHERE TRIM(`{c11_zak}`) IN ({ph}) GROUP BY TRIM(`{c11_zak}`)",
                            tuple(new_zaks),
                        )
                        for zk, sh, pr, km, cr in cur.fetchall():
                            l11_map[str(zk).strip()] = (sh, clean_value(pr) or '', clean_value(km) or '', cr)
            except Exception:
                pass

            ins_cols = [c1_zak]
            if c1_zay:
                ins_cols.append(c1_zay)
            if c1_date:
                ins_cols.append(c1_date)
            if c1_prof:
                ins_cols.append(c1_prof)
            if c1_kol:
                ins_cols.append(c1_kol)
            if c1_mkv:
                ins_cols.append(c1_mkv)
            if c1_ship:
                ins_cols.append(c1_ship)
            if c1_kom:
                ins_cols.append(c1_kom)
            if c1_car:
                ins_cols.append(c1_car)

            cols_sql = ", ".join(f"`{c}`" for c in ins_cols)
            ph_ins = ", ".join(["%s"] * len(ins_cols))
            ins_sql = f"INSERT IGNORE INTO `{src_db}`.`LIST1` ({cols_sql}) VALUES ({ph_ins})"

            batch = []
            for zk_raw, d_zay_raw, prof_b1, kom_b1 in new_rows:
                zk = str(zk_raw).strip()
                kv, mkv = b4_map.get(zk, (0, 0.0))
                l11_sh, l11_pr, l11_km, l11_cr = l11_map.get(zk, (None, '', '', None))
                d_zay_obj = config_db.parse_db_date(d_zay_raw) or date.today()
                prof_val = l11_pr or clean_value(prof_b1) or b3_prof.get(zk, '')
                kom_val = l11_km or clean_value(kom_b1) or ''

                rec_vals = [zk]
                if c1_zay:
                    rec_vals.append(999)
                if c1_date:
                    rec_vals.append(d_zay_obj)
                if c1_prof:
                    rec_vals.append(str(prof_val)[:255])
                if c1_kol:
                    rec_vals.append(kv)
                if c1_mkv:
                    rec_vals.append(round(mkv, 3))
                if c1_ship:
                    rec_vals.append(l11_sh)
                if c1_kom:
                    rec_vals.append(str(kom_val)[:255])
                if c1_car:
                    rec_vals.append(l11_cr)
                batch.append(tuple(rec_vals))

            for i in range(0, len(batch), BATCH_SIZE):
                cur.executemany(ins_sql, batch[i:i + BATCH_SIZE])

            bump_sync_state(
                ['ORDERS', 'SVOD'],
                note=f'Новые заказы из BASE1 (+{len(batch)})',
                conn=conn,
            )
            conn.commit()
            log.info(f'✅ Добавлено новых заказов в LIST1 (сводная = 999): {len(batch):,} за {time.time() - t0:.1f} сек')
            return len(batch)
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


# ================== БЫСТРАЯ МИГРАЦИЯ DBF ==================
def _get_zaknum_slice_and_dbf(dbf_file):
    dbf = DBF(dbf_file, encoding='cp866', ignore_missing_memofile=True)
    offset = 1
    zak_slice = None
    for f in dbf.fields:
        if f.name.upper() == 'ZAKNUM':
            zak_slice = slice(offset, offset + f.length)
            break
        offset += f.length
    return dbf, zak_slice


def get_dbf_zaknums(dbf_file):
    dbf, zak_slice = _get_zaknum_slice_and_dbf(dbf_file)
    if not zak_slice:
        return None

    zaknums = set()
    rec_len = dbf.header.recordlen
    with open(dbf_file, 'rb', buffering=IO_BUFFER_SIZE) as f:
        f.seek(dbf.header.headerlen)
        while True:
            raw_rec = f.read(rec_len)
            if not raw_rec or len(raw_rec) < rec_len or raw_rec[0:1] == b'\x1a':
                break
            if raw_rec[0:1] == b'*':
                continue
            raw_zak = raw_rec[zak_slice].replace(b'\x00', b'').strip()
            if raw_zak:
                val = raw_zak.decode('cp866', errors='ignore').strip()
                if val:
                    zaknums.add(val)
    return zaknums


def get_mysql_zaknums(conn, table):
    with conn.cursor() as cur:
        cur.execute(f'SELECT DISTINCT ZAKNUM FROM `{config_db.SRC_DB}`.`{table}` WHERE ZAKNUM IS NOT NULL')
        return {str(r[0]).replace('\x00', '').strip() for r in cur.fetchall() if r[0] is not None}


def migrate_table(conn, table, dbf_file, new_zaknums):
    dbf = DBF(dbf_file, encoding='cp866', ignore_missing_memofile=True)
    fields = [f.name for f in dbf.fields]
    zak_field = next((f for f in fields if f.upper() == 'ZAKNUM'), None)

    if not zak_field:
        log.warning(f'   {table}: нет ZAKNUM — пропуск')
        return 0

    cols = ', '.join(f'`{f}`' for f in fields)
    ph = ', '.join(['%s'] * len(fields))
    sql = f'INSERT INTO `{config_db.SRC_DB}`.`{table}` ({cols}) VALUES ({ph})'

    batch, total = [], 0
    with conn.cursor() as cur:
        try:
            for rec in dbf:
                zak = rec.get(zak_field)
                if zak is None:
                    continue
                zak_clean = str(zak).replace('\x00', '').strip()
                if zak_clean not in new_zaknums:
                    continue

                batch.append(tuple(clean_value(rec.get(f)) for f in fields))
                total += 1

                if len(batch) >= BATCH_SIZE:
                    cur.executemany(sql, batch)
                    conn.commit()
                    batch = []

            if batch:
                cur.executemany(sql, batch)
                conn.commit()
        except Exception:
            conn.rollback()
            raise

    return total


def run_migrate():
    dbf_dir = _get_dbf_dir()
    log.info('─' * 60)
    log.info(f'▶ МИГРАЦИЯ DBF -> {config_db.SRC_DB}')
    log.info(f'   Папка: {dbf_dir}')
    t0 = time.time()

    base1 = find_dbf('BASE1')
    if not base1:
        log.error(f'❌ BASE1.DBF не найден в {dbf_dir}')
        return False

    has_errors = False
    total_added_all = 0
    conn = connect(config_db.SRC_DB)
    try:
        for table in MIGRATE_TABLES:
            dbf_file = find_dbf(table)
            if not dbf_file:
                log.warning(f'   {table}: файл не найден — пропуск')
                continue

            t_tbl = time.time()
            try:
                dbf_zak = get_dbf_zaknums(dbf_file)
                if dbf_zak is None:
                    log.warning(f'   {table}: колонка ZAKNUM не найдена — пропуск')
                    continue

                mysql_zak = get_mysql_zaknums(conn, table)
                new_zak = dbf_zak - mysql_zak

                if not new_zak:
                    log.info(f'   {table}: актуально (DBF: {len(dbf_zak):,}, БД: {len(mysql_zak):,})')
                    continue

                log.info(f'   {table}: новых заказов {len(new_zak):,} — мигрирую...')
                n = migrate_table(conn, table, dbf_file, new_zak)
                total_added_all += n
                log.info(f'   {table}: добавлено {n:,} строк (за {time.time() - t_tbl:.1f} сек)')
            except Exception as e:
                log.error(f'   ❌ {table}: ошибка миграции: {e}')
                has_errors = True

        if total_added_all == 0 and not has_errors:
            log.info('✅ Новых данных в DBF нет')
        else:
            log.info(f'✅ Миграция DBF завершена за {time.time() - t0:.1f} сек (добавлено строк: {total_added_all:,})')
    finally:
        conn.close()

    return not has_errors


# ================== ОТЧЁТЫ ==================
def _count(cur, table):
    cur.execute(f'SELECT COUNT(*) FROM `{config_db.DST_DB}`.`{table}`')
    return cur.fetchone()[0]


def run_one_report(conn, label, sql):
    log.info('─' * 60)
    log.info(f'▶ Отчёт {label}')
    t0 = time.time()
    with conn.cursor() as cur:
        try:
            before = _count(cur, label)
            log.info(f'   Строк до     : {before:,}')
            cur.execute(sql)
            added = cur.rowcount
            conn.commit()
            after = _count(cur, label)
            log.info(f'   Добавлено    : {added:,}')
            log.info(f'   Строк после  : {after:,}  (+{after - before:,})')
            log.info(f'✅ {label} за {time.time() - t0:.1f} сек')
        except Exception as e:
            conn.rollback()
            log.error(f'❌ Ошибка в {label}: {e}')
            raise


def run_reports():
    log.info('=' * 60)
    log.info(f'▶ ГЕНЕРАЦИЯ ОТЧЁТОВ в {config_db.DST_DB}')
    reports = _get_reports_sql()
    log.info(f'   Состав: {", ".join(label for label, _ in reports)}')
    t0 = time.time()
    conn = connect(config_db.DST_DB)
    try:
        for label, sql in reports:
            run_one_report(conn, label, sql)
    finally:
        conn.close()
    log.info(f'✅ Все отчёты за {time.time() - t0:.1f} сек')


# ================== MAIN ==================
def main():
    log_path = setup_logging()
    log.info('=' * 60)
    log.info(f'CCalc_Sync v3.1 [{config_db.APP_ENV} -> {config_db.DB_HOST}] | {datetime.now():%Y-%m-%d %H:%M:%S}')
    log.info(f'Лог: {log_path}')
    log.info('=' * 60)

    t0 = time.time()
    lock_conn = None
    got_lock = False
    try:
        lock_conn = connect(config_db.SRC_DB)
        with lock_conn.cursor(buffered=True) as cur_l:
            got_lock = acquire_named_lock(cur_l, FULL_MIGRATION_LOCK, 5)
        if not got_lock:
            log.error('❌ Миграция уже выполняется на другом компьютере. Повторите попытку позже.')
            return 1

        access_ok = run_access_migration()
        dbf_ok = run_migrate()
        sync_list1_from_base1()
        ensure_indexes()
        run_reports()
        bump_sync_state(['ORDERS', 'SVOD', 'LIST11', 'NOM'], note='Полная синхронизация БД')
    except Exception as e:
        log.exception(f'❌ Фатальная ошибка: {e}')
        return 1
    finally:
        if lock_conn:
            if got_lock:
                release_named_lock(lock_conn, FULL_MIGRATION_LOCK)
            try:
                lock_conn.close()
            except Exception:
                pass

    if not access_ok or not dbf_ok:
        log.warning('=' * 60)
        log.warning(f'⚠ Завершено с ошибками (Access={access_ok}, DBF={dbf_ok}) за {time.time() - t0:.1f} сек')
        return 1

    log.info('=' * 60)
    log.info(f'🏁 Всё готово за {time.time() - t0:.1f} сек')
    return 0


if __name__ == '__main__':
    rc = main()
    if getattr(sys, 'frozen', False):
        try:
            input('\nНажмите Enter для выхода...')
        except EOFError:
            pass
    sys.exit(rc)
