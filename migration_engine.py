# -*- coding: utf-8 -*-
# ============================================================
#  migration_engine.py (Версия 2.10 — Адаптивные пути Офис / Ноутбук,
#  синхронизация workshop.CCALC по ZAKNUM)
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

MIGRATE_TABLES = ['BASE1', 'BASE3', 'BASE4', 'BASE6',
                  'BASE7', 'BASE8', 'BASE10', 'BASE14']

BATCH_SIZE = 1000
IO_BUFFER_SIZE = 8 * 1024 * 1024

# Поля LIST1, управляемые в ERP (main_erp.py / screen_raskroy.py):
LIST1_PROTECTED_COLS = {
    'списан', 'stage_1', 'stage_2', 'stage_3', 'stage_4', 'stage_5', 'raskroi_num'
}
LIST1_KEEP_IF_FILLED_COLS = {'заявка'}

REQUIRED_INDEXES = [
    ('NOM',       'idx_nom_matart',       '`MATART`(50)',          True),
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
    mdb_2007 = acc_dir / 'СПИСАНИЕ 2007.mdb'
    mdb_uchet = acc_dir / 'УЧЕТ.mdb'
    cfg = {
        mdb_2007: {
            'Лист1': 'LIST1',
            'Лист11': 'LIST11',
        },
        mdb_uchet: {
            'ном': 'NOM',
        },
    }
    return acc_dir, mdb_2010, mdb_2007, mdb_uchet, cfg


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


# ================== МИГРАЦИЯ ACCESS ==================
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


def _read_access_pair_map(mdb_path: Path, table_name: str, target_col_names: tuple):
    if not mdb_path.exists():
        raise FileNotFoundError(f'Файл Access не найден: {mdb_path}')

    acc_conn = _open_access_conn(mdb_path)
    acc_cur = None
    try:
        acc_cur = acc_conn.cursor()
        acc_cur.execute(f'SELECT TOP 1 * FROM [{table_name}]')
        cols = [c[0] for c in acc_cur.description]

        pk_col = next((c for c in cols if c.strip().lower() in ('заказчи', 'заказчик', 'zaknum')), None)
        val_col = next((c for c in cols if c.strip().lower() in target_col_names), None)

        if not pk_col:
            raise RuntimeError(f'В {mdb_path.name} [{table_name}] не найден столбец заказа (Заказчи/ZAKNUM).')
        if not val_col:
            raise RuntimeError(f'В {mdb_path.name} [{table_name}] не найден столбец {target_col_names}.')

        acc_cur.execute(f'SELECT [{pk_col}], [{val_col}] FROM [{table_name}] WHERE [{pk_col}] IS NOT NULL')
        data_map = {}
        for row in acc_cur.fetchall():
            zak = clean_value(row[0])
            if not zak:
                continue
            zak_str = str(zak).strip()
            if not zak_str:
                continue
            val = clean_value(row[1])
            if zak_str not in data_map or (val is not None and str(val).strip() != ''):
                data_map[zak_str] = val
        return data_map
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


def force_update_ship_date_and_zayavka():
    t0 = time.time()
    _, mdb_2010, mdb_2007, _, _ = _get_access_paths()
    src_db = config_db.SRC_DB

    log.info('=' * 60)
    log.info(f'▶ ПРИНУДИТЕЛЬНОЕ ОБНОВЛЕНИЕ ИЗ ACCESS [{config_db.APP_ENV}]')
    log.info(f'   Папка Access: {config_db.ACCESS_DIR}')

    ship_map = _read_access_pair_map(mdb_2010, 'Лист1', ('дата отгрузки',))
    zayavka_map = _read_access_pair_map(mdb_2007, 'Лист1', ('заявка',))

    my_conn = connect(src_db)
    try:
        with my_conn.cursor() as cur:
            def _update_table_col(table_name, target_col_names, mapping):
                cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`{table_name}`")
                cols = [r[0] for r in cur.fetchall()]
                pk_col = next((c for c in cols if c.strip().lower() in ('заказчи', 'заказчик', 'заказ', 'zaknum')), None)
                val_col = next((c for c in cols if c.strip().lower() in target_col_names), None)
                if not pk_col or not val_col:
                    return 0
                sql = f"UPDATE `{src_db}`.`{table_name}` SET `{val_col}` = %s WHERE `{pk_col}` = %s"
                items = [(val, zak) for zak, val in mapping.items()]
                for i in range(0, len(items), BATCH_SIZE):
                    cur.executemany(sql, items[i:i + BATCH_SIZE])
                return len(items)

            cnt_ship_11 = _update_table_col('LIST11', ('дата отгрузки',), ship_map)
            _update_table_col('LIST1', ('дата отгрузки',), ship_map)
            cnt_zayavka = _update_table_col('LIST1', ('заявка',), zayavka_map)
            my_conn.commit()

        log.info(
            f'✅ Обновлено за {time.time() - t0:.1f} сек | '
            f'Дата отгрузки (2010.mdb -> LIST11): {cnt_ship_11:,} | '
            f'Заявка (СПИСАНИЕ 2007.mdb -> LIST1): {cnt_zayavka:,}'
        )
        return {'ship_date': cnt_ship_11, 'zayavka': cnt_zayavka}
    except Exception:
        my_conn.rollback()
        raise
    finally:
        my_conn.close()


def run_access_migration():
    src_db = config_db.SRC_DB
    acc_dir, _, _, _, access_cfg = _get_access_paths()

    log.info('=' * 60)
    log.info(f'▶ МИГРАЦИЯ ACCESS -> {src_db} (источник: {acc_dir})')

    has_errors = False
    my_conn = None
    my_cur = None

    try:
        my_conn = connect(src_db)
        my_cur = my_conn.cursor()

        for mdb_path, tables_map in access_cfg.items():
            if not mdb_path.exists():
                log.error(f'❌ Файл базы Access не найден: {mdb_path}')
                has_errors = True
                continue

            log.info(f'   Открываю базу {mdb_path.name}...')

            try:
                acc_conn = _open_access_conn(mdb_path)
            except Exception as e:
                log.error(f"❌ {e}")
                has_errors = True
                continue

            acc_cur = None
            try:
                acc_cur = acc_conn.cursor()

                for acc_tbl, my_tbl in tables_map.items():
                    t0 = time.time()
                    log.info(f'      Синхронизация [{acc_tbl}] -> `{my_tbl}`...')
                    try:
                        acc_cur.execute(f'SELECT * FROM [{acc_tbl}]')
                        rows = acc_cur.fetchall()
                    except pyodbc.Error as e:
                        log.error(f'         ❌ Ошибка чтения [{acc_tbl}]: {e}')
                        has_errors = True
                        continue

                    if not rows:
                        log.warning(f'         Таблица [{acc_tbl}] пуста или не найдена.')
                        continue

                    valid_cols = []
                    valid_indices = []
                    for idx, col in enumerate(acc_cur.description):
                        c_name = col[0]
                        if c_name.lower().startswith('s_'):
                            continue
                        c_type, d_size = col[1], col[2]
                        valid_cols.append((c_name, c_type, d_size))
                        valid_indices.append(idx)

                    if not valid_cols:
                        log.warning(f'         Нет доступных для миграции колонок в [{acc_tbl}]')
                        continue

                    try:
                        col_defs = [
                            f"`{c_name}` {get_mysql_type(c_type, d_size)}"
                            for c_name, c_type, d_size in valid_cols
                        ]
                        create_sql = (
                            f"CREATE TABLE IF NOT EXISTS `{src_db}`.`{my_tbl}` "
                            f"({', '.join(col_defs)}) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;"
                        )
                        my_cur.execute(create_sql)

                        primary_col = next(
                            (c[0] for c in valid_cols if c[0].lower() in ('заказчи', 'заказчик', 'zaknum')),
                            None
                        )
                        primary_pos = (
                            next(i for i, c in enumerate(valid_cols) if c[0] == primary_col)
                            if primary_col else None
                        )
                        col_names = [f"`{c[0]}`" for c in valid_cols]
                        placeholders = ", ".join(["%s"] * len(col_names))

                        if my_tbl == 'LIST1':
                            if not primary_col:
                                log.error('         ❌ В LIST1 не найден ключевой столбец заказа — пропуск во избежание дублей.')
                                has_errors = True
                                continue

                            my_cur.execute(
                                f"SHOW INDEX FROM `{src_db}`.`{my_tbl}` "
                                f"WHERE Non_unique = 0 AND Column_name = %s",
                                (primary_col,)
                            )
                            has_unique = bool(my_cur.fetchall())

                            if not has_unique:
                                try:
                                    my_cur.execute(
                                        f"ALTER TABLE `{src_db}`.`{my_tbl}` "
                                        f"ADD UNIQUE INDEX `idx_pk_list1` (`{primary_col}`(100))"
                                    )
                                    has_unique = True
                                except Exception as idx_err:
                                    my_conn.rollback()
                                    log.error(
                                        f"         ❌ Не удалось создать уникальный индекс `idx_pk_list1` "
                                        f"на `{primary_col}`: {idx_err}"
                                    )
                                    has_errors = True
                                    continue

                            update_parts = []
                            for c_name, _, _ in valid_cols:
                                c_low = c_name.strip().lower()
                                if c_name == primary_col or c_low in LIST1_PROTECTED_COLS:
                                    continue
                                if c_low in LIST1_KEEP_IF_FILLED_COLS:
                                    update_parts.append(
                                        f"`{c_name}` = IF(`{c_name}` IS NULL OR TRIM(`{c_name}`) = '', "
                                        f"VALUES(`{c_name}`), `{c_name}`)"
                                    )
                                else:
                                    update_parts.append(f"`{c_name}` = VALUES(`{c_name}`)")

                            if not update_parts:
                                update_parts.append(f"`{primary_col}` = `{primary_col}`")

                            insert_sql = (
                                f"INSERT INTO `{src_db}`.`{my_tbl}` ({', '.join(col_names)}) "
                                f"VALUES ({placeholders}) "
                                f"ON DUPLICATE KEY UPDATE {', '.join(update_parts)}"
                            )
                        else:
                            my_cur.execute(f"DELETE FROM `{src_db}`.`{my_tbl}`")
                            insert_sql = (
                                f"INSERT INTO `{src_db}`.`{my_tbl}` ({', '.join(col_names)}) "
                                f"VALUES ({placeholders})"
                            )

                        batch = []
                        written = 0
                        skipped_empty_pk = 0

                        for row in rows:
                            cleaned_row = tuple(clean_value(row[i]) for i in valid_indices)
                            if my_tbl == 'LIST1' and primary_pos is not None:
                                pk_val = cleaned_row[primary_pos]
                                if pk_val is None or str(pk_val).strip() == '':
                                    skipped_empty_pk += 1
                                    continue

                            batch.append(cleaned_row)
                            written += 1

                            if len(batch) >= BATCH_SIZE:
                                my_cur.executemany(insert_sql, batch)
                                batch = []

                        if batch:
                            my_cur.executemany(insert_sql, batch)

                        my_conn.commit()
                        skip_note = f' (пропущено без № заказа: {skipped_empty_pk})' if skipped_empty_pk else ''
                        log.info(f'         Записано/Обновлено: {written:,} зап. за {time.time() - t0:.1f} сек{skip_note}')

                    except Exception as tbl_err:
                        my_conn.rollback()
                        log.error(f'         ❌ Ошибка записи `{my_tbl}` (выполнен rollback): {tbl_err}')
                        has_errors = True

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

    except Exception as e:
        log.error(f'❌ Критическая ошибка миграции Access: {e}')
        has_errors = True
        if my_conn:
            try:
                my_conn.rollback()
            except Exception:
                pass
    finally:
        if my_cur:
            try:
                my_cur.close()
            except Exception:
                pass
        if my_conn:
            try:
                my_conn.close()
            except Exception:
                pass

    return not has_errors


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
    log.info(f'CCalc_Sync v2.10 [{config_db.APP_ENV} -> {config_db.DB_HOST}] | {datetime.now():%Y-%m-%d %H:%M:%S}')
    log.info(f'Лог: {log_path}')
    log.info('=' * 60)

    t0 = time.time()
    try:
        access_ok = run_access_migration()
        dbf_ok = run_migrate()
        ensure_indexes()
        run_reports()
    except Exception as e:
        log.exception(f'❌ Фатальная ошибка: {e}')
        return 1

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