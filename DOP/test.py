import mysql.connector

OFFICE_CFG = {
    "host": "192.168.0.10",
    "port": 3306,
    "user": "workshop",
    "password": "w0rK5h0p",
    "charset": "utf8mb4",
}

LOCAL_CFG = {
    "host": "127.0.0.1",
    "port": 3306,
    "user": "workshop",
    "password": "w0rK5h0p",
    "charset": "utf8mb4",
}

DATABASES = ["workshop", "CCALC"]


def verify_migration():
    src_conn = mysql.connector.connect(**OFFICE_CFG)
    src_cur = src_conn.cursor()

    dst_conn = mysql.connector.connect(**LOCAL_CFG)
    dst_cur = dst_conn.cursor()

    all_ok = True

    for db in DATABASES:
        print(f"\n=== Проверка базы `{db}` ===")
        src_cur.execute(
            "SELECT TABLE_NAME FROM information_schema.tables "
            "WHERE TABLE_SCHEMA = %s AND TABLE_TYPE = 'BASE TABLE' ORDER BY TABLE_NAME",
            (db,),
        )
        src_tables = [r[0] for r in src_cur.fetchall()]

        dst_cur.execute(
            "SELECT TABLE_NAME FROM information_schema.tables "
            "WHERE TABLE_SCHEMA = %s AND TABLE_TYPE = 'BASE TABLE' ORDER BY TABLE_NAME",
            (db,),
        )
        dst_tables = set(r[0] for r in dst_cur.fetchall())

        for tbl in src_tables:
            if tbl not in dst_tables:
                print(f"  [ОШИБКА] Таблица `{tbl}` отсутствует локально!")
                all_ok = False
                continue

            src_cur.execute(f"SELECT COUNT(*) FROM `{db}`.`{tbl}`")
            src_cnt = src_cur.fetchone()[0]

            dst_cur.execute(f"SELECT COUNT(*) FROM `{db}`.`{tbl}`")
            dst_cnt = dst_cur.fetchone()[0]

            if src_cnt == dst_cnt:
                print(f"  [OK] {tbl:25s} -> {dst_cnt} строк")
            else:
                print(f"  [РАСХОЖДЕНИЕ] {tbl:25s} -> офис: {src_cnt}, локально: {dst_cnt}")
                all_ok = False

    src_cur.close()
    src_conn.close()
    dst_cur.close()
    dst_conn.close()

    print("\nИТОГ:", "ВСЕ ТАБЛИЦЫ И СТРОКИ СОВПАДАЮТ!" if all_ok else "ЕСТЬ РАСХОЖДЕНИЯ, ПРОВЕРЬТЕ ВЫВОД ВЫШЕ.")


if __name__ == "__main__":
    verify_migration()