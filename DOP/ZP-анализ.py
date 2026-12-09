# -*- coding: utf-8 -*-
"""
Инструмент анализа БД CCALC для проектирования таблицы ZP (расчет зарплаты).
Собирает:
  1. Полные схемы и размеры всех таблиц CCALC.
  2. Анализ иерархии Заказ -> Конструкция -> Изделие (включая дубли KONNUM,
     связки KONID / NUMIZDELIE / BARCODEIZD / RAMAID / OBJID / PROFILTYPE).
  3. Справочники значений по BASE7, BASE14, BASE6, BASE8, BASE3, BASE10, NOM.
  4. Поиск источников всех материалов и фурнитуры из таблицы ZP по ключевым словам.
  5. Подробный срез 2-3 показательных заказов (или указанного --zaknum).
Сохраняет отчет в ./logs/ccalc_zp_analysis_YYYYMMDD_HHMMSS.txt
"""

import argparse
from datetime import datetime
from pathlib import Path

from config_db import SRC_DB, connect_db, clean_str

LOG_DIR = Path("./logs")
LOG_DIR.mkdir(parents=True, exist_ok=True)

# Ключевые слова для поиска источников колонок ZP в текстовых полях таблиц CCALC
ZP_KEYWORDS = {
    "дверная_створка": ["створка двери", "двер", "т118", "t118"],
    "штульп_профиль":  ["штульп", "shtulp"],
    "порог":           ["порог"],
    "армирование":     ["армир", "арм.", "усилит"],
    "резина":          ["резин", "уплотн"],
    "брус":            ["брус", "подставоч", "расшир"],
    "штапик":          ["штапик"],
    "добор":           ["добор", "расширител", "соединит"],
    "отлив":           ["отлив", "козыр"],
    "подоконник":      ["подокон"],
    "москитная_сетка": ["сетк", "москит", "м/с"],
    "петли_двери":     ["петл"],
    "копыта_двери":    ["копыт", "вкладыш", "свар"],
    "замки_двери":     ["замок", "замк", "цилиндр", "личин"],
    "туал_гарнитур":   ["туал", "сантех", "wc"],
    "шпингалеты":      ["шпингалет", "ригел"],
    "штульп_механизм": ["штульп", "шпингал", "привод"],
    "нажимные":        ["нажим", "гарнитур"],
    "офисные_ручки":   ["офис", "скоба", "бугель"],
    "ручка_оконная":   ["ручк"],
    "раздвижные":      ["раздвиж", "портал", "psk", "hs", "слайд"],
    "сендвич":         ["сендвич", "сэндвич", "панел"],
    "дистанция":       ["дист", "рамк", "тги", "tgi", "хром"],
}


class ReportWriter:
    def __init__(self, filepath: Path):
        self.filepath = filepath
        self.lines = []

    def h1(self, title: str):
        self.lines.append("")
        self.lines.append("=" * 90)
        self.lines.append(title)
        self.lines.append("=" * 90)

    def h2(self, title: str):
        self.lines.append("")
        self.lines.append(f"--- {title} ---")

    def p(self, text: str = ""):
        self.lines.append(str(text))

    def table(self, headers, rows, max_col_width=45):
        if not rows:
            self.lines.append("  (нет данных)")
            return
        str_rows = []
        for r in rows:
            str_rows.append([self._cut(v, max_col_width) for v in r])
        widths = [len(str(h)) for h in headers]
        for r in str_rows:
            for i, cell in enumerate(r):
                if i < len(widths):
                    widths[i] = max(widths[i], len(cell))
        fmt = " | ".join(f"{{:<{w}}}" for w in widths)
        sep = "-+-".join("-" * w for w in widths)
        self.lines.append("  " + fmt.format(*[str(h) for h in headers]))
        self.lines.append("  " + sep)
        for r in str_rows:
            padded = r + [""] * (len(widths) - len(r))
            self.lines.append("  " + fmt.format(*padded[:len(widths)]))

    @staticmethod
    def _cut(val, max_len):
        s = clean_str(val).replace("\r", " ").replace("\n", " ")
        return (s[:max_len - 1] + "…") if len(s) > max_len else s

    def save(self):
        self.filepath.write_text("\n".join(self.lines) + "\n", encoding="utf-8")


def get_schema_info(cur):
    cur.execute("""
        SELECT TABLE_NAME, TABLE_ROWS,
               ROUND((DATA_LENGTH + INDEX_LENGTH) / 1024 / 1024, 2) AS size_mb
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s
        ORDER BY TABLE_NAME
    """, (SRC_DB,))
    tables = cur.fetchall()

    cur.execute("""
        SELECT TABLE_NAME, COLUMN_NAME, DATA_TYPE, COLUMN_TYPE, IS_NULLABLE, COLUMN_KEY
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = %s
        ORDER BY TABLE_NAME, ORDINAL_POSITION
    """, (SRC_DB,))
    cols_by_table = {}
    for row in cur.fetchall():
        cols_by_table.setdefault(row["TABLE_NAME"], []).append(row)

    return tables, cols_by_table


def find_col(cols_meta, candidates):
    cmap = {c["COLUMN_NAME"].strip().lower(): c["COLUMN_NAME"] for c in cols_meta}
    for cand in candidates:
        if cand.lower() in cmap:
            return cmap[cand.lower()]
    return None


def pick_sample_orders(cur, cols_by_table, explicit_zaknum=None):
    if explicit_zaknum:
        return [explicit_zaknum.strip()]

    picked = []

    # 1. Заказ с повторяющимися KONNUM в BASE4 (если есть)
    if "BASE4" in cols_by_table:
        b4_cols = cols_by_table["BASE4"]
        c_zak = find_col(b4_cols, ["ZAKNUM"])
        c_kon = find_col(b4_cols, ["KONNUM"])
        if c_zak and c_kon:
            cur.execute(f"""
                SELECT `{c_zak}` AS z, COUNT(*) AS rows_cnt, COUNT(DISTINCT `{c_kon}`) AS uniq_kon
                FROM `{SRC_DB}`.`BASE4`
                WHERE `{c_zak}` IS NOT NULL
                GROUP BY `{c_zak}`
                HAVING rows_cnt > uniq_kon
                ORDER BY rows_cnt DESC
                LIMIT 2
            """)
            for r in cur.fetchall():
                z = clean_str(r["z"])
                if z and z not in picked:
                    picked.append(z)

    # 2. Заказ с дверью + окном + глухарем (или несколькими типами изделий в BASE7)
    if "BASE7" in cols_by_table:
        cur.execute(f"""
            SELECT ZAKNUM,
                   COUNT(DISTINCT KONNUM) AS kons,
                   COUNT(DISTINCT BARCODEIZD) AS izds,
                   SUM(CASE WHEN LOWER(MATNAME) LIKE '%двер%' THEN 1 ELSE 0 END) AS doors,
                   SUM(CASE WHEN LOWER(MATNAME) LIKE '%штульп%' THEN 1 ELSE 0 END) AS shtulp
            FROM `{SRC_DB}`.`BASE7`
            WHERE ZAKNUM IS NOT NULL AND PROFILTYPE IN (1, 2, 3)
            GROUP BY ZAKNUM
            HAVING doors > 0 AND izds >= 2
            ORDER BY ZAKNUM DESC
            LIMIT 2
        """)
        for r in cur.fetchall():
            z = clean_str(r["ZAKNUM"])
            if z and z not in picked:
                picked.append(z)

    # 3. Запасной вариант — просто 2 последних заказа из BASE1
    if len(picked) < 3 and "BASE1" in cols_by_table:
        cur.execute(f"SELECT DISTINCT ZAKNUM FROM `{SRC_DB}`.`BASE1` WHERE ZAKNUM IS NOT NULL ORDER BY ZAKNUM DESC LIMIT 5")
        for r in cur.fetchall():
            z = clean_str(r["ZAKNUM"])
            if z and z not in picked:
                picked.append(z)
            if len(picked) >= 3:
                break

    return picked[:3]


def analyze_hierarchy(cur, cols_by_table, rep: ReportWriter, sample_zaks):
    rep.h1("2. АНАЛИЗ ИЕРАРХИИ: ЗАКАЗ -> КОНСТРУКЦИЯ -> ИЗДЕЛИЕ")

    # 2.1 Анализ BASE4: дубли KONNUM, количество конструкций, площади, цвета, флаги
    if "BASE4" in cols_by_table:
        rep.h2("2.1 BASE4: уникальность KONNUM и KONID внутри одного заказа")
        b4_cols = cols_by_table["BASE4"]
        c_zak = find_col(b4_cols, ["ZAKNUM"])
        c_kon = find_col(b4_cols, ["KONNUM"])
        c_kid = find_col(b4_cols, ["KONID"])
        if c_zak and c_kon:
            cur.execute(f"""
                SELECT
                    COUNT(*) AS total_rows,
                    COUNT(DISTINCT `{c_zak}`) AS uniq_orders,
                    COUNT(DISTINCT CONCAT_WS('#', `{c_zak}`, `{c_kon}`)) AS uniq_zak_konnum
                    {f", COUNT(DISTINCT CONCAT_WS('#', `{c_zak}`, `{c_kid}`)) AS uniq_zak_konid" if c_kid else ""}
                FROM `{SRC_DB}`.`BASE4`
            """)
            row = cur.fetchone()
            rep.p(f"  Сводка BASE4: {dict(row)}")

            cur.execute(f"""
                SELECT `{c_zak}` AS ZAKNUM, `{c_kon}` AS KONNUM, COUNT(*) AS cnt
                FROM `{SRC_DB}`.`BASE4`
                GROUP BY `{c_zak}`, `{c_kon}`
                HAVING cnt > 1
                ORDER BY cnt DESC
                LIMIT 10
            """)
            dups = cur.fetchall()
            rep.p(f"  Примеры повторения (ZAKNUM, KONNUM) в BASE4 (топ 10): {len(dups)} найдено")
            if dups:
                rep.table(["ZAKNUM", "KONNUM", "Строк в BASE4"], [[r["ZAKNUM"], r["KONNUM"], r["cnt"]] for r in dups])

            # Проверяем подозрительные поля количества / площади / габаритов / цвета в BASE4
            interesting = [
                c["COLUMN_NAME"] for c in b4_cols
                if any(k in c["COLUMN_NAME"].lower() for k in (
                    "kol", "cnt", "qty", "num", "sq", "area", "plosh", "m2", "s_",
                    "width", "height", "shir", "vis", "len", "color", "ark", "door", "dver", "nosq", "stlp", "prim"
                ))
            ]
            rep.p(f"  Ключевые поля BASE4 (кол-во/площадь/цвет/флаги): {', '.join(interesting)}")

    # 2.2 Анализ BASE7: связка KONNUM / KONID / NUMIZDELIE / BARCODEIZD / RAMAID / OBJID / PROFILTYPE
    if "BASE7" in cols_by_table and sample_zaks:
        rep.h2(f"2.2 BASE7: структура изделий на примерах заказов {sample_zaks}")
        ph = ", ".join(["%s"] * len(sample_zaks))
        cur.execute(f"""
            SELECT
                ZAKNUM, KONNUM, KONID, NUMIZDELIE, BARCODEIZD, RAMAID, OBJID,
                PROFILTYPE, COUNT(*) AS det_cnt,
                ROUND(SUM(LENGTH) / 1000, 2) AS sum_m,
                GROUP_CONCAT(DISTINCT LEFT(MATNAME, 28) SEPARATOR '; ') AS mats
            FROM `{SRC_DB}`.`BASE7`
            WHERE ZAKNUM IN ({ph})
            GROUP BY ZAKNUM, KONNUM, KONID, NUMIZDELIE, BARCODEIZD, RAMAID, OBJID, PROFILTYPE
            ORDER BY ZAKNUM, KONNUM, KONID, NUMIZDELIE, BARCODEIZD, RAMAID, OBJID, PROFILTYPE
            LIMIT 120
        """, tuple(sample_zaks))
        rows = cur.fetchall()
        rep.table(
            ["ZAKNUM", "KONNUM", "KONID", "NUMIZD", "BARCODEIZD", "RAMAID", "OBJID", "PTYPE", "CNT", "SUM_M", "MATNAME"],
            [
                [r["ZAKNUM"], r["KONNUM"], r["KONID"], r["NUMIZDELIE"], r["BARCODEIZD"],
                 r["RAMAID"], r["OBJID"], r["PROFILTYPE"], r["det_cnt"], r["sum_m"], r["mats"]]
                for r in rows
            ],
            max_col_width=36
        )

        # Проверяем, сколько уникальных OBJID и RAMAID приходится на один BARCODEIZD для PROFILTYPE=1 и 2
        rep.h2("2.3 BASE7: проверка гипотезы BARCODEIZD + OBJID vs RAMAID (по последним 200 заказам)")
        cur.execute(f"""
            SELECT
                PROFILTYPE,
                COUNT(*) AS total_rows,
                COUNT(DISTINCT CONCAT_WS('#', ZAKNUM, KONNUM, BARCODEIZD)) AS uniq_bci,
                COUNT(DISTINCT CONCAT_WS('#', ZAKNUM, KONNUM, BARCODEIZD, OBJID)) AS uniq_bci_obj,
                COUNT(DISTINCT CONCAT_WS('#', ZAKNUM, KONNUM, BARCODEIZD, RAMAID)) AS uniq_bci_rama
            FROM `{SRC_DB}`.`BASE7`
            WHERE ZAKNUM IN (
                SELECT ZAKNUM FROM (
                    SELECT DISTINCT ZAKNUM FROM `{SRC_DB}`.`BASE7` ORDER BY ZAKNUM DESC LIMIT 200
                ) t
            )
            GROUP BY PROFILTYPE
            ORDER BY PROFILTYPE
        """)
        rows = cur.fetchall()
        rep.table(
            ["PROFILTYPE", "Строк", "Уник.(ZAK+KON+BCI)", "Уник.(ZAK+KON+BCI+OBJID)", "Уник.(ZAK+KON+BCI+RAMAID)"],
            [[r["PROFILTYPE"], r["total_rows"], r["uniq_bci"], r["uniq_bci_obj"], r["uniq_bci_rama"]] for r in rows]
        )


def analyze_catalogs(cur, cols_by_table, rep: ReportWriter):
    rep.h1("3. СПРАВОЧНИКИ И УНИКАЛЬНЫЕ КАТЕГОРИИ В ТАБЛИЦАХ CCALC")

    # 3.1 BASE7 по PROFILTYPE
    if "BASE7" in cols_by_table:
        rep.h2("3.1 BASE7: распределение PROFILTYPE и примеры MATNAME")
        cur.execute(f"""
            SELECT PROFILTYPE, COUNT(*) AS cnt,
                   COUNT(DISTINCT MATART) AS uniq_art,
                   GROUP_CONCAT(DISTINCT LEFT(MATNAME, 30) ORDER BY MATNAME SEPARATOR ' | ') AS sample_names
            FROM (
                SELECT PROFILTYPE, MATART, MATNAME
                FROM `{SRC_DB}`.`BASE7`
                ORDER BY ZAKNUM DESC
                LIMIT 50000
            ) sub
            GROUP BY PROFILTYPE
            ORDER BY PROFILTYPE
        """)
        rows = cur.fetchall()
        rep.table(
            ["PROFILTYPE", "Строк (из 50k)", "Уник. MATART", "Примеры MATNAME"],
            [[r["PROFILTYPE"], r["cnt"], r["uniq_art"], r["sample_names"]] for r in rows],
            max_col_width=65
        )

    # 3.2 BASE14 по SOURCETYPE
    if "BASE14" in cols_by_table:
        rep.h2("3.2 BASE14: распределение SOURCETYPE и примеры MATNAME (последние 50k строк)")
        cur.execute(f"""
            SELECT SOURCETYPE, COUNT(*) AS cnt,
                   COUNT(DISTINCT MATART) AS uniq_art,
                   MIN(L) AS min_l, MAX(L) AS max_l,
                   MIN(L4CALC) AS min_l4, MAX(L4CALC) AS max_l4,
                   GROUP_CONCAT(DISTINCT LEFT(MATNAME, 28) ORDER BY MATNAME SEPARATOR ' | ') AS sample_names
            FROM (
                SELECT SOURCETYPE, MATART, MATNAME, L, L4CALC
                FROM `{SRC_DB}`.`BASE14`
                ORDER BY ZAKNUM DESC
                LIMIT 50000
            ) sub
            GROUP BY SOURCETYPE
            ORDER BY SOURCETYPE
        """)
        rows = cur.fetchall()
        rep.table(
            ["SOURCETYPE", "Строк", "Уник.ART", "L min..max", "L4CALC min..max", "Примеры MATNAME"],
            [[r["SOURCETYPE"], r["cnt"], r["uniq_art"], f"{r['min_l']}..{r['max_l']}",
              f"{r['min_l4']}..{r['max_l4']}", r["sample_names"]] for r in rows],
            max_col_width=55
        )

    # 3.3 BASE6 (заполнения / стеклопакеты)
    if "BASE6" in cols_by_table:
        rep.h2("3.3 BASE6: топ-30 формул заполнений SPNAME")
        cur.execute(f"""
            SELECT SPNAME, COUNT(*) AS cnt,
                   MIN(L) AS min_l, MAX(L) AS max_l,
                   MIN(H) AS min_h, MAX(H) AS max_h,
                   MIN(KOLVO) AS min_k, MAX(KOLVO) AS max_k
            FROM `{SRC_DB}`.`BASE6`
            GROUP BY SPNAME
            ORDER BY cnt DESC
            LIMIT 30
        """)
        rows = cur.fetchall()
        rep.table(
            ["SPNAME", "Кол-во строк", "L", "H", "KOLVO"],
            [[r["SPNAME"], r["cnt"], f"{r['min_l']}..{r['max_l']}",
              f"{r['min_h']}..{r['max_h']}", f"{r['min_k']}..{r['max_k']}"] for r in rows],
            max_col_width=45
        )

    # 3.4 BASE8 (фурнитура / створки)
    if "BASE8" in cols_by_table:
        rep.h2("3.4 BASE8: топ-30 комбинаций NAME / TypeName / NAPRNAME")
        b8_cols = cols_by_table["BASE8"]
        c_type = find_col(b8_cols, ["TypeName", "TYPENAME"])
        c_napr = find_col(b8_cols, ["NAPRNAME"])
        c_name = find_col(b8_cols, ["NAME"])
        if c_name:
            sel_t = f"`{c_type}`" if c_type else "''"
            sel_n = f"`{c_napr}`" if c_napr else "''"
            cur.execute(f"""
                SELECT `{c_name}` AS nm, {sel_t} AS tp, {sel_n} AS np, COUNT(*) AS cnt
                FROM `{SRC_DB}`.`BASE8`
                GROUP BY `{c_name}`, {sel_t}, {sel_n}
                ORDER BY cnt DESC
                LIMIT 30
            """)
            rows = cur.fetchall()
            rep.table(["NAME", "TypeName", "NAPRNAME", "Строк"],
                      [[r["nm"], r["tp"], r["np"], r["cnt"]] for r in rows])

    # 3.5 BASE3 и BASE10 (ранее не разбирались)
    for tbl in ("BASE3", "BASE10"):
        if tbl in cols_by_table:
            rep.h2(f"3.5 {tbl}: первые 10 строк")
            cols = [c["COLUMN_NAME"] for c in cols_by_table[tbl]]
            cur.execute(f"SELECT * FROM `{SRC_DB}`.`{tbl}` LIMIT 10")
            rows = cur.fetchall()
            rep.table(cols, [[r.get(c) for c in cols] for r in rows], max_col_width=24)

    # 3.6 NOM (группы номенклатуры)
    if "NOM" in cols_by_table:
        rep.h2("3.6 NOM: колонки и распределение по группам")
        nom_cols = [c["COLUMN_NAME"] for c in cols_by_table["NOM"]]
        rep.p(f"  Колонки NOM: {', '.join(nom_cols)}")
        c_var = find_col(cols_by_table["NOM"], ["Вариант", "Группа", "GR", "TYPE"])
        if c_var:
            cur.execute(f"""
                SELECT `{c_var}` AS grp, COUNT(*) AS cnt
                FROM `{SRC_DB}`.`NOM`
                GROUP BY `{c_var}`
                ORDER BY cnt DESC
                LIMIT 40
            """)
            rows = cur.fetchall()
            rep.table([c_var, "Кол-во позиций в NOM"], [[r["grp"], r["cnt"]] for r in rows])


def search_zp_keywords(cur, cols_by_table, rep: ReportWriter):
    rep.h1("4. ПОИСК ИСТОЧНИКОВ ПОКАЗАТЕЛЕЙ ZP ПО КЛЮЧЕВЫМ СЛОВАМ")

    # Ищем по таблицам с наименованиями материалов/элементов
    targets = []
    for tbl in ("BASE3", "BASE6", "BASE7", "BASE8", "BASE10", "BASE14", "NOM"):
        if tbl not in cols_by_table:
            continue
        c_list = cols_by_table[tbl]
        name_col = find_col(c_list, ["MATNAME", "SPNAME", "NAME", "Наименование", "NAME_MAT", "TEXT"])
        art_col = find_col(c_list, ["MATART", "ART", "Артикул", "CODE_DETAL"])
        type_col = find_col(c_list, ["PROFILTYPE", "SOURCETYPE", "Вариант", "TypeName", "TYPENAME"])
        if name_col:
            targets.append((tbl, name_col, art_col, type_col))

    summary_rows = []
    for kw_group, patterns in ZP_KEYWORDS.items():
        found_places = []
        for tbl, name_col, art_col, type_col in targets:
            like_clause = " OR ".join([f"LOWER(`{name_col}`) LIKE %s" for _ in patterns])
            params = tuple(f"%{p}%" for p in patterns)
            sel_type = f"`{type_col}`" if type_col else "''"
            sel_art = f"`{art_col}`" if art_col else "''"
            try:
                cur.execute(f"""
                    SELECT {sel_type} AS tp, {sel_art} AS art, `{name_col}` AS nm, COUNT(*) AS cnt
                    FROM `{SRC_DB}`.`{tbl}`
                    WHERE {like_clause}
                    GROUP BY {sel_type}, {sel_art}, `{name_col}`
                    ORDER BY cnt DESC
                    LIMIT 5
                """, params)
                hits = cur.fetchall()
                if hits:
                    examples = "; ".join(
                        f"[{h['tp']}] {clean_str(h['art'])} {clean_str(h['nm'])[:28]} ({h['cnt']})"
                        for h in hits[:3]
                    )
                    found_places.append(f"{tbl}: {examples}")
            except Exception as e:
                found_places.append(f"{tbl}: ERR({e})")

        if not found_places:
            summary_rows.append([kw_group, "НЕ НАЙДЕНО", ""])
        else:
            for idx, fp in enumerate(found_places):
                tbl_name, ex = fp.split(": ", 1)
                summary_rows.append([kw_group if idx == 0 else "", tbl_name, ex])

    rep.table(["Категория ZP", "Таблица", "Топ совпадений ([тип] арт наименование (кол-во))"], summary_rows, max_col_width=95)


def dump_sample_orders(cur, cols_by_table, rep: ReportWriter, sample_zaks):
    rep.h1(f"5. ДЕТАЛЬНЫЙ СРЕЗ ПОКАЗАТЕЛЬНЫХ ЗАКАЗОВ: {', '.join(sample_zaks)}")

    for zk in sample_zaks:
        rep.h2(f"=== ЗАКАЗ {zk} ===")
        for tbl in ("LIST11", "LIST1", "BASE1", "BASE4", "BASE6", "BASE8", "BASE3", "BASE10", "BASE14"):
            if tbl not in cols_by_table:
                continue
            c_list = cols_by_table[tbl]
            zak_col = find_col(c_list, ["ZAKNUM", "Заказчи", "Заказчик", "Заказ"])
            if not zak_col:
                continue
            cols = [c["COLUMN_NAME"] for c in c_list if c["DATA_TYPE"] not in ("blob", "longblob", "mediumblob")]
            sel_cols = ", ".join(f"`{c}`" for c in cols)
            cur.execute(
                f"SELECT {sel_cols} FROM `{SRC_DB}`.`{tbl}` WHERE `{zak_col}` = %s LIMIT 20",
                (zk,)
            )
            rows = cur.fetchall()
            rep.p(f"\n  [{tbl}] найдено строк (показано до 20): {len(rows)}")
            if rows:
                # Оставляем только непустые столбцы для компактности отчета
                non_empty_cols = [
                    c for c in cols
                    if any(clean_str(r.get(c)) not in ("", "0", "0.0") for r in rows)
                ]
                if not non_empty_cols:
                    non_empty_cols = cols[:12]
                rep.table(non_empty_cols, [[r.get(c) for c in non_empty_cols] for r in rows], max_col_width=24)


def main():
    parser = argparse.ArgumentParser(description="Анализ БД CCALC для модуля ЗП")
    parser.add_argument("--zaknum", type=str, default=None, help="Конкретный № заказа для детального разбора")
    args = parser.parse_args()

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_path = LOG_DIR / f"ccalc_zp_analysis_{ts}.txt"
    rep = ReportWriter(report_path)

    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            rep.h1(f"1. СХЕМА И РАЗМЕР ТАБЛИЦ БД {SRC_DB} ({datetime.now():%Y-%m-%d %H:%M:%S})")
            tables, cols_by_table = get_schema_info(cur)
            rep.table(
                ["Таблица", "Строк (оценка)", "Размер, МБ", "Кол-во колонок"],
                [[t["TABLE_NAME"], t["TABLE_ROWS"], t["size_mb"], len(cols_by_table.get(t["TABLE_NAME"], []))]
                 for t in tables]
            )

            for t in tables:
                tname = t["TABLE_NAME"]
                rep.h2(f"Структура `{tname}`")
                c_rows = [
                    [c["COLUMN_NAME"], c["COLUMN_TYPE"], c["IS_NULLABLE"], c["COLUMN_KEY"]]
                    for c in cols_by_table.get(tname, [])
                ]
                rep.table(["Столбец", "Тип", "NULL", "Ключ"], c_rows, max_col_width=32)

            sample_zaks = pick_sample_orders(cur, cols_by_table, explicit_zaknum=args.zaknum)
            print(f"Выбранные для анализа заказы: {sample_zaks}")

            analyze_hierarchy(cur, cols_by_table, rep, sample_zaks)
            analyze_catalogs(cur, cols_by_table, rep)
            search_zp_keywords(cur, cols_by_table, rep)
            dump_sample_orders(cur, cols_by_table, rep, sample_zaks)

        rep.save()
        print(f"Отчет успешно сохранен: {report_path.resolve()}")
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


if __name__ == "__main__":
    main()