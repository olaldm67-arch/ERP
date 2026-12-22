# -*- coding: utf-8 -*-
"""
Отдельный скрипт отчёта: export_per_zam_2026.py
Использует библиотеки основного проекта ERP (`config_db`, `openpyxl`).

Задача:
  Выбрать все заказы, отгруженные в 2026 году, в названии (номере) которых
  встречается «пер» или «зам» (регистронезависимо), и выгрузить в Excel (.xlsx)
  на два листа:
    1) «Список заказов» — перечень заказов с датой заявки и датой отгрузки;
    2) «Материалы»      — суммарный список материалов из CCALC.BASE3 по всем
                          этим заказам (Артикул, Тип 1 (NOM.тип1), Наименование, Цвет, Количество, Ед. изм.).

Запуск:
  python export_per_zam_2026.py
  python export_per_zam_2026.py --year 2026 --out C:\ERP\per_zam_2026.xlsx
"""

import argparse
import os
import re
import sys
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config_db import (
    SRC_DB,
    clean_str,
    connect_db,
    format_date_obj,
    parse_db_date,
)

KEYWORDS = ("пер", "зам")


def _to_float(val, default=0.0):
    if val is None:
        return default
    try:
        return float(str(val).replace(",", ".").strip())
    except (ValueError, TypeError):
        return default


def _natural_sort_ru(text):
    s = clean_str(text).lower().replace("ё", "е")
    if not s:
        return (1, [])
    return (0, [int(tok) if tok.isdigit() else tok for tok in re.split(r"(\d+)", s)])


def _find_col(cols, exact_candidates, substr_candidates=()):
    cmap = {c.strip().lower(): c for c in cols}
    for cand in exact_candidates:
        if cand.lower() in cmap:
            return cmap[cand.lower()]
    for c in cols:
        cl = c.strip().lower()
        if any(sub.lower() in cl for sub in substr_candidates):
            return c
    return None


def _matches_keywords(zaknum: str, keywords=KEYWORDS, match_all=False) -> list:
    """Возвращает список совпавших ключевых подстрок в названии заказа."""
    z_low = clean_str(zaknum).lower()
    if not z_low:
        return []
    matched = [kw for kw in keywords if kw.lower() in z_low]
    if match_all:
        return matched if len(matched) == len(keywords) else []
    return matched


def fetch_shipped_orders_per_zam(year=2026, keywords=KEYWORDS, match_all=False):
    """
    Собирает заказы из CCALC.LIST1 и CCALC.LIST11, у которых:
      - дата отгрузки попадает в указанный год (по умолчанию 2026);
      - в названии заказа (ZAKNUM / Заказчи) есть «пер» или «зам» (или оба при match_all=True).
    """
    conn = None
    try:
        conn = connect_db(SRC_DB)
        orders_map = {}  # zaknum -> dict

        with conn.cursor(dictionary=True, buffered=True) as cur:
            # 1. Читаем CCALC.LIST11 (основной источник даты отгрузки)
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'LIST11'")
            if cur.fetchone():
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST11`")
                cols11 = [r["Field"] for r in cur.fetchall()]
                c_zak = _find_col(cols11, ["Заказчи", "Заказчик", "Заказ", "ZAKNUM"], ["заказ", "zak"]) or cols11[0]
                c_ship = _find_col(cols11, ["Дата отгрузки", "дата отгрузки", "Отгрузка"], ["отгруз", "ship"])
                c_dzay = _find_col(cols11, ["Дата заявки", "дата заявки", "Дата"], ["дата заяв"])
                c_prim = _find_col(cols11, ["комент", "Комент", "Примечание"], ["комент", "примеч"])

                sel_ship = f"MAX(`{c_ship}`) AS D_SHIP" if c_ship else "NULL AS D_SHIP"
                sel_dzay = f"MAX(`{c_dzay}`) AS D_ZAY" if c_dzay else "NULL AS D_ZAY"
                sel_prim = f"MAX(`{c_prim}`) AS PRIM" if c_prim else "'' AS PRIM"

                cur.execute(
                    f"SELECT `{c_zak}` AS ZAKNUM, {sel_dzay}, {sel_ship}, {sel_prim} "
                    f"FROM `{SRC_DB}`.`LIST11` "
                    f"WHERE `{c_zak}` IS NOT NULL AND TRIM(CAST(`{c_zak}` AS CHAR)) <> '' "
                    f"GROUP BY `{c_zak}`"
                )
                for r in cur.fetchall():
                    zk = clean_str(r.get("ZAKNUM"))
                    if not zk:
                        continue
                    orders_map[zk] = {
                        "zaknum": zk,
                        "date_zay": parse_db_date(r.get("D_ZAY")),
                        "date_ship": parse_db_date(r.get("D_SHIP")),
                        "prim": clean_str(r.get("PRIM")),
                    }

            # 2. Дополняем из CCALC.LIST1 (дата заявки, резервная дата отгрузки, примечание)
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'LIST1'")
            if cur.fetchone():
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                cols1 = [r["Field"] for r in cur.fetchall()]
                c_zak = _find_col(cols1, ["Заказчи", "Заказчик", "ZAKNUM"], ["заказч", "zak"]) or cols1[0]
                c_ship = _find_col(cols1, ["Дата отгрузки", "дата отгрузки", "Отгрузка"], ["отгруз", "ship"])
                c_dzay = _find_col(cols1, ["Дата заявки", "дата заявки", "Дата"], ["дата заяв"])
                c_prim = _find_col(cols1, ["комент", "Комент", "Примечание"], ["комент", "примеч"])

                sel_ship = f"MAX(`{c_ship}`) AS D_SHIP" if c_ship else "NULL AS D_SHIP"
                sel_dzay = f"MAX(`{c_dzay}`) AS D_ZAY" if c_dzay else "NULL AS D_ZAY"
                sel_prim = f"MAX(`{c_prim}`) AS PRIM" if c_prim else "'' AS PRIM"

                cur.execute(
                    f"SELECT `{c_zak}` AS ZAKNUM, {sel_dzay}, {sel_ship}, {sel_prim} "
                    f"FROM `{SRC_DB}`.`LIST1` "
                    f"WHERE `{c_zak}` IS NOT NULL AND TRIM(CAST(`{c_zak}` AS CHAR)) <> '' "
                    f"GROUP BY `{c_zak}`"
                )
                for r in cur.fetchall():
                    zk = clean_str(r.get("ZAKNUM"))
                    if not zk:
                        continue
                    d_zay = parse_db_date(r.get("D_ZAY"))
                    d_ship = parse_db_date(r.get("D_SHIP"))
                    prim = clean_str(r.get("PRIM"))
                    if zk not in orders_map:
                        orders_map[zk] = {
                            "zaknum": zk,
                            "date_zay": d_zay,
                            "date_ship": d_ship,
                            "prim": prim,
                        }
                    else:
                        slot = orders_map[zk]
                        if slot["date_zay"] is None and d_zay is not None:
                            slot["date_zay"] = d_zay
                        if slot["date_ship"] is None and d_ship is not None:
                            slot["date_ship"] = d_ship
                        if not slot["prim"] and prim:
                            slot["prim"] = prim

        # 3. Фильтрация по году отгрузки и подстрокам «пер» / «зам»
        matched_orders = []
        for slot in orders_map.values():
            d_ship = slot["date_ship"]
            if d_ship is None or d_ship.year != int(year):
                continue
            hits = _matches_keywords(slot["zaknum"], keywords=keywords, match_all=match_all)
            if not hits:
                continue
            slot["matched_tags"] = ", ".join(hits)
            matched_orders.append(slot)

        matched_orders.sort(
            key=lambda x: (
                x["date_ship"] or date.min,
                x["date_zay"] or date.min,
                _natural_sort_ru(x["zaknum"]),
            )
        )
        return matched_orders
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_materials_for_orders(zaknums):
    """
    Агрегирует материалы из CCALC.BASE3 по списку заказов `zaknums`
    (с дозаполнением пустых цвета/ед.изм./наименования из CCALC.NOM).
    Группировка по (Артикул, Наименование, Цвет, Ед. изм.) с суммированием KOLVO.
    """
    clean_z = sorted({clean_str(z) for z in (zaknums or []) if clean_str(z)})
    if not clean_z:
        return []

    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`BASE3`")
            b3_cols = [r["Field"] for r in cur.fetchall()]

            c_zak = _find_col(b3_cols, ["ZAKNUM"], ["zak"])
            if not c_zak:
                raise RuntimeError(f"В {SRC_DB}.BASE3 не найден столбец ZAKNUM.")
            c_art = _find_col(b3_cols, ["MATART"], ["art"])
            c_name = _find_col(b3_cols, ["MATNAME", "NAME"], ["matname", "name"])
            c_col = _find_col(b3_cols, ["MATCOLOR", "MATKOLOR", "COLOR", "COLORNAME"], ["color", "kolor", "цвет"])
            c_ed = _find_col(b3_cols, ["EDIZM"], ["edizm"])
            c_kol = _find_col(b3_cols, ["KOLVO"], [])

            # Подгружаем справочник NOM для `тип1` и резервного заполнения цвета/ед.изм./наименования
            nom_map = {}
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'NOM'")
            if cur.fetchone():
                try:
                    cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`NOM`")
                    nom_cols = [r["Field"] for r in cur.fetchall()]
                    c_n_art = _find_col(nom_cols, ["MATART"], ["matart"]) or "MATART"
                    c_n_name = _find_col(nom_cols, ["MATNAME"], ["matname"])
                    c_n_ei = _find_col(nom_cols, ["е_и", "EDIZM"], ["е_и", "edizm"])
                    c_n_col = _find_col(nom_cols, ["цвет", "COLOR", "MATCOLOR"], ["цвет", "color"])
                    c_n_tip1 = _find_col(nom_cols, ["тип1", "ТИП1", "TIP1", "тип 1"], ["тип1", "tip1"])

                    sel_n_name = f"MAX(NULLIF(TRIM(`{c_n_name}`), '')) AS NOM_NAME" if c_n_name else "'' AS NOM_NAME"
                    sel_n_ei = f"MAX(NULLIF(TRIM(`{c_n_ei}`), '')) AS NOM_EI" if c_n_ei else "'' AS NOM_EI"
                    sel_n_col = f"MAX(NULLIF(TRIM(`{c_n_col}`), '')) AS NOM_COLOR" if c_n_col else "'' AS NOM_COLOR"
                    sel_n_tip1 = f"MAX(NULLIF(TRIM(CAST(`{c_n_tip1}` AS CHAR)), '')) AS NOM_TIP1" if c_n_tip1 else "'' AS NOM_TIP1"

                    cur.execute(
                        f"SELECT TRIM(`{c_n_art}`) AS MATART, "
                        f"{sel_n_name}, {sel_n_ei}, {sel_n_col}, {sel_n_tip1} "
                        f"FROM `{SRC_DB}`.`NOM` "
                        f"WHERE `{c_n_art}` IS NOT NULL AND TRIM(`{c_n_art}`) <> '' "
                        f"GROUP BY TRIM(`{c_n_art}`)"
                    )
                    for r in cur.fetchall():
                        ak = clean_str(r.get("MATART")).lower()
                        if ak:
                            nom_map[ak] = {
                                "matname": clean_str(r.get("NOM_NAME")),
                                "edizm": clean_str(r.get("NOM_EI")),
                                "color": clean_str(r.get("NOM_COLOR")),
                                "tip1": clean_str(r.get("NOM_TIP1")),
                            }
                except Exception:
                    pass

            sel_art = f"TRIM(`{c_art}`) AS MATART" if c_art else "'' AS MATART"
            sel_name = f"TRIM(`{c_name}`) AS MATNAME" if c_name else "'' AS MATNAME"
            sel_col = f"TRIM(`{c_col}`) AS MATCOLOR" if c_col else "'' AS MATCOLOR"
            sel_ed = f"TRIM(`{c_ed}`) AS EDIZM" if c_ed else "'' AS EDIZM"
            sel_kol = f"COALESCE(`{c_kol}`, 0) AS KOLVO" if c_kol else "0 AS KOLVO"

            agg = {}
            chunk_size = 200
            for start in range(0, len(clean_z), chunk_size):
                chunk = clean_z[start:start + chunk_size]
                ph = ", ".join(["%s"] * len(chunk))
                cur.execute(
                    f"SELECT {sel_art}, {sel_name}, {sel_col}, {sel_ed}, {sel_kol} "
                    f"FROM `{SRC_DB}`.`BASE3` "
                    f"WHERE TRIM(`{c_zak}`) IN ({ph})",
                    tuple(chunk),
                )
                for r in cur.fetchall():
                    kol = _to_float(r.get("KOLVO"), 0.0)
                    if abs(kol) < 1e-9:
                        continue
                    art = clean_str(r.get("MATART"))
                    nom = nom_map.get(art.lower(), {})
                    mname = clean_str(r.get("MATNAME")) or nom.get("matname") or art
                    mcol = clean_str(r.get("MATCOLOR")) or nom.get("color") or ""
                    edizm = clean_str(r.get("EDIZM")) or nom.get("edizm") or ""
                    tip1 = nom.get("tip1") or ""
                    if not art and not mname:
                        continue

                    key = (art.lower(), mname.lower(), mcol.lower(), edizm.lower())
                    if key not in agg:
                        agg[key] = {
                            "matart": art,
                            "tip1": tip1,
                            "matname": mname,
                            "matcolor": mcol,
                            "kolvo": kol,
                            "edizm": edizm,
                        }
                    else:
                        agg[key]["kolvo"] += kol

        materials = list(agg.values())
        materials.sort(
            key=lambda x: (
                _natural_sort_ru(x["matname"]),
                _natural_sort_ru(x["matart"]),
                _natural_sort_ru(x["matcolor"]),
            )
        )
        return materials
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def export_report_to_excel(orders, materials, filepath, year=2026):
    """Сохраняет 2-листовой отчёт в Excel (.xlsx): «Список заказов» и «Материалы»."""
    wb = openpyxl.Workbook()

    title_fill = PatternFill("solid", fgColor="0F172A")
    title_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    tot_fill = PatternFill("solid", fgColor="DBEAFE")
    tot_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- Лист 1: Список заказов ---
    ws1 = wb.active
    ws1.title = "Список заказов"
    ws1.merge_cells("A1:F1")
    c_t1 = ws1.cell(
        row=1, column=1,
        value=f"Заказы с «пер» / «зам», отгруженные в {year} г. | Всего: {len(orders)} | Сформировано: {datetime.now().strftime('%d.%m.%Y %H:%M')}",
    )
    c_t1.fill, c_t1.font = title_fill, title_font
    c_t1.alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[1].height = 24

    headers1 = [
        ("№", 6, "center"),
        ("Заказ", 24, "left"),
        ("Метка", 10, "center"),
        ("Дата", 14, "center"),
        ("Дата отгрузки", 15, "center"),
        ("Примечание", 36, "left"),
    ]
    for ci, (h_txt, w, _al) in enumerate(headers1, start=1):
        c = ws1.cell(row=2, column=ci, value=h_txt)
        c.fill, c.font, c.border = hdr_fill, hdr_font, border
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws1.column_dimensions[get_column_letter(ci)].width = w
    ws1.row_dimensions[2].height = 24

    for idx, o in enumerate(orders, start=1):
        rn = 2 + idx
        vals = [
            idx,
            o["zaknum"],
            o.get("matched_tags", ""),
            format_date_obj(o.get("date_zay")),
            format_date_obj(o.get("date_ship")),
            o.get("prim", ""),
        ]
        for ci, val in enumerate(vals, start=1):
            c = ws1.cell(row=rn, column=ci, value=val)
            c.font, c.border = body_font, border
            c.alignment = Alignment(horizontal=headers1[ci - 1][2], vertical="center")
            if idx % 2 == 0:
                c.fill = zebra_fill

    tot_r1 = 3 + len(orders)
    ws1.cell(row=tot_r1, column=2, value=f"ИТОГО заказов: {len(orders)}")
    for ci in range(1, len(headers1) + 1):
        c = ws1.cell(row=tot_r1, column=ci)
        c.fill, c.font, c.border = tot_fill, tot_font, border
    ws1.freeze_panes = "A3"
    if orders:
        ws1.auto_filter.ref = f"A2:F{2 + len(orders)}"

    # --- Лист 2: Материалы ---
    ws2 = wb.create_sheet(title="Материалы")
    ws2.merge_cells("A1:F1")
    c_t2 = ws2.cell(
        row=1, column=1,
        value=f"Сводный список материалов (BASE3) по заказам «пер» / «зам» за {year} г. | Позиций: {len(materials)}",
    )
    c_t2.fill, c_t2.font = title_fill, title_font
    c_t2.alignment = Alignment(horizontal="left", vertical="center")
    ws2.row_dimensions[1].height = 24

    headers2 = [
        ("Артикул", 20, "left"),
        ("Артикул (NOM.тип1)", 22, "left"),
        ("Наименование", 48, "left"),
        ("Цвет", 22, "left"),
        ("Количество", 14, "right"),
        ("Ед. изм.", 10, "center"),
    ]
    for ci, (h_txt, w, _al) in enumerate(headers2, start=1):
        c = ws2.cell(row=2, column=ci, value=h_txt)
        c.fill, c.font, c.border = hdr_fill, hdr_font, border
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws2.column_dimensions[get_column_letter(ci)].width = w
    ws2.row_dimensions[2].height = 24

    for idx, m in enumerate(materials, start=1):
        rn = 2 + idx
        vals = [
            m["matart"],
            m.get("tip1", ""),
            m["matname"],
            m["matcolor"],
            round(float(m["kolvo"]), 3),
            m["edizm"],
        ]
        for ci, val in enumerate(vals, start=1):
            c = ws2.cell(row=rn, column=ci, value=val)
            c.font, c.border = body_font, border
            c.alignment = Alignment(horizontal=headers2[ci - 1][2], vertical="center")
            if ci == 5:
                c.number_format = "#,##0.###"
            if idx % 2 == 0:
                c.fill = zebra_fill

    tot_r2 = 3 + len(materials)
    ws2.cell(row=tot_r2, column=3, value=f"ИТОГО позиций: {len(materials)}")
    if materials:
        c_sum = ws2.cell(row=tot_r2, column=5, value=f"=SUM(E3:E{2 + len(materials)})")
        c_sum.number_format = "#,##0.###"
        c_sum.alignment = Alignment(horizontal="right", vertical="center")
    for ci in range(1, len(headers2) + 1):
        c = ws2.cell(row=tot_r2, column=ci)
        c.fill, c.font, c.border = tot_fill, tot_font, border
    ws2.freeze_panes = "A3"
    if materials:
        ws2.auto_filter.ref = f"A2:F{2 + len(materials)}"

    out_path = Path(filepath)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))
    return out_path


def main():
    parser = argparse.ArgumentParser(
        description="Выгрузка в Excel заказов с «пер»/«зам» (отгруженных в 2026 г.) и их материалов из BASE3."
    )
    parser.add_argument("--year", type=int, default=2026, help="Год отгрузки (по умолчанию 2026)")
    parser.add_argument(
        "--match-all", action="store_true",
        help="Требовать наличие ОБОИХ слов («пер» И «зам») в одном заказе (по умолчанию ИЛИ).",
    )
    parser.add_argument("--out", default="", help="Путь к выходному файлу .xlsx")
    args = parser.parse_args()

    print(f"Поиск заказов за {args.year} год с {'«пер» И «зам»' if args.match_all else '«пер» или «зам»'}...")
    orders = fetch_shipped_orders_per_zam(year=args.year, match_all=args.match_all)
    print(f"Найдено заказов: {len(orders)}")

    zaknums = [o["zaknum"] for o in orders]
    materials = fetch_materials_for_orders(zaknums)
    print(f"Собрано позиций материалов (BASE3): {len(materials)}")

    if args.out:
        out_file = args.out
    else:
        ts = datetime.now().strftime("%Y%m%d_%H%M")
        out_file = f"Материалы_пер_зам_{args.year}_{ts}.xlsx"

    saved = export_report_to_excel(orders, materials, out_file, year=args.year)
    print(f"Готово! Файл сохранён: {saved.resolve()}")


if __name__ == "__main__":
    main()
