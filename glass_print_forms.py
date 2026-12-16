# -*- coding: utf-8 -*-
"""
Модуль 18: glass_print_forms.py (Версия 6.8 — поддержка Заявка № из LIST1)
Векторные печатные формы A4 для ч/б лазерного принтера (раздел «Задания в цех»):
  1. Дистанция (книжная A4: все СП раскроя ПВХ, чистый ч/б без подложек,
     SHPROSS -> Ш, солар->S, энерго->i, L/H 9.5pt Bold, столбец Арфа, сортировка)
  2. Наклейки на СП (1 столбец × 12 шт/А4, высота 23.5 мм, Заказ и L/H +30%,
     чистый ч/б, арфа печатается для всех СП, где она есть)
  3. Карты раскроя стекла (книжная A4: отходы штриховкой на чисто-белом фоне,
     адаптивная печать на всех стеклах, (С) для среднего стекла + таблица заготовок)
  4. print_a4_pdf: рендер в 1-битный монохром (mode="1", ~288 DPI) — полностью
     исключает серую подложку на белом фоне на любых ч/б лазерных принтерах.
"""

import json
import os
import re
import subprocess
import sys
from collections import defaultdict
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas as pdf_canvas

from config_db import (
    SRC_DB,
    clean_str,
    connect_db,
    format_date_obj,
    is_non_zero_flag,
    parse_db_date,
)

# ==============================================================================
# РЕГИСТРАЦИЯ КИРИЛЛИЧЕСКИХ ШРИФТОВ (Windows + Debian 12 Linux)
# ==============================================================================
_FONTS_REGISTERED = False
FONT_REG = "ERPGlassReg"
FONT_BOLD = "ERPGlassBold"
FONT_ITAL = "ERPGlassItal"


def ensure_pdf_fonts() -> None:
    global _FONTS_REGISTERED
    if _FONTS_REGISTERED:
        return

    candidates = [
        (r"C:\Windows\Fonts\arial.ttf",   r"C:\Windows\Fonts\arialbd.ttf",  r"C:\Windows\Fonts\ariali.ttf"),
        (r"C:\Windows\Fonts\calibri.ttf", r"C:\Windows\Fonts\calibrib.ttf", r"C:\Windows\Fonts\calibrii.ttf"),
        (
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
        ),
        (
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf",
        ),
    ]

    for reg_p, bold_p, ital_p in candidates:
        if os.path.exists(reg_p):
            pdfmetrics.registerFont(TTFont(FONT_REG, reg_p))
            pdfmetrics.registerFont(TTFont(FONT_BOLD, bold_p if os.path.exists(bold_p) else reg_p))
            pdfmetrics.registerFont(TTFont(FONT_ITAL, ital_p if os.path.exists(ital_p) else reg_p))
            _FONTS_REGISTERED = True
            return

    raise RuntimeError("Не найден кириллический TTF-шрифт (Arial / DejaVuSans / LiberationSans).")


def _round_math(val: Any) -> int:
    """Строгое математическое округление (ROUND_HALF_UP), идентичное glass_db.py."""
    return int(Decimal(str(val)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def _fit_text(text: Any, font_name: str, font_size: float, max_w: float) -> str:
    t = str(text or "").strip()
    if not t:
        return ""
    if pdfmetrics.stringWidth(t, font_name, font_size) <= max_w:
        return t
    ell = "…"
    while len(t) > 1 and pdfmetrics.stringWidth(t + ell, font_name, font_size) > max_w:
        t = t[:-1]
    return t + ell


def _fit_font_size(text: str, font_name: str, max_w: float, max_fs: float, min_fs: float) -> float:
    w_at_max = pdfmetrics.stringWidth(text, font_name, max_fs)
    if w_at_max <= 0 or w_at_max <= max_w:
        return max_fs
    return max(min_fs, min(max_fs, max_fs * (max_w / w_at_max)))


def _fmt_dim(val: Any, force_decimal: bool = False) -> str:
    if val is None:
        return ""
    try:
        f = float(val)
    except (ValueError, TypeError):
        return clean_str(val)
    if force_decimal:
        return f"{f:.1f}"
    if abs(f - round(f)) < 1e-4:
        return str(int(round(f)))
    return f"{f:.1f}"


def is_sandwich_spname(spname: str) -> bool:
    low = clean_str(spname).lower()
    return any(kw in low for kw in ("сендв", "сэндв", "сэнд.", "сенд."))


def _is_non_cut_spname(spname: str) -> bool:
    """Возвращает True для формул, которые не кроятся (нет арфы): -z- и факт."""
    low = clean_str(spname).lower()
    return (not low) or low.endswith("-z-") or ("факт" in low)


def _norm_sp_key(spname: Any) -> str:
    return re.sub(r"\s+", " ", clean_str(spname)).strip().lower()


def abbreviate_sp_formula(spname: str) -> str:
    s = clean_str(spname)
    if not s:
        return ""
    s = re.sub(r"\s*солар", "S", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*сол\.+(?=\s*[-)\s]|$)", "S", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*сол\.(?=[А-Яа-яЁёA-Za-z])", "S ", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*сол(?=\s*[-)\s]|$)", "S", s, flags=re.IGNORECASE)
    s = re.sub(r"\s*энерго", "i", s, flags=re.IGNORECASE)
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"\(\s+", "(", s)
    s = re.sub(r"\s+\)", ")", s)
    return s.strip()


def format_konnum(kon_raw: Any, rama_raw: Any = "") -> str:
    s = clean_str(kon_raw)
    if not s:
        return ""
    s = re.sub(r"^(?:конструкци[яийею]|констр\.?)\s*№?\s*", "", s, flags=re.IGNORECASE).strip()
    m_k = re.match(r"^[KК]\s*(.+)$", s, flags=re.IGNORECASE)
    core = m_k.group(1).strip() if m_k else s
    rm = clean_str(rama_raw)
    if rm and rm != "0" and "." not in core and core.isdigit():
        core = f"{core}.{rm}"
    return f"К{core}" if core else ""


def _normalize_kon_key(kon_val: Any) -> str:
    s = clean_str(kon_val)
    s = re.sub(r"^(?:конструкци[яийею]|констр\.?)\s*№?\s*", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"^[KК]\s*", "", s, flags=re.IGNORECASE).strip()
    return s.upper()


def _natural_key(text: Any) -> list[Any]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", str(text or ""))]


def _harp_sort_key(harp_label: Any) -> tuple[int, int, int]:
    m = re.search(r"[АA]\s*(\d+)\s*[-–]\s*(\d+)", str(harp_label or ""))
    if m:
        return (0, int(m.group(1)), int(m.group(2)))
    return (1, 9999, 9999)


def _format_harp_labels(labels: list[str]) -> str:
    """Компактное форматирование адресов арф: А1-05 | А1-05,06 | А1-05..08 | А1-59..А2-01."""
    uniq: list[str] = []
    for x in labels:
        s = clean_str(x)
        if s and s not in uniq:
            uniq.append(s)
    if not uniq:
        return ""
    if len(uniq) == 1:
        return uniq[0]
    first, last = uniq[0], uniq[-1]
    m1 = re.match(r"^([АA]\d+)-(\d+)$", first)
    m2 = re.match(r"^([АA]\d+)-(\d+)$", last)
    if len(uniq) == 2:
        if m1 and m2 and m1.group(1) == m2.group(1):
            return f"{m1.group(1)}-{m1.group(2)},{m2.group(2)}"
        return f"{first},{last}"
    if m1 and m2 and m1.group(1) == m2.group(1):
        return f"{m1.group(1)}-{m1.group(2)}..{m2.group(2)}"
    return f"{first}..{last}"


def _sort_packets(packets: list[dict[str, Any]], sort_by: str = "order") -> list[dict[str, Any]]:
    if sort_by == "harp":
        return sorted(
            packets,
            key=lambda p: (
                _harp_sort_key(p.get("harp", "")),
                _natural_key(p.get("zaknum", "")),
                _natural_key(p.get("konnum", "")),
                p.get("spname", ""),
            ),
        )
    return sorted(
        packets,
        key=lambda p: (
            _natural_key(p.get("zaknum", "")),
            _natural_key(p.get("konnum", "")),
            p.get("spname", ""),
        ),
    )


# ==============================================================================
# СЛОЙ ДАННЫХ (CCALC: RASKROI, BASE6, LIST11, GLASS_RASKROI_ITEMS/SHEETS)
# ==============================================================================
def _resolve_table(cur: Any, db_name: str, target: str) -> str | None:
    cur.execute(
        """
        SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES
        WHERE TABLE_SCHEMA = %s AND LOWER(TABLE_NAME) = LOWER(%s)
        LIMIT 1
        """,
        (db_name, target),
    )
    row = cur.fetchone()
    return str(row[0]) if row else None


def _get_columns(cur: Any, table_name: str) -> dict[str, str]:
    cur.execute(f"SHOW COLUMNS FROM `{table_name}`")
    return {str(r[0]).lower(): str(r[0]) for r in cur.fetchall()}


def _resolve_exact_col(cols_map: dict[str, str], candidates: tuple[str, ...]) -> str | None:
    for c in candidates:
        if c.lower() in cols_map:
            return cols_map[c.lower()]
    return None


def _get_list11_meta(cur: Any, zaknums: list[str]) -> dict[str, tuple[str, str]]:
    clean_z = sorted({clean_str(z) for z in zaknums if clean_str(z)})
    if not clean_z:
        return {}
    tbl = _resolve_table(cur, SRC_DB, "LIST11")
    if not tbl:
        return {}
    cols = _get_columns(cur, tbl)
    zak_col = _resolve_exact_col(cols, ("Заказчи", "Заказчик", "ZAKNUM", "Заказ"))
    ship_col = _resolve_exact_col(cols, ("Дата отгрузки", "дата отгрузки", "Отгрузка"))
    mach_col = _resolve_exact_col(cols, ("Отливы", "МАШИНА", "Машина"))
    if not zak_col:
        return {}

    sel_ship = f"`{ship_col}`" if ship_col else "NULL"
    sel_mach = f"`{mach_col}`" if mach_col else "NULL"
    ph = ", ".join(["%s"] * len(clean_z))
    cur.execute(
        f"SELECT `{zak_col}`, {sel_ship}, {sel_mach} FROM `{tbl}` WHERE TRIM(`{zak_col}`) IN ({ph})",
        tuple(clean_z),
    )
    meta: dict[str, tuple[str, str]] = {}
    for raw_z, raw_s, raw_m in cur.fetchall():
        zk = clean_str(raw_z).upper()
        if not zk:
            continue
        d_ship = parse_db_date(raw_s)
        s_str = format_date_obj(d_ship) if d_ship else clean_str(raw_s)
        m_str = clean_str(raw_m)
        if m_str.endswith(".0"):
            try:
                if float(m_str).is_integer():
                    m_str = str(int(float(m_str)))
            except ValueError:
                pass
        if zk not in meta:
            meta[zk] = (s_str, m_str)
        else:
            prev_s, prev_m = meta[zk]
            meta[zk] = (s_str or prev_s, m_str if (m_str and m_str != "0") else prev_m)
    return meta


class _HarpLookup:
    """
    Надежный индекс адресов арф по сохраненному раскрою стекла:
      - Читает GLASS_RASKROI_ITEMS (а если пусто — резервно из GLASS_RASKROI_SHEETS.placements_json);
      - Если raskroi_num не передан, находит сохраненные арфы по ZAKNUM IN (...);
      - Группирует стекла по igu_uid и выдает адреса строго по количеству (FIFO без дублей);
      - Использует нормализацию пробелов SPNAME, ROUND_HALF_UP и допуск ±1 мм.
    """

    def __init__(self, cur: Any, raskroi_num: str, zaknums: list[str]) -> None:
        self.igu_labels: dict[int, list[str]] = {}
        self.by_kon: dict[tuple[str, str, str, int, int], list[int]] = defaultdict(list)
        self.by_size: dict[tuple[str, str, int, int], list[int]] = defaultdict(list)
        self.by_zak_size: dict[tuple[str, int, int], list[int]] = defaultdict(list)
        self.consumed: set[int] = set()
        self._load(cur, raskroi_num, zaknums)

    def _add_record(
        self,
        rec_id: int,
        zak: str,
        kon: str,
        rama: str,
        sp: str,
        wm: int,
        hm: int,
        lbl: str,
    ) -> None:
        lbl_s = clean_str(lbl)
        if not lbl_s or lbl_s == "Сэндв.":
            return
        if rec_id not in self.igu_labels:
            self.igu_labels[rec_id] = [lbl_s]
            z_u = clean_str(zak).upper()
            sp_n = _norm_sp_key(sp)
            k1 = _normalize_kon_key(format_konnum(kon, rama))
            k2 = _normalize_kon_key(kon)
            for kn in {k1, k2}:
                if kn:
                    self.by_kon[(z_u, kn, sp_n, wm, hm)].append(rec_id)
            self.by_size[(z_u, sp_n, wm, hm)].append(rec_id)
            self.by_zak_size[(z_u, wm, hm)].append(rec_id)
        else:
            if lbl_s not in self.igu_labels[rec_id]:
                self.igu_labels[rec_id].append(lbl_s)

    def _load(self, cur: Any, raskroi_num: str, zaknums: list[str]) -> None:
        rnum = clean_str(raskroi_num)
        raw_items: list[tuple[int, str, str, str, str, int, int, str]] = []

        # 1. Основной источник: GLASS_RASKROI_ITEMS
        items_tbl = _resolve_table(cur, SRC_DB, "GLASS_RASKROI_ITEMS")
        if items_tbl:
            if rnum:
                cur.execute(
                    f"""
                    SELECT igu_uid, zaknum, konnum, rama_id, spname, w_mm, h_mm, harp_label
                    FROM `{items_tbl}`
                    WHERE TRIM(CAST(raskroi_num AS CHAR)) = %s
                      AND is_sandwich = 0 AND harp_label <> ''
                    ORDER BY harp_no ASC, harp_slot ASC, igu_uid ASC, id ASC
                    """,
                    (rnum,),
                )
                raw_items = cur.fetchall()
            elif zaknums:
                clean_z = sorted({clean_str(z) for z in zaknums if clean_str(z)})
                if clean_z:
                    ph = ", ".join(["%s"] * len(clean_z))
                    cur.execute(
                        f"""
                        SELECT i.igu_uid, i.zaknum, i.konnum, i.rama_id, i.spname,
                               i.w_mm, i.h_mm, i.harp_label
                        FROM `{items_tbl}` i
                        INNER JOIN (
                            SELECT zaknum, MAX(CAST(raskroi_num AS UNSIGNED)) AS max_rnum
                            FROM `{items_tbl}`
                            WHERE zaknum IN ({ph}) AND is_sandwich = 0 AND harp_label <> ''
                            GROUP BY zaknum
                        ) latest
                          ON latest.zaknum = i.zaknum
                         AND CAST(i.raskroi_num AS UNSIGNED) = latest.max_rnum
                        WHERE i.is_sandwich = 0 AND i.harp_label <> ''
                        ORDER BY i.harp_no ASC, i.harp_slot ASC, i.igu_uid ASC, i.id ASC
                        """,
                        tuple(clean_z),
                    )
                    raw_items = cur.fetchall()

        # 2. Резервный источник: GLASS_RASKROI_SHEETS.placements_json (если ITEMS оказался пуст)
        if not raw_items and rnum:
            sh_tbl = _resolve_table(cur, SRC_DB, "GLASS_RASKROI_SHEETS")
            if sh_tbl:
                cur.execute(
                    f"SELECT placements_json FROM `{sh_tbl}` WHERE TRIM(CAST(raskroi_num AS CHAR)) = %s",
                    (rnum,),
                )
                tmp_list = []
                for (pl_j,) in cur.fetchall():
                    for d in json.loads(pl_j or "[]"):
                        if d.get("is_sandwich"):
                            continue
                        lbl = clean_str(d.get("harp_label"))
                        if not lbl:
                            continue
                        tmp_list.append((
                            int(d.get("harp_no", 0)),
                            int(d.get("harp_slot", 0)),
                            int(d.get("igu_uid", 0)),
                            clean_str(d.get("zaknum")),
                            clean_str(d.get("konnum")),
                            clean_str(d.get("rama_id")),
                            clean_str(d.get("spname")),
                            int(d.get("w_orig", d.get("w", 0))),
                            int(d.get("h_orig", d.get("h", 0))),
                            lbl,
                        ))
                tmp_list.sort(key=lambda t: (t[0], t[1], t[2]))
                raw_items = [(t[2], t[3], t[4], t[5], t[6], t[7], t[8], t[9]) for t in tmp_list]

        synth_id = 10_000_000
        seen_no_igu: dict[tuple[str, str, str, int, int, str], int] = {}
        for igu_uid, zak, kon, rama, sp, wm, hm, lbl in raw_items:
            uid_i = int(igu_uid or 0)
            if uid_i > 0:
                rec_id = uid_i
            else:
                sk = (clean_str(zak).upper(), _normalize_kon_key(kon), _norm_sp_key(sp), int(wm), int(hm), clean_str(lbl))
                if sk not in seen_no_igu:
                    synth_id += 1
                    seen_no_igu[sk] = synth_id
                rec_id = seen_no_igu[sk]
            self._add_record(rec_id, zak, kon, rama, sp, int(wm), int(hm), lbl)

    def _take_from(self, candidates: list[int] | None, need: int) -> list[int]:
        if not candidates or need <= 0:
            return []
        picked: list[int] = []
        for rid in candidates:
            if rid not in self.consumed:
                self.consumed.add(rid)
                picked.append(rid)
                if len(picked) >= need:
                    break
        return picked

    def pop_for_packet(
        self,
        zak: str,
        kon_disp: str,
        kon_raw: str,
        sp: str,
        raw_l: float,
        raw_h: float,
        kolvo: int,
    ) -> list[list[str]]:
        """
        Возвращает список групп адресов арф по каждому СП из этой строки BASE6:
        например [['А1-05'], ['А1-06']] для kolvo=2 (или [] для -z- / факт).
        """
        if _is_non_cut_spname(sp) or not self.igu_labels:
            return []

        z_u = clean_str(zak).upper()
        sp_n = _norm_sp_key(sp)
        wi, hi = _round_math(raw_l), _round_math(raw_h)
        kns = list(dict.fromkeys(k for k in (_normalize_kon_key(kon_disp), _normalize_kon_key(kon_raw)) if k))

        picked_ids: list[int] = []

        # Уровень 1: точное совпадение (ZAK, KON, SPNAME, W, H) и допуск ±1 мм
        for dw in (0, -1, 1):
            for dh in (0, -1, 1):
                for kn in kns:
                    if len(picked_ids) >= kolvo:
                        break
                    picked_ids.extend(self._take_from(self.by_kon.get((z_u, kn, sp_n, wi + dw, hi + dh)), kolvo - len(picked_ids)))
                if len(picked_ids) >= kolvo:
                    break
            if len(picked_ids) >= kolvo:
                break

        # Уровень 2: совпадение по (ZAK, SPNAME, W, H) без привязки к формату KON + допуск ±1 мм
        if len(picked_ids) < kolvo:
            for dw in (0, -1, 1):
                for dh in (0, -1, 1):
                    if len(picked_ids) >= kolvo:
                        break
                    picked_ids.extend(self._take_from(self.by_size.get((z_u, sp_n, wi + dw, hi + dh)), kolvo - len(picked_ids)))
                if len(picked_ids) >= kolvo:
                    break

        # Уровень 3: резерв по (ZAK, W, H) для неисключённых СП (если SPNAME редактировался после сохранения)
        if len(picked_ids) < kolvo:
            for dw in (0, -1, 1):
                for dh in (0, -1, 1):
                    if len(picked_ids) >= kolvo:
                        break
                    picked_ids.extend(self._take_from(self.by_zak_size.get((z_u, wi + dw, hi + dh)), kolvo - len(picked_ids)))
                if len(picked_ids) >= kolvo:
                    break

        return [self.igu_labels[rid] for rid in picked_ids]


def fetch_all_sp_packets(
    raskroi_num: str | int | None = None,
    zaknums: list[str] | None = None,
) -> tuple[list[dict[str, Any]], list[str]]:
    """Загружает ВСЕ СП из BASE6 по раскрою ПВХ без ограничений (без сэндвича). SHPROSS -> 'Ш'."""
    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        rnum_str = clean_str(raskroi_num)
        z_list = [clean_str(z) for z in (zaknums or []) if clean_str(z)]
        if not z_list and rnum_str:
            rtbl = _resolve_table(cur, SRC_DB, "RASKROI")
            if rtbl:
                rcols = _get_columns(cur, rtbl)
                r_col = rcols.get("raskroi_num") or rcols.get("raskroy_num") or rcols.get("num")
                z_col = rcols.get("zaknum") or rcols.get("zakaz") or rcols.get("order_num")
                if r_col and z_col:
                    cur.execute(
                        f"SELECT DISTINCT `{z_col}` FROM `{rtbl}` WHERE `{r_col}` = %s ORDER BY `{z_col}`",
                        (rnum_str,),
                    )
                    z_list = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]

        if not z_list and rnum_str:
            l1_tbl = _resolve_table(cur, SRC_DB, "LIST1")
            if l1_tbl:
                l1_cols = _get_columns(cur, l1_tbl)
                lz_col = l1_cols.get("заказчи") or l1_cols.get("заказчик") or l1_cols.get("zaknum")
                lzay_col = l1_cols.get("заявка")
                if lz_col and lzay_col:
                    cur.execute(
                        f"SELECT DISTINCT `{lz_col}` FROM `{l1_tbl}` "
                        f"WHERE TRIM(CAST(`{lzay_col}` AS CHAR)) = %s ORDER BY `{lz_col}`",
                        (rnum_str,),
                    )
                    z_list = [clean_str(r[0]) for r in cur.fetchall() if clean_str(r[0])]

        if not z_list:
            return [], []

        b6_tbl = _resolve_table(cur, SRC_DB, "base6")
        if not b6_tbl:
            raise RuntimeError("Таблица BASE6 не найдена в базе CCALC.")
        cols = _get_columns(cur, b6_tbl)

        z_col = cols.get("zaknum") or cols.get("zakaz")
        k_col = cols.get("konnum") or cols.get("konid") or cols.get("konname") or cols.get("izd")
        rm_col = cols.get("ramaid")
        sp_col = cols.get("spname")
        l_col = cols.get("l")
        h_col = cols.get("h")
        q_col = cols.get("kolvo")
        c_col = cols.get("colorname") or cols.get("color")
        sh_col = cols.get("shpross") or cols.get("shpros")

        if not all((z_col, sp_col, l_col, h_col)):
            raise RuntimeError(f"В `{b6_tbl}` отсутствуют обязательные колонки ZAKNUM/SPNAME/L/H.")

        k_expr = f"`{k_col}`" if k_col else "''"
        rm_expr = f"`{rm_col}`" if rm_col else "''"
        q_expr = f"COALESCE(`{q_col}`, 1)" if q_col else "1"
        c_expr = f"`{c_col}`" if c_col else "''"
        sh_expr = f"`{sh_col}`" if sh_col else "0"

        ph = ", ".join(["%s"] * len(z_list))
        cur.execute(
            f"""
            SELECT `{z_col}`, {k_expr}, {rm_expr}, `{sp_col}`, `{l_col}`, `{h_col}`, {q_expr}, {c_expr}, {sh_expr}
            FROM `{b6_tbl}`
            WHERE `{z_col}` IN ({ph})
            ORDER BY `{z_col}`, {k_expr}, {rm_expr}, `{sp_col}`
            """,
            tuple(z_list),
        )
        raw_rows = cur.fetchall()

        list11_meta = _get_list11_meta(cur, z_list)
        harp_lookup = _HarpLookup(cur, rnum_str, z_list)

        packets: list[dict[str, Any]] = []
        for row in raw_rows:
            zak = clean_str(row[0])
            kon_raw = clean_str(row[1])
            rama_raw = clean_str(row[2])
            sp = clean_str(row[3])
            raw_l = float(row[4]) if row[4] is not None else 0.0
            raw_h = float(row[5]) if row[5] is not None else 0.0
            kolvo = _round_math(row[6]) if row[6] is not None else 1
            color_s = clean_str(row[7])
            shpross_val = row[8]

            if not sp or is_sandwich_spname(sp):
                continue
            if kolvo <= 0 or raw_l <= 0 or raw_h <= 0:
                continue

            kon_disp = format_konnum(kon_raw, rama_raw)
            has_sh = is_non_zero_flag(shpross_val)
            ship_date_str, machine_str = list11_meta.get(zak.upper(), ("", ""))

            igu_harp_groups = harp_lookup.pop_for_packet(zak, kon_disp, kon_raw, sp, raw_l, raw_h, kolvo)
            flat_harps = [lbl for grp in igu_harp_groups for lbl in grp]
            per_unit_harps = [_format_harp_labels(grp) for grp in igu_harp_groups]

            packets.append({
                "zaknum": zak,
                "konnum": kon_disp or kon_raw,
                "kon_raw": kon_raw,
                "kolvo": kolvo,
                "spname": sp,
                "formula_short": abbreviate_sp_formula(sp),
                "raw_l": raw_l,
                "raw_h": raw_h,
                "l_disp": _fmt_dim(raw_l, force_decimal=False),
                "h_disp": _fmt_dim(raw_h, force_decimal=False),
                "l_dec": _fmt_dim(raw_l, force_decimal=True),
                "h_dec": _fmt_dim(raw_h, force_decimal=True),
                "ship_date": ship_date_str,
                "machine": machine_str,
                "shpros": "Ш" if has_sh else "",
                "color": color_s,
                "harp": _format_harp_labels(flat_harps),
                "harps_per_unit": per_unit_harps,
            })

        return packets, z_list
    finally:
        cur.close()
        conn.close()


def fetch_saved_glass_sheets(raskroi_num: str | int) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
    rnum = clean_str(raskroi_num)
    if not rnum:
        return None, []
    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        if not _resolve_table(cur, SRC_DB, "GLASS_RASKROI_SHEETS"):
            return None, []

        job_info: dict[str, Any] | None = None
        if _resolve_table(cur, SRC_DB, "GLASS_RASKROI_JOBS"):
            cur.execute(
                """
                SELECT saved_at, igu_count, igu_area_m2, total_pieces, total_sheets,
                       waste_clean_pct, waste_with_rem_pct, used_harp_slots
                FROM GLASS_RASKROI_JOBS
                WHERE raskroi_num = %s
                """,
                (rnum,),
            )
            jr = cur.fetchone()
            if jr:
                job_info = {
                    "raskroi_num": rnum,
                    "saved_at": jr[0].strftime("%d.%m.%Y %H:%M") if jr[0] else "",
                    "igu_count": int(jr[1] or 0),
                    "igu_area_m2": float(jr[2] or 0.0),
                    "total_pieces": int(jr[3] or 0),
                    "total_sheets": int(jr[4] or 0),
                    "waste_clean_pct": float(jr[5] or 0.0),
                    "waste_with_rem_pct": float(jr[6] or 0.0),
                    "used_harp_slots": int(jr[7] or 0),
                }

        cur.execute(
            """
            SELECT batch_code, base_code, method_name, sheet_idx,
                   sheet_w, sheet_h, trim_mm, pieces_count,
                   waste_clean_pct, waste_with_rem_pct,
                   placements_json, cuts_json, remnants_json
            FROM GLASS_RASKROI_SHEETS
            WHERE raskroi_num = %s
            ORDER BY batch_code ASC, sheet_idx ASC
            """,
            (rnum,),
        )
        sheets: list[dict[str, Any]] = []
        for r in cur.fetchall():
            sheets.append({
                "batch_code": str(r[0]),
                "base_code": str(r[1]),
                "method_name": str(r[2]),
                "sheet_idx": int(r[3]),
                "sheet_w": int(r[4]),
                "sheet_h": int(r[5]),
                "trim_mm": int(r[6]),
                "pieces_count": int(r[7]),
                "waste_clean_pct": float(r[8]),
                "waste_with_rem_pct": float(r[9]),
                "placements": json.loads(r[10] or "[]"),
                "cuts": json.loads(r[11] or "[]"),
                "remnants": json.loads(r[12] or "[]"),
            })
        return job_info, sheets
    finally:
        cur.close()
        conn.close()


def fetch_saved_glass_materials_for_raskroi(raskroi_num: str | int) -> list[str]:
    rnum = clean_str(raskroi_num)
    if not rnum:
        return []
    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        if not _resolve_table(cur, SRC_DB, "GLASS_RASKROI_SHEETS"):
            return []
        cur.execute(
            "SELECT DISTINCT batch_code FROM GLASS_RASKROI_SHEETS WHERE raskroi_num = %s ORDER BY batch_code ASC",
            (rnum,),
        )
        return [str(r[0]) for r in cur.fetchall() if r[0]]
    finally:
        cur.close()
        conn.close()


# ==============================================================================
# ФОРМА 2: «ДИСТАНЦИЯ» (Книжная A4, чистый ч/б без серых заливок)
# ==============================================================================
def generate_distance_pdf(
    output_pdf: str | Path,
    raskroi_num: str | int | None = None,
    zaknums: list[str] | None = None,
    sort_by: str = "order",
) -> tuple[int, int, int, float]:
    ensure_pdf_fonts()
    packets, z_list = fetch_all_sp_packets(raskroi_num=raskroi_num, zaknums=zaknums)
    if not packets:
        raise ValueError("Нет стеклопакетов для печати формы «Дистанция».")

    packets = _sort_packets(packets, sort_by=sort_by)

    page_w, page_h = A4  # 210 × 297 мм
    c = pdf_canvas.Canvas(str(output_pdf), pagesize=(page_w, page_h))

    margin_l, margin_r, margin_t, margin_b = 7 * mm, 7 * mm, 9 * mm, 9 * mm
    usable_w = page_w - margin_l - margin_r  # 196 мм

    cols = [
        ("Заказ",      29 * mm, "L", "zaknum",        FONT_BOLD, 10.0),
        ("К",          11 * mm, "C", "konnum",        FONT_REG,   8.0),
        ("колво",       9 * mm, "C", "kolvo",         FONT_BOLD,  8.0),
        ("Формула",    50 * mm, "L", "formula_short", FONT_BOLD,  9.0),
        ("L",          15 * mm, "R", "l_disp",        FONT_BOLD,  9.5),
        ("H",          15 * mm, "R", "h_disp",        FONT_BOLD,  9.5),
        ("Дата отгр.", 18 * mm, "C", "ship_date",     FONT_REG,   7.5),
        ("Шп.",         8 * mm, "C", "shpros",        FONT_BOLD,  8.5),
        ("Цвет",       22 * mm, "L", "color",         FONT_REG,   7.6),
        ("Арфа",       19 * mm, "C", "harp",          FONT_BOLD,  8.5),
    ]

    row_h = 6.4 * mm
    hdr_h = 7.5 * mm
    top_hdr_h = 10.5 * mm
    foot_h = 6.0 * mm
    rows_per_page = max(1, int((page_h - margin_t - margin_b - top_hdr_h - hdr_h - foot_h) // row_h))
    total_pages = (len(packets) + rows_per_page - 1) // rows_per_page

    today_str = datetime.now().strftime("%d.%m.%Y")
    tot_qty = sum(p["kolvo"] for p in packets)
    tot_area = sum(p["raw_l"] * p["raw_h"] * p["kolvo"] / 1_000_000.0 for p in packets)
    r_label = clean_str(raskroi_num) or "—"
    sort_lbl = "по Арфе" if sort_by == "harp" else "по заказу"

    for p_idx in range(total_pages):
        chunk = packets[p_idx * rows_per_page : (p_idx + 1) * rows_per_page]
        y_top = page_h - margin_t

        # Чистый белый фон листа (без серой подложки)
        c.setFillColor(colors.white)
        c.rect(0, 0, page_w, page_h, fill=1, stroke=0)

        c.setFillColor(colors.black)
        c.setStrokeColor(colors.black)
        c.setFont(FONT_BOLD, 11.0)
        c.drawString(margin_l, y_top - 4.8 * mm, f"РАСКРОЙ №  {r_label}")
        c.drawCentredString(page_w / 2.0, y_top - 4.8 * mm, f"Часть  {p_idx + 1} из {total_pages}  ({sort_lbl})")
        c.drawRightString(page_w - margin_r, y_top - 4.8 * mm, f"Дата :  {today_str}")

        y = y_top - top_hdr_h

        # Шапка таблицы: белый фон, четкая черная рамка и утолщенная нижняя граница
        c.setLineWidth(0.8)
        c.rect(margin_l, y - hdr_h, usable_w, hdr_h, fill=0, stroke=1)
        c.setLineWidth(1.2)
        c.line(margin_l, y - hdr_h, margin_l + usable_w, y - hdr_h)
        c.setLineWidth(0.6)
        c.setFont(FONT_BOLD, 8.0)
        x = margin_l
        for title, cw, _, _, _, _ in cols:
            c.line(x, y, x, y - hdr_h)
            c.drawCentredString(x + cw / 2.0, y - hdr_h / 2.0 - 2.6, title)
            x += cw
        y -= hdr_h

        # Строки таблицы: строго белый фон + четкие черные линии
        c.setLineWidth(0.45)
        for pkt in chunk:
            c.rect(margin_l, y - row_h, usable_w, row_h, fill=0, stroke=1)
            x = margin_l
            for _, cw, align, key, fnt, fsz in cols:
                c.line(x, y, x, y - row_h)
                raw_val = str(pkt.get(key, "") or "")
                eff_fsz = _fit_font_size(raw_val, fnt, cw - 1.6 * mm, fsz, 6.2) if key == "harp" else fsz
                c.setFont(fnt, eff_fsz)
                val = _fit_text(raw_val, fnt, eff_fsz, cw - 1.6 * mm)
                ty = y - row_h / 2.0 - (eff_fsz * 0.34)
                if align == "L":
                    c.drawString(x + 0.8 * mm, ty, val)
                elif align == "R":
                    c.drawRightString(x + cw - 0.8 * mm, ty, val)
                else:
                    c.drawCentredString(x + cw / 2.0, ty, val)
                x += cw
            y -= row_h

        c.setFont(FONT_REG, 8.0)
        c.drawString(
            margin_l,
            margin_b - 2 * mm,
            f"Заказов: {len(z_list)}  |  Всего СП: {tot_qty} шт. ({tot_area:.2f} м²)  |  Позиций: {len(packets)}",
        )
        c.drawRightString(page_w - margin_r, margin_b - 2 * mm, f"Стр. {p_idx + 1} / {total_pages}")
        c.showPage()

    c.save()
    return total_pages, len(packets), tot_qty, tot_area


# ==============================================================================
# ФОРМА 3: «НАКЛЕЙКИ НА СП» (1 столбец × 12 шт/А4, 23.5 мм, чистый ч/б)
# ==============================================================================
def generate_sp_labels_pdf(
    output_pdf: str | Path,
    raskroi_num: str | int | None = None,
    zaknums: list[str] | None = None,
    right_badge: str = "kolvo",
    expand_by_kolvo: bool = False,
    sort_by: str = "order",
    draw_cut_borders: bool = True,
) -> tuple[int, int]:
    ensure_pdf_fonts()
    packets, _ = fetch_all_sp_packets(raskroi_num=raskroi_num, zaknums=zaknums)
    if not packets:
        raise ValueError("Нет стеклопакетов для печати наклеек.")

    packets = _sort_packets(packets, sort_by=sort_by)

    labels: list[dict[str, Any]] = []
    for pkt in packets:
        per_unit = pkt.get("harps_per_unit") or []
        if expand_by_kolvo and pkt["kolvo"] > 1:
            for k_i in range(pkt["kolvo"]):
                h_single = per_unit[k_i] if k_i < len(per_unit) else (per_unit[0] if per_unit else "")
                item = dict(pkt)
                item["badge_kolvo"] = f"{k_i + 1}/{pkt['kolvo']}"
                item["harp_single"] = h_single
                labels.append(item)
        else:
            item = dict(pkt)
            item["badge_kolvo"] = str(pkt["kolvo"])
            item["harp_single"] = pkt["harp"]
            labels.append(item)

    if sort_by == "harp":
        labels.sort(
            key=lambda lb: (
                _harp_sort_key(lb.get("harp_single", "")),
                _natural_key(lb.get("zaknum", "")),
                _natural_key(lb.get("konnum", "")),
            )
        )

    page_w, page_h = A4  # 210 × 297 мм
    c = pdf_canvas.Canvas(str(output_pdf), pagesize=(page_w, page_h))

    per_page = 12
    cell_w = 104 * mm
    cell_h = 23.5 * mm                 # <= 24 мм (торец СП)
    margin_x = 6 * mm
    margin_y = (page_h - per_page * cell_h) / 2.0

    total_pages = (len(labels) + per_page - 1) // per_page

    f_zak = 15.0
    f_kon = 9.0
    f_sp = 7.4
    f_badge = 12.0
    f_dim = 11.5
    f_date = 7.6

    for p_idx in range(total_pages):
        chunk = labels[p_idx * per_page : (p_idx + 1) * per_page]

        # Чистый белый фон листа
        c.setFillColor(colors.white)
        c.rect(0, 0, page_w, page_h, fill=1, stroke=0)

        for row_i, lb in enumerate(chunk):
            x0 = margin_x
            y_top = page_h - margin_y - row_i * cell_h
            y0 = y_top - cell_h

            c.setFillColor(colors.black)
            c.setStrokeColor(colors.black)
            if draw_cut_borders:
                c.setLineWidth(0.3)
                c.setDash(2, 2)
                c.rect(x0, y0, cell_w, cell_h, fill=0, stroke=1)
                c.setDash()

            pad_x = 2.6 * mm

            # 1. Верх-лево: Номер заказа (+30%)
            c.setFont(FONT_BOLD, f_zak)
            c.drawString(
                x0 + pad_x,
                y_top - 5.5 * mm,
                _fit_text(lb["zaknum"], FONT_BOLD, f_zak, cell_w * 0.70),
            )

            # 2. Верх-право: Конструкция (К...)
            c.setFont(FONT_BOLD, f_kon)
            c.drawRightString(
                x0 + cell_w - pad_x,
                y_top - 4.8 * mm,
                _fit_text(lb["konnum"], FONT_BOLD, f_kon, cell_w * 0.24),
            )

            # 3. Центр-лево: Формула курсивом
            c.setFont(FONT_ITAL, f_sp)
            c.drawString(
                x0 + pad_x,
                y_top - 12.3 * mm,
                _fit_text(lb["spname"], FONT_ITAL, f_sp, cell_w * 0.76),
            )

            # 4. Центр-право: Крупное число
            if right_badge == "machine":
                badge_txt = lb["machine"] or lb["badge_kolvo"]
            elif right_badge == "harp":
                badge_txt = lb["harp_single"] or lb["badge_kolvo"]
            else:
                badge_txt = lb["badge_kolvo"]

            badge_fs = f_badge if len(badge_txt) <= 4 else _fit_font_size(badge_txt, FONT_BOLD, 20 * mm, f_kon, 6.8)
            c.setFont(FONT_BOLD, badge_fs)
            c.drawRightString(x0 + cell_w - pad_x, y_top - 13.0 * mm, badge_txt)

            # 5. Низ-лево: L и H (+30%, полужирные)
            c.setFont(FONT_BOLD, f_dim)
            c.drawString(
                x0 + pad_x,
                y0 + 2.4 * mm,
                _fit_text(f"{lb['l_dec']}   {lb['h_dec']}", FONT_BOLD, f_dim, cell_w * 0.56),
            )

            # 6. Низ-центр: Арфа (чисто-чёрный Bold, печатается везде, где есть!)
            if lb["harp_single"] and right_badge != "harp":
                h_txt = lb["harp_single"]
                h_fs = _fit_font_size(h_txt, FONT_BOLD, 19 * mm, 8.2, 6.4)
                c.setFont(FONT_BOLD, h_fs)
                c.drawCentredString(x0 + cell_w * 0.69, y0 + 2.5 * mm, h_txt)

            # 7. Низ-право: Дата отгрузки
            c.setFont(FONT_REG, f_date)
            c.drawRightString(x0 + cell_w - pad_x, y0 + 2.5 * mm, lb["ship_date"])

        c.showPage()

    c.save()
    return total_pages, len(labels)


# ==============================================================================
# ФОРМА 4: «РАСКРОЙ СТЕКЛА» (Книжная A4, чистый ч/б: штриховка отходов на белом)
# ==============================================================================
def _draw_hatched_waste(c: pdf_canvas.Canvas, x: float, y: float, w: float, h: float) -> None:
    """Чисто-белый фон + тонкие чёрные диагональные линии штриховки (без серой заливки!)."""
    c.saveState()
    c.setFillColor(colors.white)
    c.rect(x, y, w, h, fill=1, stroke=0)
    path = c.beginPath()
    path.rect(x, y, w, h)
    c.clipPath(path, stroke=0, fill=0)
    c.setStrokeColor(colors.black)
    c.setLineWidth(0.30)
    step = 3.2 * mm
    d = -h
    while d < w + h:
        c.line(x + d, y, x + d + h, y + h)
        d += step
    c.restoreState()


def generate_glass_cutting_pdf(
    output_pdf: str | Path,
    raskroi_num: str | int,
    material_filter: str | None = None,
) -> tuple[int, int]:
    ensure_pdf_fonts()
    rnum = clean_str(raskroi_num)
    _, sheets = fetch_saved_glass_sheets(rnum)
    if material_filter and material_filter != "Все материалы":
        sheets = [s for s in sheets if s["batch_code"] == material_filter]

    if not sheets:
        raise ValueError(
            f"Для Раскроя ПВХ № {rnum} нет сохраненных карт раскроя стекла.\n"
            "Сначала выполните и нажмите «💾 Сохранить раскрой» в разделе «Раскрой стекла»."
        )

    sheets_per_mat: dict[str, int] = defaultdict(int)
    for sh in sheets:
        sheets_per_mat[sh["batch_code"]] += 1

    page_w, page_h = A4  # 210 × 297 мм
    c = pdf_canvas.Canvas(str(output_pdf), pagesize=(page_w, page_h))

    margin_l, margin_r, margin_t, margin_b = 9 * mm, 9 * mm, 8 * mm, 8 * mm
    usable_w = page_w - margin_l - margin_r  # 192 мм
    total_panes = 0

    for sh in sheets:
        b_code = sh["batch_code"]
        sw, sh_h = sh["sheet_w"], sh["sheet_h"]
        placements = sh["placements"]
        cuts = sh["cuts"]
        remnants = sh["remnants"]
        total_panes += len(placements)

        # Чистый белый фон страницы
        c.setFillColor(colors.white)
        c.rect(0, 0, page_w, page_h, fill=1, stroke=0)

        y_top = page_h - margin_t
        c.setFillColor(colors.black)
        c.setStrokeColor(colors.black)
        c.setFont(FONT_BOLD, 9.5)
        c.drawString(margin_l, y_top - 4.2 * mm, f"Заявка №{rnum} [{b_code}]")
        c.setFont(FONT_BOLD, 13.0)
        c.drawCentredString(page_w / 2.0, y_top - 4.4 * mm, f"{sw}.0 x {sh_h}.0 x 1")
        c.setFont(FONT_BOLD, 11.5)
        c.drawRightString(page_w - margin_r, y_top - 4.4 * mm, f"{sh['sheet_idx']}/{sheets_per_mat[b_code]}")

        draw_max_w = usable_w
        draw_max_h = 135 * mm
        scale = min(draw_max_w / sw, draw_max_h / sh_h)
        dw = sw * scale
        dh = sh_h * scale
        ox = margin_l + (usable_w - dw) / 2.0
        oy_top = y_top - 6.8 * mm
        oy_bot = oy_top - dh

        min_x = min((p["x"] for p in placements), default=0)
        min_y = min((p["y"] for p in placements), default=0)

        def sx(x_mm: float) -> float:
            return ox + x_mm * scale

        def sy(y_from_top_mm: float) -> float:
            return oy_top - y_from_top_mm * scale

        # 1. Фон листа = тонкая черная штриховка отходов на чисто-белом фоне
        _draw_hatched_waste(c, ox, oy_bot, dw, dh)

        # 2. Деловые остатки: белый фон (закрывает штриховку) + черный пунктир
        for rm in remnants:
            rx_mm = max(0, rm["x"] - min_x)
            ry_mm = max(0, rm["y"] - min_y)
            rw_mm, rh_mm = rm["w"], rm["h"]
            rx = sx(rx_mm)
            ry_top = sy(ry_mm)
            rw_pt, rh_pt = rw_mm * scale, rh_mm * scale
            c.setFillColor(colors.white)
            c.setStrokeColor(colors.black)
            c.setLineWidth(0.75)
            c.setDash(4, 2)
            c.rect(rx, ry_top - rh_pt, rw_pt, rh_pt, fill=1, stroke=1)
            c.setDash()
            if rw_pt > 14 * mm and rh_pt > 7 * mm:
                c.setFillColor(colors.black)
                c.setFont(FONT_BOLD, 6.8)
                c.drawCentredString(rx + rw_pt / 2.0, ry_top - rh_pt / 2.0 + 1.5, "ОСТАТОК")
                c.drawCentredString(rx + rw_pt / 2.0, ry_top - rh_pt / 2.0 - 6.0, f"{rw_mm}×{rh_mm}")

        # 3. Заготовки (белый фон + черные рамки и шрифт + (С) для среднего стекла)
        table_rows: list[dict[str, Any]] = []
        for p_i, p in enumerate(placements, start=1):
            px_mm = p["x"] - min_x
            py_mm = p["y"] - min_y
            pw_mm, ph_mm = p["w"], p["h"]

            px = sx(px_mm)
            py_top = sy(py_mm)
            pw_pt = pw_mm * scale
            ph_pt = ph_mm * scale
            py_bot = py_top - ph_pt

            c.setFillColor(colors.white)
            c.setStrokeColor(colors.black)
            c.setLineWidth(0.85)
            c.rect(px, py_bot, pw_pt, ph_pt, fill=1, stroke=1)

            if pw_pt > 7 * mm and ph_pt > 7 * mm:
                c.setFillColor(colors.black)
                c.rect(px + 0.8 * mm, py_bot + 0.8 * mm, 1.0 * mm, 1.0 * mm, fill=1, stroke=0)

            zak = clean_str(p.get("zaknum"))
            kon_base = format_konnum(p.get("konnum"), p.get("rama_id", ""))
            layer_str = clean_str(p.get("layer")).upper()
            is_middle = layer_str in ("С", "C")
            kon = f"{kon_base}(С)" if (kon_base and is_middle) else (kon_base or ("(С)" if is_middle else ""))

            harp = clean_str(p.get("harp_label")) or "—"
            l_orig = int(p.get("w_orig", pw_mm))
            h_orig = int(p.get("h_orig", ph_mm))
            rot = bool(p.get("rotated"))
            sp_short = abbreviate_sp_formula(p.get("spname", ""))

            table_rows.append({
                "pos": p_i,
                "l": l_orig,
                "h": h_orig,
                "rot": "↻" if rot else "",
                "zak": zak,
                "kon": kon,
                "harp": harp,
                "sp": sp_short,
            })

            show_pos = pw_pt > 9 * mm and ph_pt > 7 * mm
            pos_fs = 8.2 if pw_pt > 24 * mm else (6.5 if pw_pt > 14 * mm else 5.2)
            if show_pos:
                c.setFillColor(colors.black)
                c.setFont(FONT_BOLD, pos_fs)
                c.drawRightString(px + pw_pt - 1.0 * mm, py_top - pos_fs * 1.05, f"#{p_i}")

            show_w_dim = pw_pt >= 10 * mm and ph_pt >= 7.5 * mm
            show_h_dim = ph_pt >= 10 * mm and pw_pt >= 7.5 * mm
            dim_fs_w = 7.2 if pw_pt > 26 * mm else (5.8 if pw_pt > 15 * mm else 4.8)
            dim_fs_h = 7.2 if ph_pt > 26 * mm else (5.8 if ph_pt > 15 * mm else 4.8)

            if show_w_dim:
                c.setFillColor(colors.black)
                c.setFont(FONT_REG, dim_fs_w)
                c.drawCentredString(px + pw_pt / 2.0, py_bot + 1.0 * mm, f"{pw_mm}")
            if show_h_dim:
                c.saveState()
                c.translate(px + (dim_fs_h * 0.95) + 0.6 * mm, py_bot + ph_pt / 2.0)
                c.rotate(90)
                c.setFillColor(colors.black)
                c.setFont(FONT_REG, dim_fs_h)
                c.drawCentredString(0, 0, f"{ph_mm}")
                c.restoreState()

            pad_l = (dim_fs_h * 1.15 + 1.2 * mm) if show_h_dim else 0.8 * mm
            pad_b = (dim_fs_w * 1.15 + 1.2 * mm) if show_w_dim else 0.8 * mm
            pad_r = 1.0 * mm
            pad_t = (pos_fs * 1.15 + 0.6 * mm) if (show_pos and ph_pt < 22 * mm) else 1.0 * mm

            inner_x1 = px + pad_l
            inner_x2 = px + pw_pt - pad_r
            inner_y1 = py_bot + pad_b
            inner_y2 = py_top - pad_t
            if inner_x2 - inner_x1 < 5 * mm:
                inner_x1, inner_x2 = px + 0.6 * mm, px + pw_pt - 0.6 * mm
            if inner_y2 - inner_y1 < 4 * mm:
                inner_y1, inner_y2 = py_bot + 0.6 * mm, py_top - 0.6 * mm

            in_w = max(2.0, inner_x2 - inner_x1)
            in_h = max(2.0, inner_y2 - inner_y1)
            cx = (inner_x1 + inner_x2) / 2.0
            cy = (inner_y1 + inner_y2) / 2.0

            vertical_text = (in_h > in_w * 1.25)
            span_w = in_h if vertical_text else in_w
            span_h = in_w if vertical_text else in_h

            lbl_line1 = f"*{p_i}/ {zak}"
            lbl_line2 = f"{kon} [{harp}]" if harp != "—" else kon
            dim_inline = f" {pw_mm}×{ph_mm}" if not (show_w_dim and show_h_dim) else ""
            single_full = f"#{p_i} {zak} {kon} [{harp}]{dim_inline}".strip()

            fs2_w = min(
                _fit_font_size(lbl_line1, FONT_BOLD, span_w, 9.2, 3.6),
                _fit_font_size(lbl_line2, FONT_BOLD, span_w, 8.8, 3.6),
            )
            fs2_h = span_h / 2.55
            fs2 = min(fs2_w, fs2_h)

            fs1_w = _fit_font_size(single_full, FONT_BOLD, span_w, 8.2, 3.4)
            fs1_h = span_h / 1.35
            fs1 = min(fs1_w, fs1_h)

            c.saveState()
            c.translate(cx, cy)
            if vertical_text:
                c.rotate(90)

            c.setFillColor(colors.black)
            if fs2 >= 4.2 and fs2 >= fs1 * 0.85:
                c.setFont(FONT_BOLD, fs2)
                c.drawCentredString(0, fs2 * 0.28, _fit_text(lbl_line1, FONT_BOLD, fs2, span_w))
                c.setFont(FONT_BOLD, max(3.6, fs2 - 0.3))
                c.drawCentredString(0, -fs2 * 0.92, _fit_text(lbl_line2, FONT_BOLD, max(3.6, fs2 - 0.3), span_w))
            elif fs1 >= 3.4:
                c.setFont(FONT_BOLD, fs1)
                c.drawCentredString(0, -fs1 * 0.34, _fit_text(single_full, FONT_BOLD, fs1, span_w))
            else:
                tiny_txt = f"#{p_i} {kon} {harp}".strip()
                fs_t = max(3.2, min(span_h / 1.25, _fit_font_size(tiny_txt, FONT_BOLD, span_w, 6.0, 3.2)))
                c.setFont(FONT_BOLD, fs_t)
                c.drawCentredString(0, -fs_t * 0.34, _fit_text(tiny_txt, FONT_BOLD, fs_t, span_w))
            c.restoreState()

        # 4. Внешняя рамка листа + линии сквозных резов
        c.setStrokeColor(colors.black)
        c.setLineWidth(1.1)
        c.rect(ox, oy_bot, dw, dh, fill=0, stroke=1)

        for ct in cuts:
            if ct["stage"] in (1, 2):
                x1 = sx(max(0, ct["x1"] - min_x))
                y1 = sy(max(0, ct["y1"] - min_y))
                x2 = sx(max(0, ct["x2"] - min_x))
                y2 = sy(max(0, ct["y2"] - min_y))
                c.setStrokeColor(colors.black)
                c.setLineWidth(0.9 if ct["stage"] == 1 else 0.65)
                c.line(x1, y1, x2, y2)

        y_sub = oy_bot - 4.2 * mm
        c.setFillColor(colors.black)
        c.setFont(FONT_BOLD, 8.5)
        c.drawString(margin_l, y_sub, f"Материал: {b_code}  |  Способ: {sh['method_name']}")
        c.drawRightString(
            page_w - margin_r,
            y_sub,
            f"Отходы чист.: {sh['waste_clean_pct']:.1f}%  |  С дел. ост.: {sh['waste_with_rem_pct']:.1f}%",
        )

        # === ТАБЛИЦА «ПЕРЕЧЕНЬ ЗАГОТОВОК ДЛЯ РАСКРОЯ» (чистый ч/б без заливок) ===
        y_tbl = y_sub - 5.2 * mm
        c.setFont(FONT_BOLD, 8.5)
        c.drawString(margin_l, y_tbl, "ПЕРЕЧЕНЬ ЗАГОТОВОК ДЛЯ РАСКРОЯ")
        y_tbl -= 2.2 * mm

        t_cols = [
            ("Поз.",    10 * mm, "C", "pos"),
            ("L",       14 * mm, "R", "l"),
            ("H",       14 * mm, "R", "h"),
            ("Пов",      9 * mm, "C", "rot"),
            ("Заказ",   31 * mm, "L", "zak"),
            ("К",       17 * mm, "C", "kon"),
            ("Арфа",    18 * mm, "C", "harp"),
            ("Формула", 79 * mm, "L", "sp"),
        ]

        th_h = 5.5 * mm
        tr_h = 4.9 * mm
        c.setStrokeColor(colors.black)
        c.setLineWidth(0.75)
        c.rect(margin_l, y_tbl - th_h, usable_w, th_h, fill=0, stroke=1)
        c.setLineWidth(1.1)
        c.line(margin_l, y_tbl - th_h, margin_l + usable_w, y_tbl - th_h)
        c.setLineWidth(0.55)
        c.setFillColor(colors.black)
        c.setFont(FONT_BOLD, 7.6)
        tx = margin_l
        for title, cw, _, _ in t_cols:
            c.line(tx, y_tbl, tx, y_tbl - th_h)
            c.drawCentredString(tx + cw / 2.0, y_tbl - th_h / 2.0 - 2.3, title)
            tx += cw
        y_tbl -= th_h

        c.setLineWidth(0.4)
        for row in table_rows:
            if y_tbl - tr_h < margin_b:
                break
            c.rect(margin_l, y_tbl - tr_h, usable_w, tr_h, fill=0, stroke=1)
            tx = margin_l
            for _, cw, align, key in t_cols:
                c.line(tx, y_tbl, tx, y_tbl - tr_h)
                is_b = key in ("pos", "harp", "zak", "kon")
                fnt = FONT_BOLD if is_b else FONT_REG
                fsz = 7.6 if is_b else 7.4
                c.setFont(fnt, fsz)
                val = _fit_text(row.get(key, ""), fnt, fsz, cw - 1.8 * mm)
                ty = y_tbl - tr_h / 2.0 - 2.3
                if align == "L":
                    c.drawString(tx + 1.0 * mm, ty, val)
                elif align == "R":
                    c.drawRightString(tx + cw - 1.0 * mm, ty, val)
                else:
                    c.drawCentredString(tx + cw / 2.0, ty, val)
                tx += cw
            y_tbl -= tr_h

        c.showPage()

    c.save()
    return len(sheets), total_panes


# ==============================================================================
# ЧИСТАЯ МОНОХРОМНАЯ ПЕЧАТЬ A4 (без серой подложки на ч/б лазерном принтере)
# ==============================================================================
def _render_page_pure_bw(page: Any, scale: float = 4.0) -> Any:
    """
    Рендерит страницу PDF в чистый 1-битный монохром (mode='1', ~288 DPI):
    любой светлый/белый фон (>225) становится 100% белым (0% тонера), исключая серую подложку.
    """
    from PIL import Image

    try:
        pil = page.render(scale=scale, fill_color=0xFFFFFFFF).to_pil()
    except TypeError:
        pil = page.render(scale=scale).to_pil()

    if pil.mode in ("RGBA", "LA") or "transparency" in pil.info:
        bg = Image.new("RGB", pil.size, (255, 255, 255))
        pil_rgba = pil.convert("RGBA")
        bg.paste(pil_rgba, mask=pil_rgba.split()[-1])
        gray = bg.convert("L")
    else:
        gray = pil.convert("L")

    return gray.point(lambda p: 255 if p > 225 else 0, mode="1")


def print_a4_pdf(
    pdf_path: str | Path,
    printer_name: str | None = None,
    page_indices: list[int] | None = None,
) -> bool:
    p = str(Path(pdf_path).resolve())

    if not sys.platform.startswith("win"):
        cmd = ["lp"]
        if printer_name:
            cmd += ["-d", printer_name]
        if page_indices is not None:
            pages_1 = [str(i + 1) for i in page_indices]
            if pages_1:
                cmd += ["-P", ",".join(pages_1)]
        cmd.append(p)
        try:
            subprocess.run(cmd, check=True)
            return True
        except Exception:
            return False

    try:
        import pypdfium2 as pdfium
        import win32print
        import win32ui
        from PIL import ImageWin

        target_printer = printer_name or win32print.GetDefaultPrinter()
        doc = pdfium.PdfDocument(p)
        try:
            total = len(doc)
            if total == 0:
                return False
            indices = page_indices if page_indices is not None else list(range(total))
            indices = [i for i in indices if 0 <= i < total]
            if not indices:
                return False

            hdc = win32ui.CreateDC()
            hdc.CreatePrinterDC(target_printer)
            try:
                hdc.StartDoc(Path(p).name)
                pw = hdc.GetDeviceCaps(8)   # HORZRES
                ph = hdc.GetDeviceCaps(10)  # VERTRES
                prn_landscape = pw > ph

                for idx in indices:
                    img_bw = _render_page_pure_bw(doc[idx], scale=4.0)
                    img_landscape = img_bw.width > img_bw.height
                    if img_landscape != prn_landscape:
                        img_bw = img_bw.rotate(90, expand=True)

                    scale = min(pw / img_bw.width, ph / img_bw.height)
                    dw = int(img_bw.width * scale)
                    dh = int(img_bw.height * scale)
                    ox = (pw - dw) // 2
                    oy = (ph - dh) // 2

                    hdc.StartPage()
                    dib = ImageWin.Dib(img_bw)
                    dib.draw(hdc.GetHandleOutput(), (ox, oy, ox + dw, oy + dh))
                    hdc.EndPage()

                hdc.EndDoc()
                return True
            finally:
                hdc.DeleteDC()
        finally:
            doc.close()
    except Exception:
        try:
            os.startfile(p, "print")
            return True
        except Exception:
            return False