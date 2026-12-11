# -*- coding: utf-8 -*-
"""
Модуль 12: nakl_raskroy.py (v6.2 / NAKL6.2-ERP)
Движок термоэтикеток (100x35 мм, HPRT LPG4) с чистой векторной генерацией эскизов
из MySQL (`CCALC`.`BASE7`, `BASE8`, `BASE3`, `BASE6`) и прямой GDI-печатью:
  - контуры рам, порогов, импостов, штульпов, створок и арок (GEOMETRY);
  - подсветка текущей детали сплошной заливкой (с контрастной ручкой);
  - сплошные линии открывания (`vec_open_line_w`), ручки, оконные и дверные петли;
  - отображение заполнения из BASE6 (сэндвич СД24/СД32, СП 1К/2К + -S<цвет> + -I);
  - резервная загрузка деталей/фурнитуры/уплотнения из `CCALC`.`BASE7`/`BASE4`/`BASE8`,
    если заказ отсутствует в `workshop`.`CCALC` (например, переименован с «-» при том же BARCODE);
  - попарная сортировка «по группам» (В→Н→Л→П по каждому экземпляру конструкции);
  - вывод даты отгрузки и номера машины из `CCALC`.`LIST11` в правом нижнем углу
    в одну строку крупно с возможностью наложения на эскиз конструкции;
  - прямая GDI-печать на Windows с калибровкой сдвига X/Y (`print_offset_x`, `print_offset_y`).
"""

import io
import os
import re
import sys
import json
import math
import uuid
import tempfile
import argparse
from pathlib import Path
from datetime import datetime
from functools import lru_cache

import tkinter as tk
from tkinter import ttk, messagebox

from config_db import (
    SRC_DB,
    DST_DB,
    connect_db,
    parse_db_date,
    format_date_obj,
    clean_str,
)

MISSING_DEPS = []
try:
    import qrcode
except ImportError:
    qrcode = None
    MISSING_DEPS.append("qrcode")

try:
    from PIL import Image, ImageTk
except ImportError:
    Image = ImageTk = None
    MISSING_DEPS.append("Pillow")

try:
    from reportlab.lib.units import mm
    from reportlab.lib.colors import black, white
    from reportlab.pdfgen.canvas import Canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.utils import ImageReader
except ImportError:
    mm = black = white = Canvas = pdfmetrics = TTFont = ImageReader = None
    MISSING_DEPS.append("reportlab")

try:
    import pypdfium2 as pdfium
except ImportError:
    pdfium = None
    MISSING_DEPS.append("pypdfium2")


VERSION = 'NAKL6.2-ERP'
DEFAULT_PRINTER = 'HPRT LPG4'
LAYOUT_FILE = Path(__file__).with_name('label_layout.json')

ORIENT_ORDER = {'В': 0, 'Н': 1, 'Л': 2, 'П': 3}

DOOR_SASH_TOKENS = ('двер', 'т118', 't118', 'т94', 't94')
DOOR_HINGE_INCLUDE = (
    'двер', 'elementis', 'элементис', 'iq+', 'iq ', 'vinaks', 'винакс',
    '3d', 'dr.hahn', 'hahn', 'simonswerk', 'fapim', 'roto door'
)
DOOR_HINGE_EXCLUDE = (
    'м/с', 'моск', 'окон', 's-3', 'верхн', 'нижн', 'накладк', 'колпач',
    'винт', 'саморез', 'штифт', 'шаблон', 'декор', 'подклад', 'втулк', 'ответн'
)
OPPOSITE_ORIENT = {'Л': 'П', 'П': 'Л', 'В': 'Н', 'Н': 'В'}

CYR_TO_LAT_FIRST = {
    'А': 'A', 'Б': 'B', 'В': 'V', 'Г': 'G', 'Д': 'D', 'Е': 'E', 'Ё': 'E',
    'Ж': 'Z', 'З': 'Z', 'И': 'I', 'Й': 'J', 'К': 'K', 'Л': 'L', 'М': 'M',
    'Н': 'N', 'О': 'O', 'П': 'P', 'Р': 'R', 'С': 'S', 'Т': 'T', 'У': 'U',
    'Ф': 'F', 'Х': 'H', 'Ц': 'C', 'Ч': 'C', 'Ш': 'S', 'Щ': 'S', 'Э': 'E',
    'Ю': 'U', 'Я': 'Y',
}

ABBREV_RULES = [
    (re.compile(r'\*?\s*штапик', re.IGNORECASE), ' '),
    (re.compile(r'створка', re.IGNORECASE), 'СТВ'),
    (re.compile(r'константа|constanta', re.IGNORECASE), 'КОН'),
    (re.compile(r'интел+ио', re.IGNORECASE), 'ИНТ'),
    (re.compile(r'делайт', re.IGNORECASE), 'ДЛТ'),
    (re.compile(r'грацио', re.IGNORECASE), 'ГРЦ'),
    (re.compile(r'двери', re.IGNORECASE), 'ДВР'),
    (re.compile(r'импост', re.IGNORECASE), 'ИМП'),
]


def shorten_text(text):
    s = str(text or '').strip()
    if not s:
        return ''
    for pattern, repl in ABBREV_RULES:
        s = pattern.sub(repl, s)
    return re.sub(r'\s+', ' ', s).strip()


# ================= НАСТРОЙКИ МАКЕТА И ТЕРМОПЕЧАТИ =================
DEFAULT_LAYOUT = {
    "label_w": 100.0, "label_h": 35.0,
    "left_x": 1.5, "txt_x": 25.5,
    "qr_x": 1.5, "qr_y": 3.5, "qr_size": 22.0, "detal_y": 1.2,
    "img_right_edge": 99.0, "img_max_h": 34.0, "img_max_w": 30.0, "img_v_center": True,
    "vec_line_w": 0.7,
    "vec_open_line_w": 0.55,
    "vec_show_dims": 1,
    "vec_highlight_part": 1,
    "vec_show_infill": 1,
    "ship_show": 1,
    "ship_right_x": 99.0,
    "ship_y": 1.5,
    "ship_bg": 1,
    "print_offset_x": 0.0,
    "print_offset_y": 0.0,
    "stroke_w": 1.2,
    "frn_max_w": 45.0, "frn_max_lines": 3, "prim_max_lines": 2,
    "y_l1": 29.0, "y_l2": 25.5, "y_l3": 20.0,
    "y_l4": 16.5, "y_l4b": 13.5, "y_l4c": 10.5,
    "y_l7": 8.0, "y_l8": 5.0, "y_l8b": 2.5,
    "sz_zaknum": 24, "sz_role": 18, "sz_matname": 12, "sz_color": 12,
    "sz_length": 14, "sz_angles": 14, "sz_frn": 8, "sz_seal": 8,
    "sz_prim": 8, "sz_ship": 12, "sz_qr_val": 7, "sz_nofile": 7
}

LAYOUT_LABELS = {
    "ship_show": "Отгрузка/Машина: показывать (0/1)",
    "ship_right_x": "Отгрузка/Машина: правый край X (мм)",
    "ship_y": "Отгрузка/Машина: Y (мм)",
    "sz_ship": "Шрифт: Отгрузка / Машина (pt)",
    "ship_bg": "Отгрузка/Машина: белая подложка (0/1)",
    "vec_line_w": "Эскиз: толщина линий контура (pt)",
    "vec_open_line_w": "Эскиз: толщина линий открывания (pt)",
    "vec_highlight_part": "Эскиз: подсветка текущей детали (0/1)",
    "vec_show_infill": "Эскиз: показывать заполнение СП/СД (0/1)",
    "vec_show_dims": "Эскиз: показывать габариты (0/1)",
    "print_offset_x": "Печать: сдвиг по X (мм, - лево / + право)",
    "print_offset_y": "Печать: сдвиг по Y (мм, - вверх / + вниз)",
    "img_max_w": "Эскиз: макс. ширина (мм)",
    "img_max_h": "Эскиз: макс. высота (мм)",
    "img_right_edge": "Эскиз: правый край X (мм)",
    "stroke_w": "Толщина рамок PDF (pt)",
    "label_w": "Ширина этикетки (мм)", "label_h": "Высота этикетки (мм)",
    "left_x": "Отступ слева общий (мм)", "txt_x": "Отступ текста за QR (мм)",
    "qr_x": "QR: X (мм)", "qr_y": "QR: Y (мм)", "qr_size": "QR: Размер (мм)",
    "detal_y": "Текст под QR: Y (мм)",
    "frn_max_w": "Фурнитура: макс. ширина (мм)",
    "y_l1": "Y Стр.1 (Заказ / Роль)", "y_l2": "Y Стр.2 (Материал / Цвет)",
    "y_l3": "Y Стр.3 (Длина / Углы)", "y_l4": "Y Стр.4 (Фурнитура 1)",
    "y_l4b": "Y Стр.5 (Фурнитура 2)", "y_l4c": "Y Стр.6 (Фурнитура 3)",
    "y_l7": "Y Стр.7 (Упл. / Штапик)", "y_l8": "Y Стр.8 (Примечание 1)",
    "y_l8b": "Y Стр.9 (Примечание 2)",
    "sz_zaknum": "Шрифт: Заказ (pt)", "sz_role": "Шрифт: Роль (pt)",
    "sz_matname": "Шрифт: Материал (pt)", "sz_color": "Шрифт: Цвет (pt)",
    "sz_length": "Шрифт: Длина (pt)", "sz_angles": "Шрифт: Углы (pt)",
    "sz_frn": "Шрифт: Фурнитура (pt)", "sz_seal": "Шрифт: Упл./ШТП (pt)",
    "sz_prim": "Шрифт: Примечание (pt)", "sz_qr_val": "Шрифт: Код под QR (pt)"
}

INT_KEYS = (
    {k for k in DEFAULT_LAYOUT if k.startswith('sz_')}
    | {'vec_show_dims', 'vec_highlight_part', 'vec_show_infill', 'ship_show', 'ship_bg'}
)
LAYOUT = DEFAULT_LAYOUT.copy()

FONT_NAME, FONT_BOLD = 'LabelFont', 'LabelFont-Bold'
_FONTS_REGISTERED = False


def load_layout():
    """Загружает настройки из label_layout.json, отбрасывая устаревшие JPG-ключи."""
    if LAYOUT_FILE.exists():
        try:
            raw = json.loads(LAYOUT_FILE.read_text(encoding='utf-8'))
            if isinstance(raw, dict):
                for k, v in raw.items():
                    if k in DEFAULT_LAYOUT:
                        LAYOUT[k] = v
        except Exception as e:
            print(f"Ошибка чтения конфига макета: {e}")


def save_layout():
    clean_cfg = {k: LAYOUT[k] for k in DEFAULT_LAYOUT}
    LAYOUT_FILE.write_text(json.dumps(clean_cfg, indent=2, ensure_ascii=False), encoding='utf-8')


def register_fonts():
    global _FONTS_REGISTERED
    if _FONTS_REGISTERED or pdfmetrics is None:
        return
    candidates = [
        (Path(r'C:\Windows\Fonts\arial.ttf'), Path(r'C:\Windows\Fonts\arialbd.ttf')),
        (Path('/usr/share/fonts/truetype/msttcorefonts/arial.ttf'),
         Path('/usr/share/fonts/truetype/msttcorefonts/arialbd.ttf')),
        (Path('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'),
         Path('/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf')),
        (Path('/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf'),
         Path('/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf')),
    ]
    for reg_path, bold_path in candidates:
        if reg_path.exists():
            pdfmetrics.registerFont(TTFont(FONT_NAME, str(reg_path)))
            pdfmetrics.registerFont(TTFont(FONT_BOLD, str(bold_path if bold_path.exists() else reg_path)))
            _FONTS_REGISTERED = True
            return
    raise RuntimeError("Не найдены TrueType-шрифты с поддержкой кириллицы (Arial / DejaVuSans / LiberationSans).")


# ================= ЗАПОЛНЕНИЯ (BASE6) И ГЕОМЕТРИЯ ПРОЁМОВ =================
def format_infill_label(spname, colorname='', thickness=None):
    """
    Преобразует строку заполнения BASE6 в (kind, label):
      - Сэндвич: ('sandwich', 'СД24' / 'СД32' ...)
      - Стеклопакет: ('glass', '1К' / '2К' + ['-S<БукваЦвета>'] + ['-I'])
    """
    s = clean_str(spname)
    s_low = s.lower()
    if not s:
        return None, ''

    if 'сендвич' in s_low or 'сэндвич' in s_low or 'панел' in s_low:
        thick_str = ''
        if thickness is not None:
            try:
                tf = float(thickness)
                if tf > 0:
                    thick_str = str(int(round(tf)))
            except (ValueError, TypeError):
                pass
        if not thick_str:
            m_th = re.search(r'\b(10|16|20|24|28|32|36|40|44)\b', s_low)
            if m_th:
                thick_str = m_th.group(1)
        return 'sandwich', f"СД{thick_str}"

    m_k = re.search(r'-?\s*([123])\s*к\b', s_low)
    if m_k:
        kam = f"{m_k.group(1)}К"
    else:
        m_par = re.search(r'\(([^)]+)\)', s)
        formula = m_par.group(1) if m_par else s
        hyphens = formula.count('-')
        if hyphens == 2:
            kam = '1К'
        elif hyphens >= 4:
            kam = '2К'
        elif hyphens == 0:
            kam = '1С'
        else:
            kam = '1К'

    suffixes = []
    if re.search(r'(?:солар|solar|(?:\d|\s)сол(?:\.|[^а-яё]|$))', s_low):
        col_clean = re.sub(r'^[^A-Za-zА-Яа-яЁё]+', '', clean_str(colorname))
        first_ch = col_clean[0].upper() if col_clean else ''
        lat_ch = CYR_TO_LAT_FIRST.get(first_ch, first_ch if ('A' <= first_ch <= 'Z') else '')
        suffixes.append(f"-S{lat_ch}")

    if re.search(r'(?:энерго|low-?e|\d+i\b)', s_low):
        suffixes.append("-I")

    return 'glass', kam + ''.join(suffixes)


def parse_geometry_points(geom_str):
    if not geom_str:
        return []
    pts = []
    for token in str(geom_str).strip().split('|'):
        token = token.strip()
        if ';' not in token:
            continue
        x_s, y_s = token.split(';', 1)
        try:
            pts.append((float(x_s.replace(',', '.')), float(y_s.replace(',', '.'))))
        except ValueError:
            continue
    return pts


def _is_truthy_flag(val):
    if val in (True, 1, -1):
        return True
    return str(val or '').strip().lower() in ('1', '-1', 'true')


def _is_door_sash(sash_bars, open_info=None):
    for p, _poly, _base in sash_bars:
        mname = clean_str(p.get("MATNAME")).lower()
        if any(tok in mname for tok in DOOR_SASH_TOKENS):
            return True
    if open_info and 'двер' in clean_str(open_info.get("name")).lower():
        return True
    return False


def _compute_inner_box(bars, default_inset=44.0):
    xs = [pt[0] for _, poly, _ in bars for pt in poly]
    ys = [pt[1] for _, poly, _ in bars for pt in poly]
    if not xs or not ys:
        return None
    ux = sorted({round(x, 1) for x in xs})
    uy = sorted({round(y, 1) for y in ys})
    ix0, ix1 = (ux[1], ux[-2]) if len(ux) >= 4 else (min(xs) + default_inset, max(xs) - default_inset)
    iy0, iy1 = (uy[1], uy[-2]) if len(uy) >= 4 else (min(ys) + default_inset, max(ys) - default_inset)
    return (ix0, iy0, ix1, iy1) if (ix1 > ix0 and iy1 > iy0) else None


def _split_cells_by_imposts(cells, impost_boxes):
    cur = list(cells)
    for imp_x0, imp_y0, imp_x1, imp_y1, is_horiz in impost_boxes:
        nxt = []
        for cx0, cy0, cx1, cy1 in cur:
            if is_horiz:
                if cy0 + 20 < imp_y0 and imp_y1 < cy1 - 20 and imp_x1 > cx0 + 20 and imp_x0 < cx1 - 20:
                    nxt.append((cx0, cy0, cx1, imp_y0))
                    nxt.append((cx0, imp_y1, cx1, cy1))
                    continue
            else:
                if cx0 + 20 < imp_x0 and imp_x1 < cx1 - 20 and imp_y1 > cy0 + 20 and imp_y0 < cy1 - 20:
                    nxt.append((cx0, cy0, imp_x0, cy1))
                    nxt.append((imp_x1, cy0, cx1, cy1))
                    continue
            nxt.append((cx0, cy0, cx1, cy1))
        cur = nxt
    return cur


def _extract_opening_cells(parsed, bead_parts):
    cells_by_rama = {}
    beads_by_rama_obj = {}
    for bp in (bead_parts or []):
        pts = parse_geometry_points(bp.get('GEOMETRY')) or parse_geometry_points(bp.get('GEOMETRYB'))
        if pts:
            beads_by_rama_obj.setdefault((bp.get('RAMAID'), bp.get('OBJID')), []).extend(pts)

    for (rid, _oid), pts in sorted(beads_by_rama_obj.items(), key=lambda x: (str(x[0][0]), int(x[0][1] or 0))):
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        if max(xs) - min(xs) > 40 and max(ys) - min(ys) > 40:
            cells_by_rama.setdefault(rid, []).append((min(xs), min(ys), max(xs), max(ys)))

    rama_ids = sorted({p.get('RAMAID') for p, _, _ in parsed if p.get('RAMAID') is not None}, key=str)
    for rid in rama_ids:
        if cells_by_rama.get(rid):
            continue
        f_bars = [x for x in parsed if x[0].get('RAMAID') == rid and int(x[0].get('PROFILTYPE') or 0) == 1]
        i_bars = [x for x in parsed if x[0].get('RAMAID') == rid and int(x[0].get('PROFILTYPE') or 0) == 3]
        s_bars = [x for x in parsed if x[0].get('RAMAID') == rid and int(x[0].get('PROFILTYPE') or 0) == 2]

        fbox = _compute_inner_box(f_bars, 44.0)
        if not fbox:
            continue

        imp_boxes = []
        for p, poly, _ in i_bars:
            if 'штульп' in clean_str(p.get('MATNAME')).lower():
                continue
            xs = [pt[0] for pt in poly]
            ys = [pt[1] for pt in poly]
            imp_boxes.append((min(xs), min(ys), max(xs), max(ys), (max(xs) - min(xs)) >= (max(ys) - min(ys))))

        sash_boxes = []
        by_obj = {}
        for x in s_bars:
            by_obj.setdefault(x[0].get('OBJID'), []).append(x)
        for _oid, sb in by_obj.items():
            s_out_xs = [pt[0] for _, poly, _ in sb for pt in poly]
            s_out_ys = [pt[1] for _, poly, _ in sb for pt in poly]
            s_in = _compute_inner_box(sb, 60.0)
            if s_in:
                sash_boxes.append(((min(s_out_xs), min(s_out_ys), max(s_out_xs), max(s_out_ys)), s_in))

        frame_imps = [
            ib for ib in imp_boxes
            if not any(
                so[0] + 10 < (ib[0] + ib[2]) / 2.0 < so[2] - 10
                and so[1] + 10 < (ib[1] + ib[3]) / 2.0 < so[3] - 10
                for so, _ in sash_boxes
            )
        ]

        final_cells = []
        for cell in _split_cells_by_imposts([fbox], frame_imps):
            cell_sashes = [
                si for so, si in sash_boxes
                if cell[0] - 30 <= (so[0] + so[2]) / 2.0 <= cell[2] + 30
                and cell[1] - 30 <= (so[1] + so[3]) / 2.0 <= cell[3] + 30
            ]
            if cell_sashes:
                for si in cell_sashes:
                    s_imps = [
                        ib for ib in imp_boxes
                        if si[0] <= (ib[0] + ib[2]) / 2.0 <= si[2]
                        and si[1] <= (ib[1] + ib[3]) / 2.0 <= si[3]
                    ]
                    final_cells.extend(_split_cells_by_imposts([si], s_imps))
            else:
                final_cells.append(cell)

        if final_cells:
            cells_by_rama[rid] = final_cells

    return cells_by_rama


def _match_infill_to_cells(cells_by_rama, infill_rows):
    if not cells_by_rama or not infill_rows:
        return []

    def _pair_cost(box, b6):
        cw, ch = box[2] - box[0], box[3] - box[1]
        try:
            bl, bh = float(b6.get('L') or 0.0), float(b6.get('H') or 0.0)
        except (ValueError, TypeError):
            return 1e6
        if bl <= 0 or bh <= 0:
            return 1e5
        d_norm = min(abs((cw - 10.0) - bl) + abs((ch - 10.0) - bh), abs(cw - bl) + abs(ch - bh))
        d_rot = min(abs((cw - 10.0) - bh) + abs((ch - 10.0) - bl), abs(cw - bh) + abs(ch - bl)) + 25.0
        return min(d_norm, d_rot)

    def _assign_group(boxes, rows):
        pairs = sorted(
            ((_pair_cost(b, r), ci, ri) for ci, b in enumerate(boxes) for ri, r in enumerate(rows)),
            key=lambda x: (x[0], x[1], x[2])
        )
        used_c, used_r, matched = set(), set(), []
        for _cost, ci, ri in pairs:
            if ci in used_c or ri in used_r:
                continue
            used_c.add(ci)
            used_r.add(ri)
            r = rows[ri]
            kind, lbl = format_infill_label(r.get('SPNAME'), r.get('COLORNAME'), r.get('THICKNESS'))
            if kind and lbl:
                matched.append((boxes[ci], kind, lbl))
        return matched

    infill_by_rama, unassigned_rows = {}, []
    for r in infill_rows:
        rid = r.get('RAMAID')
        if rid is not None and rid in cells_by_rama:
            infill_by_rama.setdefault(rid, []).append(r)
        else:
            unassigned_rows.append(r)

    result, unmatched_boxes = [], []
    for rid, boxes in cells_by_rama.items():
        r_rows = infill_by_rama.get(rid, [])
        if r_rows:
            result.extend(_assign_group(boxes, r_rows))
        else:
            unmatched_boxes.extend(boxes)

    if unmatched_boxes and unassigned_rows:
        result.extend(_assign_group(unmatched_boxes, unassigned_rows))
    return result


def _find_highlighted_part_ids(parsed, current_rec):
    if not current_rec or not parsed:
        return set()

    rec_bc = clean_str(current_rec.get('DETAL'))
    if rec_bc:
        bc_hits = [id(p) for p, _, _ in parsed if clean_str(p.get('BARCODE')) == rec_bc]
        if bc_hits:
            return set(bc_hits)

    def _to_int(val):
        try:
            return int(val)
        except (ValueError, TypeError):
            return None

    rec_elem = _to_int(current_rec.get('ELEMID'))
    rec_obj = _to_int(current_rec.get('OBJID'))
    rec_rama = _to_int(current_rec.get('RAMAID'))
    rec_pt = _to_int(current_rec.get('PROFILTYPE'))
    rec_or = clean_str(current_rec.get('ORIENT')).upper()
    rec_or2 = clean_str(current_rec.get('ORIENT2')).upper()
    try:
        rec_len = float(current_rec.get('LENGTH') or 0.0)
    except (ValueError, TypeError):
        rec_len = 0.0

    if rec_elem is not None:
        el_hits = [p for p, _, _ in parsed if _to_int(p.get('ELEMID')) == rec_elem]
        if el_hits:
            if rec_obj is not None:
                obj_el = [p for p in el_hits if _to_int(p.get('OBJID')) == rec_obj]
                if obj_el:
                    el_hits = obj_el
            return {id(el_hits[0])}

    if rec_obj is None:
        return set()
    cands = [p for p, _, _ in parsed if _to_int(p.get('OBJID')) == rec_obj]
    if not cands:
        return set()

    for attr_val, getter in (
        (rec_rama, lambda p: _to_int(p.get('RAMAID'))),
        (rec_pt, lambda p: _to_int(p.get('PROFILTYPE'))),
    ):
        if attr_val is not None:
            flt = [p for p in cands if getter(p) == attr_val]
            if flt:
                cands = flt

    if rec_or:
        flt = [p for p in cands if clean_str(p.get('ORIENT')).upper() == rec_or]
        if flt:
            cands = flt
    elif rec_or2:
        flt = [p for p in cands if clean_str(p.get('ORIENT2')).upper() == rec_or2]
        if flt:
            cands = flt

    if len(cands) > 1 and rec_len > 0:
        cands.sort(key=lambda p: abs(float(p.get('LENGTH') or 0.0) - rec_len))
    return {id(cands[0])} if cands else set()


def _find_hinge_segment(sash_bars, handle_bar, tname, napr, sx_min, sx_max, sy_min, sy_max):
    hinge_orient = None
    if handle_bar is not None:
        hp, hpoly, _hbase = handle_bar
        h_or = clean_str(hp.get("ORIENT")).upper()
        if h_or in OPPOSITE_ORIENT:
            hinge_orient = OPPOSITE_ORIENT[h_or]
        else:
            hx = sum(pt[0] for pt in hpoly) / len(hpoly)
            hy = sum(pt[1] for pt in hpoly) / len(hpoly)
            if clean_str(hp.get("ORIENT2")).upper() == "H":
                hinge_orient = "Н" if hy >= (sy_min + sy_max) / 2.0 else "В"
            else:
                hinge_orient = "П" if hx <= (sx_min + sx_max) / 2.0 else "Л"

    if not hinge_orient:
        hinge_orient = {"Пр": "П", "Лв": "Л"}.get(napr) or ("Н" if tname == "О" else None)
    if not hinge_orient:
        return None

    for p, poly, base in sash_bars:
        if clean_str(p.get("ORIENT")).upper() == hinge_orient:
            if len(base) >= 2:
                return base[0], base[-1]
            if len(poly) >= 2:
                xs, ys = [pt[0] for pt in poly], [pt[1] for pt in poly]
                if hinge_orient in ("Л", "П"):
                    xe = min(xs) if hinge_orient == "Л" else max(xs)
                    return (xe, min(ys)), (xe, max(ys))
                ye = min(ys) if hinge_orient == "Н" else max(ys)
                return (min(xs), ye), (max(xs), ye)

    fallback = {
        "П": ((sx_max, sy_min), (sx_max, sy_max)),
        "Л": ((sx_min, sy_min), (sx_min, sy_max)),
        "Н": ((sx_min, sy_min), (sx_max, sy_min)),
        "В": ((sx_min, sy_max), (sx_max, sy_max)),
    }
    return fallback.get(hinge_orient)


def _get_demo_geometry():
    parts = [
        {'RAMAID': 1, 'OBJID': 1, 'ELEMID': 1, 'PROFILTYPE': 1, 'CODE_DETAL': 'K1.1 Н', 'MATNAME': 'Рама',
         'ORIENT': 'Н', 'ORIENT2': 'H', 'LENGTH': 1400, 'GEOMETRYB': '1400;0|0;0|', 'GEOMETRY': '44;44|1356;44|1400;0|0;0|'},
        {'RAMAID': 1, 'OBJID': 1, 'ELEMID': 2, 'PROFILTYPE': 1, 'CODE_DETAL': 'K1.2 Л', 'MATNAME': 'Рама',
         'ORIENT': 'Л', 'ORIENT2': 'V', 'LENGTH': 1450, 'GEOMETRYB': '0;0|0;1450|', 'GEOMETRY': '44;1406|44;44|0;0|0;1450|'},
        {'RAMAID': 1, 'OBJID': 1, 'ELEMID': 3, 'PROFILTYPE': 1, 'CODE_DETAL': 'K1.3 В', 'MATNAME': 'Рама',
         'ORIENT': 'В', 'ORIENT2': 'H', 'LENGTH': 1400, 'GEOMETRYB': '0;1450|1400;1450|', 'GEOMETRY': '1356;1406|44;1406|0;1450|1400;1450|'},
        {'RAMAID': 1, 'OBJID': 1, 'ELEMID': 4, 'PROFILTYPE': 1, 'CODE_DETAL': 'K1.4 П', 'MATNAME': 'Рама',
         'ORIENT': 'П', 'ORIENT2': 'V', 'LENGTH': 1450, 'GEOMETRYB': '1400;1450|1400;0|', 'GEOMETRY': '1356;44|1356;1406|1400;1450|1400;0|'},
        {'RAMAID': 1, 'OBJID': 2, 'ELEMID': 5, 'PROFILTYPE': 3, 'CODE_DETAL': 'K1.5', 'MATNAME': 'Импост',
         'ORIENT': '', 'ORIENT2': 'V', 'LENGTH': 1362, 'GEOMETRYB': '700;0|700;1450|', 'GEOMETRY': '681;44|719;44|719;1406|681;1406|'},
        {'RAMAID': 1, 'OBJID': 3, 'ELEMID': 6, 'PROFILTYPE': 2, 'CODE_DETAL': 'K1.6 Н', 'MATNAME': 'Створка',
         'ORIENT': 'Н', 'ORIENT2': 'H', 'LENGTH': 653, 'GEOMETRYB': '1364;36|711;36|', 'GEOMETRY': '771;96|1304;96|1364;36|711;36|'},
        {'RAMAID': 1, 'OBJID': 3, 'ELEMID': 7, 'BARCODE': '1234567890', 'PROFILTYPE': 2, 'CODE_DETAL': 'K1.7 Л',
         'MATNAME': 'Створка', 'ORIENT': 'Л', 'ORIENT2': 'V', 'RUCHKA': 1, 'OPENTYPE': 2, 'LENGTH': 1378,
         'GEOMETRYB': '711;36|711;1414|', 'GEOMETRY': '771;1354|771;96|711;36|711;1414|'},
        {'RAMAID': 1, 'OBJID': 3, 'ELEMID': 8, 'PROFILTYPE': 2, 'CODE_DETAL': 'K1.8 В', 'MATNAME': 'Створка',
         'ORIENT': 'В', 'ORIENT2': 'H', 'LENGTH': 653, 'GEOMETRYB': '711;1414|1364;1414|', 'GEOMETRY': '1304;1354|771;1354|711;1414|1364;1414|'},
        {'RAMAID': 1, 'OBJID': 3, 'ELEMID': 9, 'PROFILTYPE': 2, 'CODE_DETAL': 'K1.9 П', 'MATNAME': 'Створка',
         'ORIENT': 'П', 'ORIENT2': 'V', 'LENGTH': 1378, 'GEOMETRYB': '1364;1414|1364;36|', 'GEOMETRY': '1304;96|1304;1354|1364;1414|1364;36|'},
    ]
    infill = [
        {'RAMAID': 1, 'ELEMID': 10, 'SPNAME': '* 24 Сендвич 24 мм', 'L': 627, 'H': 1352, 'COLORNAME': '', 'THICKNESS': 24},
        {'RAMAID': 1, 'ELEMID': 11, 'SPNAME': '* 32 ( 4солар-10-4-10-4энерго)-2к-', 'L': 523, 'H': 1248, 'COLORNAME': 'НЕЙТРАЛ', 'THICKNESS': 32},
    ]
    return {
        'parts': parts, 'beads': [],
        'openings': {'K1.7': {'type': 'ПО', 'napr': 'Пр', 'name': 'Поворотно-откидная'}},
        'infill': infill, 'door_hinges_base3': 0,
    }


def fetch_geometries_for_parts(parts):
    """Пакетно загружает геометрию и заполнения из BASE7 (1,2,3,5) / BASE8 / BASE3 / BASE6."""
    if not parts:
        return {}
    zaknums = sorted({
        clean_str(p.get('ZAKNUM')) for p in parts
        if clean_str(p.get('ZAKNUM')) and clean_str(p.get('ZAKNUM')) != 'DEMO-123'
    })
    if not zaknums:
        return {('DEMO-123', 1): _get_demo_geometry()}

    ph = ", ".join(["%s"] * len(zaknums))
    geom_cache = {}
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True) as cur:
            cur.execute(
                f"""
                SELECT ZAKNUM, KONID, KONNUM, NUMIZDELIE, RAMAID, OBJID, ELEMID, BARCODE,
                       PROFILTYPE, CODE_DETAL, MATNAME, ORIENT, ORIENT2, OPENTYPE,
                       RUCHKA, LENGTH, GEOMETRYB, GEOMETRY
                FROM `{SRC_DB}`.`BASE7`
                WHERE ZAKNUM IN ({ph})
                  AND PROFILTYPE IN (1, 2, 3, 5)
                  AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%уплотн%'
                ORDER BY ZAKNUM, KONID, NUMIZDELIE, RAMAID, OBJID, ELEMID
                """,
                tuple(zaknums),
            )
            min_izd_by_key, copies_by_key, parts_by_key, beads_by_key, alias_konnum = {}, {}, {}, {}, {}

            for row in cur.fetchall():
                zk = clean_str(row.get('ZAKNUM'))
                kid = row.get('KONID') if row.get('KONID') is not None else row.get('KONNUM')
                knum = row.get('KONNUM')
                if not zk or kid is None:
                    continue
                key = (zk, kid)
                izd = int(row.get('NUMIZDELIE') or 1)
                ptype = int(row.get('PROFILTYPE') or 0)

                copies_by_key.setdefault(key, set()).add(izd)
                if knum is not None and knum != kid:
                    alias_konnum[(zk, knum)] = key

                prev_min = min_izd_by_key.get(key)
                if prev_min is None or izd < prev_min:
                    min_izd_by_key[key] = izd
                    parts_by_key[key] = []
                    beads_by_key[key] = []

                if izd == min_izd_by_key[key]:
                    (beads_by_key if ptype == 5 else parts_by_key)[key].append(row)

            openings_by_key = {}
            try:
                cur.execute(
                    f"SELECT ZAKNUM, KONID, KONNUM, CODE_DETAL, TYPENAME, NAPRNAME, NAME "
                    f"FROM `{SRC_DB}`.`BASE8` WHERE ZAKNUM IN ({ph})",
                    tuple(zaknums),
                )
                for b8 in cur.fetchall():
                    zk = clean_str(b8.get('ZAKNUM'))
                    kid = b8.get('KONID') if b8.get('KONID') is not None else b8.get('KONNUM')
                    cd = clean_str(b8.get('CODE_DETAL'))
                    if zk and kid is not None and cd:
                        openings_by_key.setdefault((zk, kid), {})[cd] = {
                            'type': clean_str(b8.get('TYPENAME')).upper(),
                            'napr': clean_str(b8.get('NAPRNAME')),
                            'name': clean_str(b8.get('NAME')),
                        }
            except Exception:
                pass

            hinges_sum_by_key = {}
            try:
                cur.execute(
                    f"SELECT ZAKNUM, KONID, KONNUM, MATNAME, EDIZM, KOLVOCLEAR, KOLVO "
                    f"FROM `{SRC_DB}`.`BASE3` WHERE ZAKNUM IN ({ph}) "
                    f"AND LOWER(COALESCE(MATNAME, '')) LIKE '%петл%'",
                    tuple(zaknums),
                )
                for r in cur.fetchall():
                    edizm = clean_str(r.get('EDIZM')).lower()
                    if edizm and 'шт' not in edizm:
                        continue
                    mname = clean_str(r.get('MATNAME')).lower()
                    if any(ex in mname for ex in DOOR_HINGE_EXCLUDE) or not any(inc in mname for inc in DOOR_HINGE_INCLUDE):
                        continue
                    zk = clean_str(r.get('ZAKNUM'))
                    kid = r.get('KONID') if r.get('KONID') is not None else r.get('KONNUM')
                    if not zk or kid is None:
                        continue
                    qty_raw = r.get('KOLVOCLEAR') if r.get('KOLVOCLEAR') is not None else r.get('KOLVO')
                    try:
                        qty = float(qty_raw or 0.0)
                    except (ValueError, TypeError):
                        qty = 0.0
                    if qty > 0:
                        hinges_sum_by_key[(zk, kid)] = hinges_sum_by_key.get((zk, kid), 0.0) + qty
            except Exception:
                pass

            infill_by_key = {}
            try:
                cur.execute(
                    f"SELECT ZAKNUM, KONID, KONNUM, RAMAID, ELEMID, SPNAME, L, H, COLORNAME, THICKNESS, TYPE "
                    f"FROM `{SRC_DB}`.`BASE6` WHERE ZAKNUM IN ({ph}) "
                    f"ORDER BY ZAKNUM, KONID, RAMAID, ELEMID",
                    tuple(zaknums),
                )
                for b6 in cur.fetchall():
                    zk = clean_str(b6.get('ZAKNUM'))
                    kid = b6.get('KONID') if b6.get('KONID') is not None else b6.get('KONNUM')
                    if zk and kid is not None:
                        infill_by_key.setdefault((zk, kid), []).append(b6)
            except Exception:
                pass

            for key, plist in parts_by_key.items():
                copies = max(1, len(copies_by_key.get(key) or (1,)))
                total_h = hinges_sum_by_key.get(key, 0.0)
                geom_cache[key] = {
                    'parts': plist,
                    'beads': beads_by_key.get(key, []),
                    'openings': openings_by_key.get(key, {}),
                    'infill': infill_by_key.get(key, []),
                    'door_hinges_base3': max(0, int(round(total_h / copies))) if total_h > 0 else 0,
                }

            for alias_key, real_key in alias_konnum.items():
                if alias_key not in geom_cache and real_key in geom_cache:
                    geom_cache[alias_key] = geom_cache[real_key]
    except Exception as e:
        print(f"⚠ Ошибка пакетной загрузки геометрии BASE7/BASE6: {e}")
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass

    return geom_cache


# ================= ВЕКТОРНАЯ ОТРИСОВКА В REPORTLAB PDF =================
def _pdf_draw_polygon(c, pts_pt, stroke=1, fill=1):
    if len(pts_pt) < 3:
        return
    path = c.beginPath()
    path.moveTo(pts_pt[0][0], pts_pt[0][1])
    for px, py in pts_pt[1:]:
        path.lineTo(px, py)
    path.close()
    c.drawPath(path, stroke=stroke, fill=fill)


def _pdf_draw_hinges(c, p1_pt, p2_pt, count, is_door):
    if count <= 0:
        return
    dx, dy = p2_pt[0] - p1_pt[0], p2_pt[1] - p1_pt[1]
    seg_pt = math.hypot(dx, dy)
    if seg_pt < 4.0:
        return

    ux, uy = dx / seg_pt, dy / seg_pt
    nx, ny = -uy, ux

    if is_door:
        half_len = min(1.25 * mm, max(0.70 * mm, seg_pt * 0.045))
        half_thk, edge_ratio = 0.55 * mm, 0.10
    else:
        half_len = min(0.80 * mm, max(0.45 * mm, seg_pt * 0.032))
        half_thk, edge_ratio = 0.35 * mm, 0.13

    t0 = min(edge_ratio, max(0.06, (half_len + 0.5 * mm) / seg_pt))
    t1 = 1.0 - t0
    ts = [0.5] if (count == 1 or t1 <= t0) else [t0 + i * (t1 - t0) / (count - 1) for i in range(count)]

    c.setFillColor(black)
    c.setStrokeColor(black)
    for t in ts:
        cx, cy = p1_pt[0] + dx * t, p1_pt[1] + dy * t
        corners = [
            (cx - ux * half_len - nx * half_thk, cy - uy * half_len - ny * half_thk),
            (cx + ux * half_len - nx * half_thk, cy + uy * half_len - ny * half_thk),
            (cx + ux * half_len + nx * half_thk, cy + uy * half_len + ny * half_thk),
            (cx - ux * half_len + nx * half_thk, cy - uy * half_len + ny * half_thk),
        ]
        _pdf_draw_polygon(c, corners, stroke=0, fill=1)


def _pdf_draw_sandwich_hatch(c, x0, y0, x1, y1):
    w, h = x1 - x0, y1 - y0
    if w < 2.0 or h < 2.0:
        return
    c.saveState()
    try:
        clip = c.beginPath()
        clip.rect(x0, y0, w, h)
        c.clipPath(clip, stroke=0, fill=0)
        c.setDash()
        c.setStrokeColor(black)
        c.setLineWidth(0.30)
        step = 1.8 * mm
        d = -h
        while d <= w + h:
            c.line(x0 + d, y0, x0 + d + h, y0 + h)
            d += step
    finally:
        c.restoreState()


def _pdf_draw_glass_slashes(c, cx, cy, box_w, box_h):
    min_dim = min(box_w, box_h)
    if min_dim < 3.2 * mm:
        return
    mid_len = min(2.0 * mm, max(0.95 * mm, min_dim * 0.22))
    side_len = mid_len * 0.62
    gap = min(0.65 * mm, max(0.38 * mm, mid_len * 0.34))
    inv_sq2 = 0.70710678
    c.saveState()
    try:
        c.setDash()
        c.setStrokeColor(black)
        c.setLineWidth(0.42)
        c.setLineCap(1)
        for idx_line, length in ((-1, side_len), (0, mid_len), (1, side_len)):
            ox = cx + idx_line * gap * inv_sq2
            oy = cy - idx_line * gap * inv_sq2
            half = length * 0.5 * inv_sq2
            c.line(ox - half, oy - half, ox + half, oy + half)
    finally:
        c.restoreState()


def _pdf_draw_infill_badge(c, x0, y0, x1, y1, kind, label):
    bw, bh = x1 - x0, y1 - y0
    if bw < 2.4 * mm or bh < 2.2 * mm or not label:
        return
    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0

    max_txt_w = max(2.0, bw - 0.9 * mm)
    max_txt_h = max(2.8, bh * (0.42 if kind == 'glass' else 0.52))
    font_sz = min(5.2, max_txt_h)
    while font_sz > 2.8 and c.stringWidth(label, FONT_BOLD, font_sz) > max_txt_w:
        font_sz -= 0.25

    txt_w = c.stringWidth(label, FONT_BOLD, font_sz)
    txt_h = font_sz * 0.85

    if kind == 'glass':
        if bh >= 6.0 * mm:
            _pdf_draw_glass_slashes(c, cx, cy + txt_h * 0.65 + 0.55 * mm, bw, bh)
            text_cy = cy - 0.95 * mm
        else:
            text_cy = cy
            if bh >= 4.2 * mm:
                _pdf_draw_glass_slashes(c, cx, y1 - 1.35 * mm, bw, bh * 0.7)
                text_cy = y0 + txt_h * 0.8 + 0.4 * mm
    else:
        text_cy = cy

    pill_w = min(bw - 0.4 * mm, txt_w + 0.9 * mm)
    pill_h = txt_h + 0.7 * mm
    c.saveState()
    try:
        c.setFillColor(white)
        c.setStrokeColor(white)
        c.rect(cx - pill_w / 2.0, text_cy - pill_h / 2.0, pill_w, pill_h, stroke=0, fill=1)
        c.setFillColor(black)
        c.setFont(FONT_BOLD, font_sz)
        c.drawCentredString(cx, text_cy - font_sz * 0.33, label)
    finally:
        c.restoreState()


def draw_vector_sketch(c, geom_data, L, current_rec=None):
    if not geom_data or not geom_data.get('parts'):
        return False

    parts = geom_data['parts']
    bead_parts = geom_data.get('beads') or []
    openings = geom_data.get('openings') or {}
    infill_rows = geom_data.get('infill') or []
    door_hinges_base3 = int(geom_data.get('door_hinges_base3') or 0)

    parsed, all_x, all_y = [], [], []
    for p in parts:
        poly = parse_geometry_points(p.get('GEOMETRY'))
        base = parse_geometry_points(p.get('GEOMETRYB'))
        if not poly and len(base) >= 2:
            poly = base
        if not poly:
            continue
        for x, y in poly:
            all_x.append(x)
            all_y.append(y)
        parsed.append((p, poly, base))

    if not all_x or not all_y:
        return False

    highlighted_ids = (
        _find_highlighted_part_ids(parsed, current_rec)
        if bool(int(L.get('vec_highlight_part', 1))) else set()
    )
    matched_infills = (
        _match_infill_to_cells(_extract_opening_cells(parsed, bead_parts), infill_rows)
        if (bool(int(L.get('vec_show_infill', 1))) and infill_rows) else []
    )

    min_x, max_x = min(all_x), max(all_x)
    min_y, max_y = min(all_y), max(all_y)
    w_mm, h_mm = max(max_x - min_x, 1.0), max(max_y - min_y, 1.0)

    lh = float(L['label_h']) * mm
    img_right = float(L['img_right_edge']) * mm
    box_h = float(L['img_max_h']) * mm
    box_w = float(L.get('img_max_w', 30.0)) * mm
    show_dims = bool(int(L.get('vec_show_dims', 1)))
    line_w = max(0.25, float(L.get('vec_line_w', 0.7)))
    open_lw = max(0.25, float(L.get('vec_open_line_w', 0.55)))

    pad_l = (2.8 * mm) if show_dims else (0.5 * mm)
    pad_b = (3.2 * mm) if show_dims else (0.8 * mm)
    pad_r, pad_t = 0.6 * mm, 0.8 * mm

    scale = min(max(box_w - pad_l - pad_r, 6.0 * mm) / w_mm, max(box_h - pad_b - pad_t, 6.0 * mm) / h_mm)
    draw_w, draw_h = w_mm * scale, h_mm * scale

    x0 = img_right - pad_r - draw_w
    total_block_h = draw_h + pad_b + pad_t
    y0 = ((lh - total_block_h) / 2.0 if L.get('img_v_center', True) else 0.0) + pad_b

    def to_pt(x_mm, y_mm):
        return (x0 + (x_mm - min_x) * scale, y0 + (y_mm - min_y) * scale)

    c.saveState()
    try:
        c.setStrokeColor(black)
        c.setLineJoin(1)

        # 0. Штриховка проёмов сэндвич-панелей
        for box_mm, kind, _lbl in matched_infills:
            if kind == 'sandwich':
                p_bl, p_tr = to_pt(box_mm[0], box_mm[1]), to_pt(box_mm[2], box_mm[3])
                _pdf_draw_sandwich_hatch(c, p_bl[0], p_bl[1], p_tr[0], p_tr[1])

        # 1. Профили: рама/порог (1) -> импост/штульп (3) -> створка (2)
        for target_ptype in (1, 3, 2):
            for p, poly, _base in parsed:
                if int(p.get('PROFILTYPE') or 0) != target_ptype:
                    continue
                is_current = id(p) in highlighted_ids
                is_porog = (target_ptype == 1 and 'порог' in clean_str(p.get('MATNAME')).lower())

                c.setStrokeColor(black)
                c.setFillColor(black if is_current else white)
                c.setLineWidth(line_w * (1.35 if (is_current or is_porog) else 1.0))

                pts_pt = [to_pt(x, y) for x, y in poly]
                if len(pts_pt) >= 3:
                    _pdf_draw_polygon(c, pts_pt, stroke=1, fill=1)
                elif len(pts_pt) == 2:
                    c.setLineWidth(line_w * (2.2 if is_current else 1.0))
                    c.line(pts_pt[0][0], pts_pt[0][1], pts_pt[1][0], pts_pt[1][1])

        # 2. Створки: линии открывания, ручки, петли
        sashes = {}
        for p, poly, base in parsed:
            if int(p.get('PROFILTYPE') or 0) == 2:
                sashes.setdefault((p.get('RAMAID'), p.get('OBJID')), []).append((p, poly, base))

        sash_entries, door_sash_count = [], 0
        for _skey, sash_bars in sashes.items():
            open_info = handle_bar = fallback_open_type = None
            for p, poly, base in sash_bars:
                cd_full = clean_str(p.get('CODE_DETAL'))
                cd_base = cd_full.split()[0] if cd_full else ''
                if cd_base in openings:
                    open_info = openings[cd_base]
                if _is_truthy_flag(p.get('RUCHKA')):
                    handle_bar = (p, poly, base)
                if p.get('OPENTYPE') not in (None, '', '\\N'):
                    try:
                        fallback_open_type = int(p.get('OPENTYPE'))
                    except (ValueError, TypeError):
                        pass
            is_door = _is_door_sash(sash_bars, open_info)
            if is_door:
                door_sash_count += 1
            sash_entries.append((sash_bars, open_info, handle_bar, fallback_open_type, is_door))

        base3_hinges_per_door = (
            max(2, int(round(door_hinges_base3 / door_sash_count)))
            if (door_sash_count > 0 and door_hinges_base3 > 0) else 0
        )

        for sash_bars, open_info, handle_bar, fallback_open_type, is_door in sash_entries:
            s_xs = [pt[0] for _, poly, _ in sash_bars for pt in poly]
            s_ys = [pt[1] for _, poly, _ in sash_bars for pt in poly]
            if not s_xs or not s_ys:
                continue
            sx_min, sx_max, sy_min, sy_max = min(s_xs), max(s_xs), min(s_ys), max(s_ys)
            ux, uy = sorted({round(x, 1) for x in s_xs}), sorted({round(y, 1) for y in s_ys})
            ix0, ix1 = (ux[1], ux[-2]) if len(ux) >= 4 else (sx_min + 55, sx_max - 55)
            iy0, iy1 = (uy[1], uy[-2]) if len(uy) >= 4 else (sy_min + 55, sy_max - 55)

            tname = (open_info or {}).get('type', '')
            napr = (open_info or {}).get('napr', '')
            if not tname and (fallback_open_type or handle_bar):
                if fallback_open_type == 4:
                    tname = 'О'
                else:
                    tname = 'П'
                    if fallback_open_type == 2 or (handle_bar and clean_str(handle_bar[0].get('ORIENT')) == 'Л'):
                        napr = 'Пр'
                    elif fallback_open_type == 1 or (handle_bar and clean_str(handle_bar[0].get('ORIENT')) == 'П'):
                        napr = 'Лв'

            c.setDash()
            c.setStrokeColor(black)
            c.setLineWidth(open_lw)

            if tname in ('П', 'ПО'):
                if napr == 'Пр':
                    p_a, p_b, p_c = to_pt(ix1, iy0), to_pt(ix0, (iy0 + iy1) / 2.0), to_pt(ix1, iy1)
                    c.line(p_a[0], p_a[1], p_b[0], p_b[1])
                    c.line(p_b[0], p_b[1], p_c[0], p_c[1])
                elif napr == 'Лв':
                    p_a, p_b, p_c = to_pt(ix0, iy0), to_pt(ix1, (iy0 + iy1) / 2.0), to_pt(ix0, iy1)
                    c.line(p_a[0], p_a[1], p_b[0], p_b[1])
                    c.line(p_b[0], p_b[1], p_c[0], p_c[1])

            if tname in ('ПО', 'О'):
                p_a, p_b, p_c = to_pt(ix0, iy0), to_pt((ix0 + ix1) / 2.0, iy1), to_pt(ix1, iy0)
                c.line(p_a[0], p_a[1], p_b[0], p_b[1])
                c.line(p_b[0], p_b[1], p_c[0], p_c[1])

            if handle_bar:
                hp, hpoly, _hbase = handle_bar
                hx = sum(pt[0] for pt in hpoly) / len(hpoly)
                hy = sum(pt[1] for pt in hpoly) / len(hpoly)
                px_h, py_h = to_pt(hx, hy)
                h_half = 1.2 * mm
                c.setStrokeColor(white if id(hp) in highlighted_ids else black)
                c.setLineWidth(max(1.1, line_w * 1.9))
                c.setLineCap(1)
                if clean_str(hp.get('ORIENT2')).upper() == 'H':
                    c.line(px_h - h_half, py_h, px_h + h_half, py_h)
                else:
                    c.line(px_h, py_h - h_half, px_h, py_h + h_half)
                c.setLineCap(0)
                c.setStrokeColor(black)

            hinge_seg = _find_hinge_segment(sash_bars, handle_bar, tname, napr, sx_min, sx_max, sy_min, sy_max)
            if hinge_seg:
                if is_door:
                    hinge_cnt = base3_hinges_per_door
                    if hinge_cnt <= 0 and open_info:
                        m = re.search(r'(\d+)\s*шт', open_info.get('name', '').lower())
                        if m:
                            hinge_cnt = max(2, int(m.group(1)))
                    if hinge_cnt <= 0:
                        hinge_cnt = 3
                else:
                    hinge_cnt = 2
                _pdf_draw_hinges(c, to_pt(*hinge_seg[0]), to_pt(*hinge_seg[1]), hinge_cnt, is_door=is_door)

        # 3. Значки и надписи заполнений (поверх линий открывания)
        for box_mm, kind, lbl in matched_infills:
            p_bl, p_tr = to_pt(box_mm[0], box_mm[1]), to_pt(box_mm[2], box_mm[3])
            _pdf_draw_infill_badge(c, p_bl[0], p_bl[1], p_tr[0], p_tr[1], kind, lbl)

        # 4. Габариты
        if show_dims:
            c.setFillColor(black)
            c.setFont(FONT_BOLD, 5.8)
            c.drawCentredString(x0 + draw_w / 2.0, y0 - 2.2 * mm, f"{round(w_mm):.0f}")
            c.saveState()
            c.translate(x0 - 0.9 * mm, y0 + draw_h / 2.0)
            c.rotate(90)
            c.drawCentredString(0, 0, f"{round(h_mm):.0f}")
            c.restoreState()

        return True
    finally:
        c.restoreState()


# ================= ЧТЕНИЕ ДАННЫХ ИЗ MYSQL (CCALC / WORKSHOP) =================
def _infer_gri(ptype, matname):
    m = clean_str(matname).lower()
    if 'порог' in m:
        return 'п'
    if 'штульп' in m:
        return 'ш'
    try:
        pt = int(ptype)
    except (ValueError, TypeError):
        pt = 0
    return {1: 'r', 2: 's', 3: '3'}.get(pt, '')


def _enrich_parts_from_workshop(cur_ws, parts):
    if not parts:
        return parts
    zaknums = sorted({clean_str(p.get('ZAKNUM')) for p in parts if clean_str(p.get('ZAKNUM'))})
    if not zaknums:
        return parts
    ph = ", ".join(["%s"] * len(zaknums))

    frn_map, tbl_map, list11_map = {}, {}, {}
    try:
        cur_ws.execute(
            f"SELECT ZAKNUM, KONID, NAME, TYPENAME, NAPRNAME FROM `{DST_DB}`.`CCALC_FRN` "
            f"WHERE ZAKNUM IN ({ph}) ORDER BY ZAKNUM, KONID, NAMEID DESC",
            tuple(zaknums),
        )
        for r in cur_ws.fetchall():
            frn_map[(clean_str(r.get('ZAKNUM')), r.get('KONID'))] = r
    except Exception:
        pass

    try:
        cur_ws.execute(
            f"SELECT ZAKNUM, KONID, "
            f"MIN(CASE WHEN MATNAME LIKE '%Уплотнение%' THEN MATCOLOR END) AS SEAL, "
            f"MIN(CASE WHEN MATNAME LIKE '%Штапик%' THEN MATNAME END) AS STAP "
            f"FROM `{DST_DB}`.`CCALC_TBL` WHERE ZAKNUM IN ({ph}) GROUP BY ZAKNUM, KONID",
            tuple(zaknums),
        )
        for r in cur_ws.fetchall():
            tbl_map[(clean_str(r.get('ZAKNUM')), r.get('KONID'))] = r
    except Exception:
        pass

    # Добираем дату отгрузки и машину из CCALC.LIST11, а также резервно фурнитуру/уплотнение/штапик из BASE8/BASE7
    frn_zaks_found = {k[0] for k in frn_map}
    tbl_zaks_found = {k[0] for k in tbl_map}
    missing_frn_zaks = [z for z in zaknums if z not in frn_zaks_found]
    missing_tbl_zaks = [z for z in zaknums if z not in tbl_zaks_found]

    conn_src = None
    try:
        conn_src = connect_db(SRC_DB)
        with conn_src.cursor(dictionary=True) as cur_src:
            try:
                cur_src.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST11`")
                cols11 = [r['Field'] for r in cur_src.fetchall()]
                cmap11 = {c.strip().lower(): c for c in cols11}
                c11_zak = (
                    cmap11.get('заказчи') or cmap11.get('заказчик')
                    or cmap11.get('заказ') or cmap11.get('zaknum')
                    or (cols11[0] if cols11 else None)
                )
                c11_d2 = cmap11.get('дата отгрузки')
                c11_car = cmap11.get('отливы') or cmap11.get('машина') or cmap11.get('номер машины')

                if c11_zak and (c11_d2 or c11_car):
                    sel_d2 = f"MAX(`{c11_d2}`)" if c11_d2 else "NULL"
                    sel_car = f"MAX(NULLIF(TRIM(CAST(`{c11_car}` AS CHAR)), ''))" if c11_car else "NULL"
                    cur_src.execute(
                        f"SELECT `{c11_zak}` AS ZAKNUM, {sel_d2} AS SHIP_DATE, {sel_car} AS MACHINE_NUM "
                        f"FROM `{SRC_DB}`.`LIST11` WHERE `{c11_zak}` IN ({ph}) GROUP BY `{c11_zak}`",
                        tuple(zaknums),
                    )
                    for r in cur_src.fetchall():
                        zk = clean_str(r.get('ZAKNUM'))
                        if zk:
                            list11_map[zk] = r
            except Exception:
                pass

            if missing_frn_zaks:
                try:
                    ph_f = ", ".join(["%s"] * len(missing_frn_zaks))
                    cur_src.execute(
                        f"SELECT ZAKNUM, KONID, KONNUM, NAME, TYPENAME, NAPRNAME "
                        f"FROM `{SRC_DB}`.`BASE8` WHERE ZAKNUM IN ({ph_f}) "
                        f"ORDER BY ZAKNUM, KONID, NAMEID DESC",
                        tuple(missing_frn_zaks),
                    )
                    for r in cur_src.fetchall():
                        kid = r.get('KONID') if r.get('KONID') is not None else r.get('KONNUM')
                        key = (clean_str(r.get('ZAKNUM')), kid)
                        frn_map[key] = r
                except Exception:
                    pass

            if missing_tbl_zaks:
                try:
                    ph_t = ", ".join(["%s"] * len(missing_tbl_zaks))
                    cur_src.execute(
                        f"SELECT ZAKNUM, COALESCE(KONID, KONNUM) AS KONID, "
                        f"MIN(CASE WHEN LOWER(COALESCE(MATNAME, '')) LIKE '%уплотн%' THEN MATCOLOR END) AS SEAL, "
                        f"MIN(CASE WHEN PROFILTYPE = 5 OR LOWER(COALESCE(MATNAME, '')) LIKE '%штапик%' THEN MATNAME END) AS STAP "
                        f"FROM `{SRC_DB}`.`BASE7` WHERE ZAKNUM IN ({ph_t}) "
                        f"GROUP BY ZAKNUM, COALESCE(KONID, KONNUM)",
                        tuple(missing_tbl_zaks),
                    )
                    for r in cur_src.fetchall():
                        key = (clean_str(r.get('ZAKNUM')), r.get('KONID'))
                        tbl_map[key] = r
                except Exception:
                    pass
    except Exception:
        pass
    finally:
        if conn_src:
            try:
                conn_src.close()
            except Exception:
                pass

    for p in parts:
        zk = clean_str(p.get('ZAKNUM'))
        key = (zk, p.get('KONID'))
        f, t, l11 = frn_map.get(key, {}), tbl_map.get(key, {}), list11_map.get(zk, {})
        p['FRN_NAME'] = f.get('NAME')
        p['FRN_TYPENAME'] = f.get('TYPENAME')
        p['FRN_NAPRNAME'] = f.get('NAPRNAME')
        p['SEAL_COLOR'] = t.get('SEAL')
        p['STAP_NAME'] = t.get('STAP')
        p['SHIP_DATE'] = l11.get('SHIP_DATE')
        p['MACHINE_NUM'] = l11.get('MACHINE_NUM')
    return parts


def fetch_orders_from_mysql():
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True) as cur:
            cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
            cols1 = [r['Field'] for r in cur.fetchall()]
            cmap1 = {c.strip().lower(): c for c in cols1}
            c1_zak = cmap1.get('заказчи') or cmap1.get('заказчик') or cols1[0]
            c1_zay, c1_d1, c1_rnum = cmap1.get('заявка'), cmap1.get('дата заявки'), cmap1.get('raskroi_num')

            cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST11`")
            cols11 = [r['Field'] for r in cur.fetchall()]
            cmap11 = {c.strip().lower(): c for c in cols11}
            c11_zak = cmap11.get('заказчи') or cmap11.get('заказчик') or cols11[0]
            c11_d2 = cmap11.get('дата отгрузки')

            sel_zay = f"t1.`{c1_zay}`" if c1_zay else "''"
            sel_d1 = f"t1.`{c1_d1}`" if c1_d1 else "NULL"
            sel_rnum = f"t1.`{c1_rnum}`" if c1_rnum else "NULL"
            sel_d2 = f"MAX(t2.`{c11_d2}`)" if c11_d2 else "NULL"

            cur.execute(f"""
                SELECT t1.`{c1_zak}` AS ZAKNUM, {sel_zay} AS ZAYAVKA,
                       {sel_rnum} AS RASKROI_NUM, {sel_d1} AS D1, {sel_d2} AS D2
                FROM `{SRC_DB}`.`LIST1` t1
                LEFT JOIN `{SRC_DB}`.`LIST11` t2 ON t1.`{c1_zak}` = t2.`{c11_zak}`
                WHERE t1.`{c1_zak}` IS NOT NULL AND TRIM(t1.`{c1_zak}`) != ''
                GROUP BY t1.`{c1_zak}`, {sel_zay}, {sel_rnum}, {sel_d1}
                ORDER BY D1 DESC
            """)
            rows = []
            for r in cur.fetchall():
                zk = clean_str(r.get('ZAKNUM'))
                if not zk:
                    continue
                rnum = clean_str(r.get('RASKROI_NUM'))
                if rnum.endswith('.0'):
                    rnum = rnum[:-2]
                if rnum == '0':
                    rnum = ''
                rows.append((
                    zk,
                    clean_str(r.get('ZAYAVKA')),
                    rnum,
                    format_date_obj(parse_db_date(r.get('D1'))),
                    format_date_obj(parse_db_date(r.get('D2'))),
                ))
            return rows
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_saved_raskrois_summary():
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True) as cur:
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'RASKROI'")
            if not cur.fetchone():
                return []
            cur.execute(f"""
                SELECT RASKROI_NUM, MAX(CREATED_AT) AS created_at,
                       GROUP_CONCAT(DISTINCT ZAKNUM ORDER BY ZAKNUM SEPARATOR ', ') AS zaks,
                       COUNT(DISTINCT BAR_INDEX) AS bars_cnt, COUNT(*) AS parts_cnt
                FROM `{SRC_DB}`.`RASKROI`
                GROUP BY RASKROI_NUM ORDER BY RASKROI_NUM DESC
            """)
            return cur.fetchall()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def _fetch_parts_from_src_base7(zaknums):
    """Резервная загрузка деталей напрямую из CCALC.BASE7 + BASE4, если заказа нет в workshop.CCALC."""
    if not zaknums:
        return []
    ph = ", ".join(["%s"] * len(zaknums))
    conn_src = None
    try:
        conn_src = connect_db(SRC_DB)
        with conn_src.cursor(dictionary=True) as cur_src:
            b4_prim = {}
            try:
                cur_src.execute(
                    f"SELECT ZAKNUM, COALESCE(KONID, KONNUM) AS KONID, MAX(PRIMPROIZV) AS PRIM "
                    f"FROM `{SRC_DB}`.`BASE4` WHERE ZAKNUM IN ({ph}) "
                    f"GROUP BY ZAKNUM, COALESCE(KONID, KONNUM)",
                    tuple(zaknums),
                )
                for b4 in cur_src.fetchall():
                    b4_prim[(clean_str(b4.get('ZAKNUM')), b4.get('KONID'))] = clean_str(b4.get('PRIM'))
            except Exception:
                pass

            cur_src.execute(
                f"SELECT ZAKNUM, KONNAME, NUMIZDELIE, BARCODE, BARCODEIZD, PROFILTYPE, "
                f"KONID, KONNUM, RAMAID, MATNAME, MATART, ELEMID, OBJID, MATCOLOR, "
                f"LENGTH, ZAKID, ANGLE_L, ANGLE_R, STAR, ORIENT, ORIENT2, "
                f"IMPOST, RUCHKA, ZAMOK, DUGA "
                f"FROM `{SRC_DB}`.`BASE7` "
                f"WHERE ZAKNUM IN ({ph}) "
                f"  AND PROFILTYPE IN (1, 2, 3) "
                f"  AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%уплотн%' "
                f"ORDER BY ZAKNUM, KONID, NUMIZDELIE, OBJID, ELEMID",
                tuple(zaknums),
            )
            result = []
            for r in cur_src.fetchall():
                zk = clean_str(r.get('ZAKNUM'))
                kid = r.get('KONID') if r.get('KONID') is not None else r.get('KONNUM')
                result.append({
                    'ZAKNUM': zk,
                    'KONNAME': r.get('KONNAME'),
                    'NUMIZDELIE': r.get('NUMIZDELIE'),
                    'DETAL': clean_str(r.get('BARCODE')),
                    'PRIMPROIZV': b4_prim.get((zk, kid), ''),
                    'BCI': clean_str(r.get('BARCODEIZD')),
                    'PROFILTYPE': r.get('PROFILTYPE'),
                    'KONID': kid,
                    'GRI': _infer_gri(r.get('PROFILTYPE'), r.get('MATNAME')),
                    'RAMAID': r.get('RAMAID'),
                    'MATNAME': r.get('MATNAME'),
                    'MATART': r.get('MATART'),
                    'ELEMID': r.get('ELEMID'),
                    'OBJID': r.get('OBJID'),
                    'MATCOLOR': r.get('MATCOLOR'),
                    'LENGTH': r.get('LENGTH'),
                    'ZAKID': r.get('ZAKID'),
                    'ANGLE_L': r.get('ANGLE_L'),
                    'ANGLE_R': r.get('ANGLE_R'),
                    'STAR': r.get('STAR'),
                    'ORIENT': r.get('ORIENT'),
                    'ORIENT2': r.get('ORIENT2'),
                    'IMPOST': r.get('IMPOST'),
                    'RUCHKA': r.get('RUCHKA'),
                    'ZAMOK': r.get('ZAMOK'),
                    'DUGA': r.get('DUGA'),
                })
            return result
    finally:
        if conn_src:
            try:
                conn_src.close()
            except Exception:
                pass


def fetch_parts(zaknums):
    z_list = [zaknums.strip()] if isinstance(zaknums, str) and zaknums.strip() else (
        [str(z).strip() for z in (zaknums or []) if str(z).strip()] if not isinstance(zaknums, str) else []
    )
    if not z_list:
        return []
    conn = None
    try:
        conn = connect_db(DST_DB)
        with conn.cursor(dictionary=True) as cur:
            ph = ", ".join(["%s"] * len(z_list))
            cur.execute(
                f"SELECT ZAKNUM, KONNAME, NUMIZDELIE, DETAL, PRIMPROIZV, BCI, PROFILTYPE, "
                f"KONID, GRI, RAMAID, MATNAME, MATART, ELEMID, OBJID, MATCOLOR, "
                f"LENGTH, ZAKID, ANGLE_L, ANGLE_R, STAR, ORIENT, ORIENT2, "
                f"IMPOST, RUCHKA, ZAMOK, DUGA "
                f"FROM `{DST_DB}`.`CCALC` WHERE ZAKNUM IN ({ph})",
                tuple(z_list),
            )
            parts = cur.fetchall()

            found_zaks = {clean_str(p.get('ZAKNUM')) for p in parts}
            missing_zaks = [z for z in z_list if z not in found_zaks]
            if missing_zaks:
                parts.extend(_fetch_parts_from_src_base7(missing_zaks))

            return _enrich_parts_from_workshop(cur, parts) if parts else []
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_parts_by_raskroi(raskroi_num):
    r_num = int(raskroi_num)
    conn_src = conn_dst = None
    try:
        conn_src = connect_db(SRC_DB)
        with conn_src.cursor(dictionary=True) as cur_src:
            cur_src.execute(
                f"SELECT * FROM `{SRC_DB}`.`RASKROI` WHERE `RASKROI_NUM` = %s ORDER BY `BAR_INDEX`, `id`",
                (r_num,),
            )
            rask_rows = cur_src.fetchall()
            if not rask_rows:
                return []

            zaknums = sorted({clean_str(r.get('ZAKNUM')) for r in rask_rows if clean_str(r.get('ZAKNUM'))})
            ph = ", ".join(["%s"] * len(zaknums))
            b7_by_bc, b7_by_key, b4_prim = {}, {}, {}

            if zaknums:
                cur_src.execute(
                    f"SELECT ZAKNUM, KONID, ELEMID, OBJID, RAMAID, BARCODE, "
                    f"ORIENT, ORIENT2, RUCHKA, ZAMOK, DUGA, PROFILTYPE, MATNAME, MATCOLOR, "
                    f"LENGTH, ANGLE_L, ANGLE_R FROM `{SRC_DB}`.`BASE7` "
                    f"WHERE ZAKNUM IN ({ph}) AND PROFILTYPE IN (1, 2, 3)",
                    tuple(zaknums),
                )
                for b7 in cur_src.fetchall():
                    zk, bc = clean_str(b7.get('ZAKNUM')), clean_str(b7.get('BARCODE'))
                    if bc:
                        b7_by_bc[(zk, bc)] = b7
                    b7_by_key[(zk, b7.get('KONID'), b7.get('ELEMID'))] = b7

                try:
                    cur_src.execute(
                        f"SELECT ZAKNUM, KONID, MAX(PRIMPROIZV) AS PRIM FROM `{SRC_DB}`.`BASE4` "
                        f"WHERE ZAKNUM IN ({ph}) GROUP BY ZAKNUM, KONID",
                        tuple(zaknums),
                    )
                    for b4 in cur_src.fetchall():
                        b4_prim[(clean_str(b4.get('ZAKNUM')), b4.get('KONID'))] = clean_str(b4.get('PRIM'))
                except Exception:
                    pass

        conn_dst = connect_db(DST_DB)
        with conn_dst.cursor(dictionary=True) as cur_dst:
            ws_by_detal, ws_by_key = {}, {}
            if zaknums:
                cur_dst.execute(
                    f"SELECT ZAKNUM, KONNAME, NUMIZDELIE, DETAL, PRIMPROIZV, BCI, PROFILTYPE, "
                    f"KONID, GRI, RAMAID, MATNAME, MATART, ELEMID, OBJID, MATCOLOR, "
                    f"LENGTH, ZAKID, ANGLE_L, ANGLE_R, STAR, ORIENT, ORIENT2, "
                    f"IMPOST, RUCHKA, ZAMOK, DUGA FROM `{DST_DB}`.`CCALC` WHERE ZAKNUM IN ({ph})",
                    tuple(zaknums),
                )
                for w in cur_dst.fetchall():
                    zk, det = clean_str(w.get('ZAKNUM')), clean_str(w.get('DETAL'))
                    if det:
                        ws_by_detal[(zk, det)] = w
                    ws_by_key[(zk, w.get('KONID'), w.get('ELEMID'))] = w

            result = []
            for r in rask_rows:
                zk = clean_str(r.get('ZAKNUM'))
                kid = r.get('KONID') if r.get('KONID') is not None else r.get('KONNUM')
                el, bc = r.get('ELEMID'), clean_str(r.get('BARCODE'))

                ws = (ws_by_detal.get((zk, bc)) if bc else None) or ws_by_key.get((zk, kid, el))
                b7 = (b7_by_bc.get((zk, bc)) if bc else None) or b7_by_key.get((zk, kid, el)) or {}

                if ws:
                    rec = dict(ws)
                else:
                    rec = {
                        'ZAKNUM': zk, 'KONID': kid, 'OBJID': r.get('OBJID') or b7.get('OBJID'),
                        'ELEMID': el, 'RAMAID': r.get('RAMAID') or b7.get('RAMAID'), 'DETAL': bc,
                        'PROFILTYPE': r.get('PROFILTYPE') or b7.get('PROFILTYPE'),
                        'GRI': _infer_gri(r.get('PROFILTYPE'), r.get('MATNAME')),
                        'MATART': r.get('MATART'), 'MATNAME': r.get('MATNAME') or b7.get('MATNAME'),
                        'MATCOLOR': r.get('MATCOLOR') or b7.get('MATCOLOR'),
                        'LENGTH': r.get('PART_LENGTH') or b7.get('LENGTH') or 0,
                        'ANGLE_L': r.get('ANGLE_L') if r.get('ANGLE_L') is not None else (b7.get('ANGLE_L') or 45),
                        'ANGLE_R': r.get('ANGLE_R') if r.get('ANGLE_R') is not None else (b7.get('ANGLE_R') or 45),
                        'ORIENT': b7.get('ORIENT'), 'ORIENT2': b7.get('ORIENT2'),
                        'RUCHKA': b7.get('RUCHKA'), 'ZAMOK': b7.get('ZAMOK'), 'DUGA': b7.get('DUGA'),
                        'PRIMPROIZV': b4_prim.get((zk, kid), ''),
                    }
                rec['BAR_INDEX'] = r.get('BAR_INDEX')
                rec['BAR_MULTIPLIER'] = r.get('BAR_MULTIPLIER')
                if not rec.get('GRI'):
                    rec['GRI'] = _infer_gri(rec.get('PROFILTYPE'), rec.get('MATNAME'))
                result.append(rec)

            return _enrich_parts_from_workshop(cur_dst, result)
    finally:
        for cn in (conn_src, conn_dst):
            if cn:
                try:
                    cn.close()
                except Exception:
                    pass


# ================= СОРТИРОВКА, QR И СБОРКА PDF =================
def sort_for_print(parts, keep_raskroi_order=False):
    allowed = {'r', 's', '3', 'п', 'ш', 'w', 't', 'т'}
    gri_of = lambda p: str(p.get('GRI') or '').strip().lower()

    def to_int(v):
        s = str(v if v is not None else '').strip()
        return int(s) if s.isdigit() else 10**9

    filtered = [
        p for p in parts
        if gri_of(p) in allowed
        or 'штульп' in str(p.get('MATNAME') or '').lower()
        or 'порог' in str(p.get('MATNAME') or '').lower()
    ]
    if keep_raskroi_order:
        return [('РАСКРОЙ', filtered)] if filtered else []

    def sort_rs(items):
        pre = sorted(
            items,
            key=lambda p: (
                str(p.get('ZAKNUM') or ''),
                to_int(p.get('KONID')),
                to_int(p.get('OBJID')),
                to_int(p.get('NUMIZDELIE')),
                ORIENT_ORDER.get(str(p.get('ORIENT') or '').strip().upper(), 99),
                to_int(p.get('ELEMID')),
                str(p.get('DETAL') or ''),
            ),
        )

        obj_needs_slot = {}
        seen_izd = set()
        for p in pre:
            ok = (str(p.get('ZAKNUM') or ''), to_int(p.get('KONID')), to_int(p.get('OBJID')))
            izd_raw = p.get('NUMIZDELIE')
            ek = (ok, str(p.get('ORIENT') or '').strip().upper(), to_int(p.get('ELEMID')), to_int(izd_raw))
            if izd_raw in (None, '', '\\N') or ek in seen_izd:
                obj_needs_slot[ok] = True
            seen_izd.add(ek)

        slot_cnt = {}
        decorated = []
        for idx, p in enumerate(pre):
            zk = str(p.get('ZAKNUM') or '')
            kid = to_int(p.get('KONID'))
            oid = to_int(p.get('OBJID'))
            ok = (zk, kid, oid)
            orient_s = str(p.get('ORIENT') or '').strip().upper()
            el = to_int(p.get('ELEMID'))
            sk = (ok, orient_s, el)
            slot = slot_cnt.get(sk, 0)
            slot_cnt[sk] = slot + 1

            copy_key = (
                (slot, to_int(p.get('NUMIZDELIE')))
                if obj_needs_slot.get(ok)
                else (to_int(p.get('NUMIZDELIE')), slot)
            )
            decorated.append((
                (zk, kid, oid, copy_key, ORIENT_ORDER.get(orient_s, 99), el, str(p.get('DETAL') or ''), idx),
                p,
            ))

        decorated.sort(key=lambda x: x[0])
        return [p for _, p in decorated]

    groups = [
        ('РАМЫ',    sort_rs([p for p in filtered if gri_of(p) == 'r'])),
        ('СТВОРКИ', sort_rs([p for p in filtered if gri_of(p) == 's'])),
        ('ИМПОСТА', [p for p in filtered if gri_of(p) == '3']),
        ('ШТУЛЬПЫ', [p for p in filtered if gri_of(p) not in ('r', 's', '3', 'п')]),
        ('ПОРОГИ',  [p for p in filtered if gri_of(p) == 'п']),
    ]
    return [(n, lst) for n, lst in groups if lst]


@lru_cache(maxsize=300)
def get_qr_reader(data):
    if not data or qrcode is None or ImageReader is None:
        return None
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=10, border=1)
    qr.add_data(str(data))
    qr.make(fit=True)
    buf = io.BytesIO()
    qr.make_image(fill_color='black', back_color='white').convert('RGB').save(buf, format='PNG')
    buf.seek(0)
    return ImageReader(buf)


def clean_color(v):
    s = str(v or '').strip().lstrip('#')
    return re.sub(r'\s+', ' ', re.sub(r'\(.*?\)', '', s)).strip()


def _format_ship_date_short(val):
    dt = parse_db_date(val)
    if dt:
        return dt.strftime('%d.%m.%y')
    s = clean_str(val)
    m = re.match(r'^(\d{2}\.\d{2})\.\d{2}(\d{2})$', s)
    if m:
        return f"{m.group(1)}.{m.group(2)}"
    return s


def _format_machine_num(val):
    s = clean_str(val)
    if not s or s == '0':
        return ''
    if re.fullmatch(r'\d+\.0+', s):
        s = s.split('.', 1)[0]
    if s == '0':
        return ''
    if re.fullmatch(r'\d+[A-Za-zА-Яа-яЁё]?', s):
        return f"М:{s}"
    return s


def wrap_text(c, text, font, size, max_w, max_lines=3):
    words = str(text or '').split()
    if not words:
        return []
    lines, cur = [], ''
    for w in words:
        trial = f"{cur} {w}".strip()
        if c.stringWidth(trial, font, size) <= max_w:
            cur = trial
        else:
            if cur:
                lines.append(cur)
                if len(lines) >= max_lines:
                    cur = w
                    break
            cur = w
    if cur and len(lines) < max_lines:
        lines.append(cur)
    elif cur and len(lines) == max_lines:
        tail = lines[-1]
        while tail and c.stringWidth(tail + '…', font, size) > max_w:
            tail = tail[:-1]
        lines[-1] = (tail + '…') if tail else '…'
    return lines[:max_lines]


def draw_label(c, rec, cfg=None, geom_cache=None):
    L = cfg or LAYOUT
    lw, lh = L['label_w'] * mm, L['label_h'] * mm
    left_x, txt_x = L['left_x'] * mm, L['txt_x'] * mm
    qr_x, qr_y, qr_sz = L['qr_x'] * mm, L['qr_y'] * mm, L['qr_size'] * mm
    img_right = L['img_right_edge'] * mm

    c.setStrokeColor(black)
    c.setFillColor(black)
    c.setLineWidth(float(L.get('stroke_w', 1.2)))

    # --- ВЕКТОРНЫЙ ЭСКИЗ КОНСТРУКЦИИ ---
    geom_data = (geom_cache or {}).get((clean_str(rec.get('ZAKNUM')), rec.get('KONID')))
    if not (geom_data and draw_vector_sketch(c, geom_data, L, current_rec=rec)):
        box_w = min(float(L.get('img_max_w', 30.0)), 30.0) * mm
        c.rect(img_right - box_w, 1 * mm, box_w, lh - 2 * mm)
        c.setFont(FONT_BOLD, L['sz_nofile'])
        c.drawCentredString(img_right - box_w / 2, lh / 2, 'нет геометрии')

    # --- QR-КОД И ШТРИХ-КОД ДЕТАЛИ ---
    c.setStrokeColor(black)
    c.setFillColor(black)
    c.setLineWidth(float(L.get('stroke_w', 1.2)))

    bc_val = str(rec.get('DETAL') or '')
    qr_reader = get_qr_reader(bc_val)
    if qr_reader:
        c.drawImage(qr_reader, qr_x, qr_y, width=qr_sz, height=qr_sz, preserveAspectRatio=True, mask='auto')
    else:
        c.rect(qr_x, qr_y, qr_sz, qr_sz)

    if bc_val:
        c.setFont(FONT_BOLD, L['sz_qr_val'])
        c.drawString(qr_x, L['detal_y'] * mm, bc_val)

    # --- ТЕКСТОВЫЕ ПОЛЯ ЭТИКЕТКИ ---
    zak = str(rec.get('ZAKNUM') or '')
    c.setFont(FONT_BOLD, L['sz_zaknum'])
    c.drawString(left_x, L['y_l1'] * mm, zak)
    zak_w = c.stringWidth(zak, FONT_BOLD, L['sz_zaknum'])

    gri = str(rec.get('GRI') or '').strip().lower()
    letter = str((rec.get('ORIENT2') if gri == '3' else rec.get('ORIENT')) or '').strip()
    role = (
        f"K{rec.get('KONID') or ''}.{rec.get('OBJID') or ''}"
        + (f" {letter}" if letter else "")
        + ('Рчк' if _is_truthy_flag(rec.get('RUCHKA')) else '')
    )
    c.setFont(FONT_BOLD, L['sz_role'])
    c.drawString(left_x + zak_w + c.stringWidth(' ', FONT_BOLD, L['sz_role']), L['y_l1'] * mm, role)

    matname = shorten_text(rec.get('MATNAME'))
    c.setFont(FONT_BOLD, L['sz_matname'])
    c.drawString(left_x, L['y_l2'] * mm, matname)
    color_txt = shorten_text(clean_color(rec.get('MATCOLOR')))
    if color_txt:
        mat_w = c.stringWidth(matname + ' ', FONT_BOLD, L['sz_matname'])
        c.setFont(FONT_BOLD, L['sz_color'])
        c.drawString(left_x + mat_w, L['y_l2'] * mm, color_txt)

    l_str = f"L:{int(round(float(rec.get('LENGTH') or 0)))}"
    angles = f"{int(round(float(rec.get('ANGLE_L') or 0)))}° {int(round(float(rec.get('ANGLE_R') or 0)))}°"
    c.setFont(FONT_BOLD, L['sz_length'])
    c.drawString(txt_x, L['y_l3'] * mm, l_str)
    l_w = c.stringWidth(l_str + '  ', FONT_BOLD, L['sz_length'])
    c.setFont(FONT_BOLD, L['sz_angles'])
    c.drawString(txt_x + l_w, L['y_l3'] * mm, angles)

    t_frn, n_frn = (rec.get('FRN_TYPENAME') or '').strip(), (rec.get('FRN_NAPRNAME') or '').strip()
    orient = f"{t_frn} – {n_frn}" if (t_frn and n_frn) else (t_frn or n_frn)
    frn_max_w = L['frn_max_w'] * mm

    c.setFont(FONT_BOLD, L['sz_frn'])
    lines = wrap_text(c, shorten_text(rec.get('FRN_NAME')), FONT_BOLD, L['sz_frn'], frn_max_w, int(L['frn_max_lines']))
    y_pos = [L['y_l4'] * mm, L['y_l4b'] * mm, L['y_l4c'] * mm]
    last_x, last_y = txt_x, y_pos[0]

    for i, ln in enumerate(lines[:len(y_pos)]):
        c.drawString(txt_x, y_pos[i], ln)
        last_x = txt_x + c.stringWidth(ln, FONT_BOLD, L['sz_frn'])
        last_y = y_pos[i]

    if orient:
        sz_or = L['sz_frn'] + 2
        c.setFont(FONT_BOLD, sz_or)
        gap = c.stringWidth('  ', FONT_BOLD, sz_or)
        if last_x + gap + c.stringWidth(orient, FONT_BOLD, sz_or) < txt_x + frn_max_w:
            c.drawString(last_x + gap, last_y, orient)
        else:
            y_or = y_pos[len(lines)] if len(lines) < len(y_pos) else y_pos[-1] - 3 * mm
            c.drawString(txt_x, y_or, orient)

    seal = clean_color(rec.get('SEAL_COLOR'))
    raw_stap = (rec.get('STAP_NAME') or '').strip()
    l7 = ([f"У: {seal}"] if seal else []) + ([f"Ш: {shorten_text(raw_stap)}".strip()] if raw_stap else [])
    if l7:
        c.setFont(FONT_BOLD, L['sz_seal'])
        c.drawString(txt_x, L['y_l7'] * mm, "  ".join(l7))

    # Подготовка строки «Дата отгрузки + Машина» (из LIST11)
    ship_line = ''
    ship_x = ship_y = ship_w = 0.0
    sz_ship = int(L.get('sz_ship', 12))
    if bool(int(L.get('ship_show', 1))):
        ship_date_str = _format_ship_date_short(rec.get('SHIP_DATE'))
        car_str = _format_machine_num(rec.get('MACHINE_NUM'))
        if zak == 'DEMO-123' and not ship_date_str and not car_str:
            ship_date_str, car_str = '15.12.26', 'М:5'
        ship_line = "  ".join(p for p in (ship_date_str, car_str) if p)
        if ship_line:
            ship_rx = float(L.get('ship_right_x', 99.0)) * mm
            ship_y = float(L.get('ship_y', 1.5)) * mm
            ship_w = c.stringWidth(ship_line, FONT_BOLD, sz_ship)
            ship_x = max(left_x, ship_rx - ship_w)

    prim = shorten_text(rec.get('PRIMPROIZV'))
    if prim:
        prim_max_w = lw - 1.5 * mm - txt_x
        if ship_line and ship_y <= max(L['y_l8'], L['y_l8b']) * mm + 1.5 * mm and ship_x > txt_x + 20.0 * mm:
            prim_max_w = min(prim_max_w, ship_x - 1.5 * mm - txt_x)
        c.setFont(FONT_BOLD, L['sz_prim'])
        p_lines = wrap_text(c, prim, FONT_BOLD, L['sz_prim'], prim_max_w, int(L['prim_max_lines']))
        for idx, y_key in enumerate(('y_l8', 'y_l8b')):
            if idx < len(p_lines):
                c.drawString(txt_x, L[y_key] * mm, p_lines[idx])

    # --- ДАТА ОТГРУЗКИ И НОМЕР МАШИНЫ (ПОВЕРХ ЭСКИЗА В ПРАВОМ НИЖНЕМ УГЛУ) ---
    if ship_line:
        if bool(int(L.get('ship_bg', 1))):
            pad_x = 0.8 * mm
            pad_b = 0.45 * mm
            pad_t = 0.45 * mm
            c.saveState()
            try:
                c.setFillColor(white)
                c.setStrokeColor(white)
                c.rect(
                    ship_x - pad_x,
                    ship_y - pad_b,
                    ship_w + 2.0 * pad_x,
                    sz_ship * 0.78 + pad_b + pad_t,
                    stroke=0,
                    fill=1,
                )
            finally:
                c.restoreState()

        c.setFillColor(black)
        c.setFont(FONT_BOLD, sz_ship)
        c.drawString(ship_x, ship_y, ship_line)


def build_pdf_to(target, title_tag, parts, keep_raskroi_order=False, geom_cache=None):
    register_fonts()
    if geom_cache is None:
        geom_cache = fetch_geometries_for_parts(parts)

    c = Canvas(target, pagesize=(LAYOUT['label_w'] * mm, LAYOUT['label_h'] * mm))
    c.setTitle(f'{VERSION} — Этикетки {title_tag}')
    for _, items in sort_for_print(parts, keep_raskroi_order=keep_raskroi_order):
        for rec in items:
            try:
                draw_label(c, rec, geom_cache=geom_cache)
            except Exception as e:
                print(f"⚠ Ошибка отрисовки {rec.get('DETAL')}: {e}")
            finally:
                c.showPage()
    c.save()


def build_pdf_bytes(title_tag, parts, keep_raskroi_order=False, geom_cache=None):
    buf = io.BytesIO()
    build_pdf_to(buf, title_tag, parts, keep_raskroi_order=keep_raskroi_order, geom_cache=geom_cache)
    buf.seek(0)
    return buf


# ================= ПРИНТЕРЫ И ПРЯМАЯ GDI-ПЕЧАТЬ =================
def list_printers():
    if sys.platform == 'win32':
        try:
            import win32print
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            return sorted({p[2] for p in win32print.EnumPrinters(flags)})
        except Exception:
            return []
    try:
        import subprocess
        out = subprocess.check_output(['lpstat', '-a'], text=True, stderr=subprocess.DEVNULL, timeout=3)
        return sorted({line.split()[0] for line in out.splitlines() if line.strip()})
    except Exception:
        return []


def print_pdf_gdi_windows(pdf_path, printer_name=None, page_indices=None,
                          offset_x_mm=0.0, offset_y_mm=0.0):
    if pdfium is None or Image is None:
        return False
    import win32print
    import win32ui
    import win32con
    from PIL import ImageWin

    target_printer = (printer_name or '').strip() or win32print.GetDefaultPrinter()
    if not target_printer:
        return False

    pdf = pdfium.PdfDocument(str(pdf_path))
    hdc = None
    doc_started = False
    try:
        total_pages = len(pdf)
        if total_pages == 0:
            return False
        indices = list(range(total_pages)) if page_indices is None else [i for i in page_indices if 0 <= i < total_pages]
        if not indices:
            return False

        hdc = win32ui.CreateDC()
        hdc.CreatePrinterDC(target_printer)
        horz_res = hdc.GetDeviceCaps(win32con.HORZRES)
        vert_res = hdc.GetDeviceCaps(win32con.VERTRES)
        dpi_x = hdc.GetDeviceCaps(win32con.LOGPIXELSX) or 203
        dpi_y = hdc.GetDeviceCaps(win32con.LOGPIXELSY) or 203
        if horz_res <= 0 or vert_res <= 0:
            return False

        render_scale = max(dpi_x, dpi_y, 300) / 72.0
        off_x_px = int(round((float(offset_x_mm or 0.0) / 25.4) * dpi_x))
        off_y_px = int(round((float(offset_y_mm or 0.0) / 25.4) * dpi_y))

        hdc.StartDoc(f"ERP Labels ({Path(pdf_path).name})")
        doc_started = True

        for idx in indices:
            pil_img = pdf[idx].render(scale=render_scale).to_pil()
            pw, ph = pil_img.size
            if (pw > ph and horz_res < vert_res) or (pw < ph and horz_res > vert_res):
                pil_img = pil_img.rotate(90, expand=True)
                pw, ph = pil_img.size

            fit_scale = min(horz_res / float(pw), vert_res / float(ph))
            dst_w = max(1, int(round(pw * fit_scale)))
            dst_h = max(1, int(round(ph * fit_scale)))
            dst_x = (horz_res - dst_w) // 2 + off_x_px
            dst_y = (vert_res - dst_h) // 2 + off_y_px

            gray = pil_img.convert('L')
            if gray.size != (dst_w, dst_h):
                gray = gray.resize((dst_w, dst_h), Image.LANCZOS)
            bw_rgb = gray.point(lambda p: 0 if p < 215 else 255, mode='L').convert('RGB')

            hdc.StartPage()
            ImageWin.Dib(bw_rgb).draw(hdc.GetHandleOutput(), (dst_x, dst_y, dst_x + dst_w, dst_y + dst_h))
            hdc.EndPage()

        hdc.EndDoc()
        doc_started = False
        return True
    except Exception as e:
        print(f"⚠ Ошибка прямой GDI-печати ({target_printer}): {e}")
        if hdc and doc_started:
            try:
                hdc.AbortDoc()
            except Exception:
                pass
        return False
    finally:
        try:
            pdf.close()
        except Exception:
            pass
        if hdc:
            try:
                hdc.DeleteDC()
            except Exception:
                pass


def _export_reordered_pdf(pdf_path, page_indices):
    src = pdfium.PdfDocument(str(pdf_path))
    dst = pdfium.PdfDocument.new()
    try:
        dst.import_pages(src, page_indices)
        out = Path(tempfile.gettempdir()) / f"print_{uuid.uuid4().hex[:6]}.pdf"
        dst.save(str(out))
        return out
    finally:
        dst.close()
        src.close()


def print_to_printer(pdf_path, printer_name=None, page_indices=None):
    pdf_path = str(pdf_path)
    if sys.platform == 'win32':
        if print_pdf_gdi_windows(
            pdf_path, printer_name=printer_name, page_indices=page_indices,
            offset_x_mm=float(LAYOUT.get('print_offset_x', 0.0)),
            offset_y_mm=float(LAYOUT.get('print_offset_y', 0.0)),
        ):
            return True
        target_pdf = str(_export_reordered_pdf(pdf_path, page_indices)) if page_indices is not None else pdf_path
        if printer_name:
            try:
                import win32api
                win32api.ShellExecute(0, 'printto', target_pdf, f'"{printer_name}"', '.', 0)
                return True
            except Exception:
                pass
        try:
            os.startfile(target_pdf, 'print')
            return True
        except Exception:
            return False

    try:
        import subprocess
        target_pdf = str(_export_reordered_pdf(pdf_path, page_indices)) if page_indices is not None else pdf_path
        cmd = ['lp', '-o', 'fit-to-page']
        if printer_name:
            cmd.extend(['-d', printer_name])
        cmd.append(target_pdf)
        subprocess.Popen(cmd)
        return True
    except Exception:
        return False


# ================= ДИАЛОГИ: РЕДАКТОР МАКЕТА И ВЫБОР ЗАКАЗА =================
_picker_state = {'zak': '', 'zay': '', 'rnum': '', 'd1': '', 'd2': '', 'sort_col': 'd1', 'sort_rev': True}


class LayoutEditorWindow:
    def __init__(self, parent, on_change):
        self.on_change = on_change
        self.win = tk.Toplevel(parent)
        self.win.title(f'{VERSION} — Редактор макета и печати')
        self.win.geometry('490x720')
        self.win.transient(parent)

        mid = ttk.Frame(self.win)
        mid.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(mid, highlightthickness=0)
        sb = ttk.Scrollbar(mid, orient='vertical', command=canvas.yview)
        self.frame = ttk.Frame(canvas, padding=10)
        self.frame.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.create_window((0, 0), window=self.frame, anchor='nw')
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        self.vars = {}
        for row, (key, title) in enumerate(LAYOUT_LABELS.items()):
            ttk.Label(self.frame, text=title).grid(row=row, column=0, sticky='w', pady=2, padx=4)
            var = tk.DoubleVar(value=float(LAYOUT[key]))
            self.vars[key] = var
            if key in ('vec_line_w', 'vec_open_line_w'):
                from_, to_, step = 0.2, 2.5, 0.05
            elif key in ('print_offset_x', 'print_offset_y'):
                from_, to_, step = -10.0, 10.0, 0.5
            elif key in ('vec_show_dims', 'vec_highlight_part', 'vec_show_infill', 'ship_show', 'ship_bg'):
                from_, to_, step = 0.0, 1.0, 1.0
            elif key in INT_KEYS:
                from_, to_, step = 1.0, 100.0, 1.0
            else:
                from_, to_, step = 0.0, 200.0, 0.5

            sp = ttk.Spinbox(
                self.frame, from_=from_, to=to_, increment=step,
                textvariable=var, width=10, command=self.apply_live
            )
            sp.grid(row=row, column=1, sticky='e', pady=2, padx=4)
            sp.bind('<Return>', lambda e: self.apply_live())

        bar = ttk.Frame(self.win, padding=8)
        bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(bar, text='💾 Сохранить в JSON', command=self.save).pack(side=tk.LEFT, padx=4)
        ttk.Button(bar, text='🔄 Сброс', command=self.reset).pack(side=tk.LEFT, padx=4)
        ttk.Button(bar, text='Применить', command=self.apply_live).pack(side=tk.RIGHT, padx=4)

    def apply_live(self):
        for k, var in self.vars.items():
            try:
                v = var.get()
                LAYOUT[k] = int(v) if k in INT_KEYS else round(float(v), 2)
            except tk.TclError:
                pass
        self.on_change()

    def save(self):
        self.apply_live()
        save_layout()
        messagebox.showinfo('Сохранено', f'Макет сохранен в {LAYOUT_FILE.name}', parent=self.win)

    def reset(self):
        LAYOUT.update(DEFAULT_LAYOUT)
        for k, var in self.vars.items():
            var.set(LAYOUT[k])
        self.on_change()


class OrderPickerWindow:
    def __init__(self, parent, on_select):
        self.on_select = on_select
        self.win = tk.Toplevel(parent)
        self.win.title('Выбор заказа из БД (CCALC.LIST1 / LIST11)')
        self.win.geometry('880x600')
        self.win.transient(parent)
        self.win.grab_set()

        top = ttk.Frame(self.win, padding=6)
        top.pack(side=tk.TOP, fill=tk.X)
        ttk.Button(top, text='📋 Вставить в поиск', command=self.paste_search).pack(side=tk.LEFT, padx=4)
        ttk.Button(top, text='✕ Сбросить фильтры', command=self.clear_filters).pack(side=tk.LEFT, padx=4)
        ttk.Button(top, text='🔄 Обновить БД', command=self.load).pack(side=tk.RIGHT)

        self.search_var = tk.StringVar(value=_picker_state['zak'])
        self.zayavka_var = tk.StringVar(value=_picker_state['zay'])
        self.rnum_var = tk.StringVar(value=_picker_state['rnum'])
        self.date_req_var = tk.StringVar(value=_picker_state['d1'])
        self.date_ship_var = tk.StringVar(value=_picker_state['d2'])
        for v in (self.search_var, self.zayavka_var, self.rnum_var, self.date_req_var, self.date_ship_var):
            v.trace_add('write', self.on_filter_change)

        table_container = ttk.Frame(self.win)
        table_container.pack(fill=tk.BOTH, expand=True, padx=6, pady=(0, 6))

        filter_frame = ttk.Frame(table_container)
        filter_frame.pack(fill=tk.X, side=tk.TOP)
        for col_i, w in enumerate((210, 110, 90, 110, 110)):
            filter_frame.columnconfigure(col_i, weight=w)
        filter_frame.columnconfigure(5, weight=0)

        ttk.Entry(filter_frame, textvariable=self.search_var).grid(row=0, column=0, sticky='ew', padx=(0, 1))
        ttk.Entry(filter_frame, textvariable=self.zayavka_var).grid(row=0, column=1, sticky='ew', padx=1)
        ttk.Entry(filter_frame, textvariable=self.rnum_var).grid(row=0, column=2, sticky='ew', padx=1)
        ttk.Entry(filter_frame, textvariable=self.date_req_var).grid(row=0, column=3, sticky='ew', padx=1)
        ttk.Entry(filter_frame, textvariable=self.date_ship_var).grid(row=0, column=4, sticky='ew', padx=1)
        ttk.Frame(filter_frame, width=18).grid(row=0, column=5)

        self.cols_info = (
            ('zaknum',  'Заказ (ZAKNUM)', 210), ('zayavka', 'Заявка', 110),
            ('rnum',    '№ Раскроя', 90), ('d1', 'Дата заявки', 110), ('d2', 'Дата отгрузки', 110),
        )
        self.tree = ttk.Treeview(table_container, columns=[c[0] for c in self.cols_info], show='headings')
        for col, text, w in self.cols_info:
            self.tree.heading(col, text=text, command=lambda c=col: self.sort_column(c))
            self.tree.column(col, width=w, stretch=True)

        sb = ttk.Scrollbar(table_container, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind('<Double-1>', lambda e: self.pick())
        self.tree.bind('<Return>', lambda e: self.pick())

        bar = ttk.Frame(self.win, padding=6)
        bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(bar, text='Выбрать заказ', command=self.pick).pack(side=tk.LEFT)
        ttk.Button(bar, text='📄 Копировать номер', command=self.copy_selected).pack(side=tk.LEFT, padx=6)

        self.rows_all = []
        self.load()

    def clear_filters(self):
        for v in (self.search_var, self.zayavka_var, self.rnum_var, self.date_req_var, self.date_ship_var):
            v.set('')

    def on_filter_change(self, *args):
        _picker_state['zak'] = self.search_var.get()
        _picker_state['zay'] = self.zayavka_var.get()
        _picker_state['rnum'] = self.rnum_var.get()
        _picker_state['d1'] = self.date_req_var.get()
        _picker_state['d2'] = self.date_ship_var.get()
        self.filter_and_sort_rows()

    def sort_column(self, col):
        if _picker_state['sort_col'] == col:
            _picker_state['sort_rev'] = not _picker_state['sort_rev']
        else:
            _picker_state['sort_col'] = col
            _picker_state['sort_rev'] = False
        self.filter_and_sort_rows()

    def update_headings(self):
        for col, text, _ in self.cols_info:
            arrow = (" ▼" if _picker_state['sort_rev'] else " ▲") if _picker_state['sort_col'] == col else ""
            self.tree.heading(col, text=text + arrow)

    def paste_search(self):
        try:
            self.search_var.set(self.win.clipboard_get().strip())
        except tk.TclError:
            pass

    def copy_selected(self):
        sel = self.tree.selection()
        if sel:
            self.win.clipboard_clear()
            self.win.clipboard_append(self.tree.item(sel[0], 'values')[0])

    def load(self):
        try:
            self.rows_all = fetch_orders_from_mysql()
            self.filter_and_sort_rows()
        except Exception as e:
            messagebox.showerror('Ошибка БД', f'Не удалось загрузить заказы из {SRC_DB}:\n{e}', parent=self.win)

    def filter_and_sort_rows(self):
        q_zak, q_zay = _picker_state['zak'].strip().lower(), _picker_state['zay'].strip().lower()
        q_rnum, q_d1, q_d2 = _picker_state['rnum'].strip().lower(), _picker_state['d1'].strip().lower(), _picker_state['d2'].strip().lower()

        filtered = [
            r for r in self.rows_all
            if (not q_zak or q_zak in r[0].lower())
            and (not q_zay or q_zay in r[1].lower())
            and (not q_rnum or q_rnum in r[2].lower())
            and (not q_d1 or q_d1 in r[3].lower())
            and (not q_d2 or q_d2 in r[4].lower())
        ]

        rev = _picker_state['sort_rev']
        col_idx = {'zaknum': 0, 'zayavka': 1, 'rnum': 2, 'd1': 3, 'd2': 4}[_picker_state['sort_col']]

        def sort_key(row):
            val = row[col_idx]
            if col_idx in (3, 4):
                try:
                    return datetime.strptime(val, '%d.%m.%Y')
                except ValueError:
                    return datetime.min if not rev else datetime.max
            if col_idx == 2:
                return int(val) if val.isdigit() else (-1 if not rev else 10**9)
            return val.lower()

        filtered.sort(key=sort_key, reverse=rev)
        self.tree.delete(*self.tree.get_children())
        for r in filtered:
            self.tree.insert('', 'end', values=r)
        self.update_headings()

    def pick(self):
        sel = self.tree.selection()
        if sel:
            self.on_select(self.tree.item(sel[0], 'values')[0])
            self.win.destroy()


def run_cli(zaknum, out_path):
    parts = fetch_parts(zaknum)
    if not parts:
        print(f"По заказу {zaknum} деталей не найдено.")
        return
    build_pdf_to(str(out_path), zaknum, parts)
    print(f"Сохранено: {out_path}")


def main():
    load_layout()
    ap = argparse.ArgumentParser()
    ap.add_argument('--zaknum')
    ap.add_argument('--out')
    args = ap.parse_args()

    if args.zaknum:
        run_cli(args.zaknum, args.out or f'labels_{args.zaknum}.pdf')
    else:
        from screen_shop_tasks import ShopTasksFrame
        root = tk.Tk()
        root.title(f'{VERSION} — Задания в цех')
        root.geometry('1320x820')
        frame = ShopTasksFrame(root)
        frame.pack(fill=tk.BOTH, expand=True)
        frame.on_activate()
        root.mainloop()


if __name__ == '__main__':
    main()