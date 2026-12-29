# -*- coding: utf-8 -*-
"""
Модуль 14: construction_preview.py (v2.5)
Векторный рендерер конструкций ПВХ на tk.Canvas напрямую из CCALC.BASE7 / BASE8 / BASE4 / BASE3 / BASE6 / BASE10.
  - Маленькие квадратные эскизы (compact=True): внешние габариты Ш и В, краткие коды заполнения,
    заливка рамы, створки и импоста бледным цветом по цвету профиля (как на больших чертежах),
    у вертикальных оконных петель ширина уменьшена в 1.5 раза.
  - Заказы без эскизов окон/дверей (ПКМ в окне «Заказы» / «Сводная»):
      * автоматический анализ BASE10 (москитные сетки с габаритами L × H и размерами пиления),
        BASE7 (подоконники, отливы/козырьки, доборки/соединители, штапики и прочие профили с длинами),
        BASE6 (отдельные стеклопакеты/сэндвич) и BASE3 (резерв комплектующих).
  - Большие чертежи (compact=False):
      * импосты не подкрашиваются отдельно от остальных профилей;
      * заливка профилей бледным цветом в зависимости от цвета профиля (BASE7.MATCOLOR / BASE4.COLOR),
        белый профиль остаётся чистым (#ffffff), золотой дуб — пастельно-коричневый с желтизной (#e3c18a);
      * отрисовка штапиков (PROFILTYPE=5) поверх стеклопакетов/сэндвича;
      * оконные ручки с рычагом в сторону стеклопакета и дверные с накладкой замка
        масштабируются пропорционально размеру конструкции (реальная ширина ручки ~120 мм);
      * сэндвич-панель окрашивается в цвет профиля, если профиль/сэндвич не белый;
      * все размерные линии (рамных и створочных импостов, штульпов, стыков составных рам)
        выносятся строго СНАРУЖИ чертежа — влево, вправо, вниз и вверх (без размеров и пунктиров внутри чертежа,
        шпросы в размерные линии не выводятся);
      * на стеклопакетах и сэндвиче: полное название пакета, цвет и габариты L × H из BASE6.
  - В окне плитки эскизов заказа (ПКМ) отображается адрес объекта.
"""

import math
import re
import tkinter as tk
from tkinter import ttk

from config_db import SRC_DB, connect_db, clean_str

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

# Бледные оттенки заливки профилей для больших чертежей (по BASE7.MATCOLOR / BASE4.COLOR)
PROFILE_PALE_COLORS = [
    (re.compile(r'антрац|anthrac|7016|графит|graphit|7024|7021|мокрый\s*асф|базальт|7012'), '#cbd5e1'),
    (re.compile(r'черн|чёрн|black|9005|9004|9011|угольн'), '#bfc7d1'),
    (re.compile(r'серебр|silver|9006|9007|металл|алюмин'), '#dde3ea'),
    (re.compile(r'кварц|7039|пыльн|7037'), '#d5d8dc'),
    (re.compile(r'(?:^|[^а-яё])сер(?:ый|ая|ое|ые|\.|\b)|grey|gray|агат|7038|7035|7040|7001|7004|7042|7047|платин|бетон'), '#dce1e7'),
    (re.compile(r'морен|морён|болотн|венге|wenge|т[её]мн[\.\s]*(?:ый\s*)?дуб|т\.?\s*дуб|8022'), '#d2c2b4'),
    (re.compile(r'шоколад|8017|8019|каштан|т[её]мно[\-\s]*корич|т\.?\s*корич'), '#d9c6b6'),
    (re.compile(r'махаг|mahag|вишн|cherry|красн[\.\s]*дер|мербау|3005|бордо|рубин'), '#e6c8c3'),
    (re.compile(r'орех|ореш|walnut|\bnut\b|8011|8003|8007'), '#e2ceb8'),
    # Золотой дуб — пастельно-коричневый с выраженной желтизной
    (re.compile(r'золот|gold|з\.?\s*дуб'), '#e3c18a'),
    (re.compile(r'винчест|winchest|ирланд|шеффилд|дуб|\boak\b|сосн|(?:^|[^а-яё])тик(?:[^а-яё]|$)|карамел|8001|1011'), '#ecd3aa'),
    (re.compile(r'клен|клён|ясен|берез|берёз|листв|(?:^|[^а-яё])бук(?:[^а-яё]|$)|ольх'), '#f5e8d3'),
    (re.compile(r'корич|brown|бронз|bronz|кофе|мокко|тауп|8014|8016|8025'), '#e0d0c1'),
    (re.compile(r'крем|cream|слонов|ivory|беж|beige|шампан|1015|1013|9001|1001|папирус'), '#f6f0dc'),
    (re.compile(r'зелен|зелён|green|изумруд|(?:^|[^а-яё])мох(?:[^а-яё]|$)|оливк|6005|6009|6020|6021'), '#d4e8d8'),
    (re.compile(r'(?:^|[^а-яё])син(?:ий|яя|ее|ие|\.|\b)|blue|голуб|индиго|5005|5011|5002|5010|5015'), '#d2dff2'),
    (re.compile(r'красн|\bred\b|терракот|3000|3003|3011|3020'), '#f2d0cc'),
    (re.compile(r'желт|жёлт|yellow|оранж|1003|1018|1021|2004'), '#f7ebc2'),
]
PURE_WHITE_RE = re.compile(r'бел|white|9016|9010|9003|(?:^|[^а-яё])б/б(?:[^а-яё]|$)')


def resolve_profile_pale_color(matcolor, fallback_color=''):
    raw = clean_str(matcolor) or clean_str(fallback_color)
    if not raw:
        return '#ffffff'
    low = raw.lower().lstrip('#').strip()
    if not low or low in ('-', 'нет', 'none', 'стандарт'):
        return '#ffffff'

    for rx, hex_col in PROFILE_PALE_COLORS:
        if rx.search(low):
            return hex_col

    if PURE_WHITE_RE.search(low):
        return '#ffffff'

    return '#efe8dc'


def _resolve_sandwich_fill_color(inf, rama_profile_colors, default_profile_fill):
    sp_low = clean_str(inf.get('spname')).lower()
    col_low = clean_str(inf.get('colorname')).lower()

    has_own_color = any(rx.search(col_low) or rx.search(sp_low) for rx, _ in PROFILE_PALE_COLORS)
    has_laminate = ('лам' in sp_low) or ('лам' in col_low) or has_own_color
    is_explicit_white = (not has_laminate) and (
        bool(PURE_WHITE_RE.search(col_low)) or bool(PURE_WHITE_RE.search(sp_low))
    )
    if is_explicit_white:
        return '#f1f5f9'

    rid = inf.get('rama_id')
    prof_fill = rama_profile_colors.get(rid) or default_profile_fill
    if prof_fill and prof_fill != '#ffffff':
        return prof_fill

    if has_own_color:
        own_fill = resolve_profile_pale_color(col_low, sp_low)
        if own_fill != '#ffffff':
            return own_fill

    return '#f1f5f9'


# ================== ПАРСИНГ ГЕОМЕТРИИ И ЗАПОЛНЕНИЙ ==================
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


def _is_shtulp_name(matname):
    m = clean_str(matname).lower()
    return ('штульп' in m) or ('shtulp' in m)


def _is_shpros_name(matname):
    m = clean_str(matname).lower()
    return (
        ('шпрос' in m) or ('шпр ' in m) or ('шпр.' in m)
        or ('shpros' in m) or ('раскладк' in m) or ('фальш' in m)
    )


def _fmt_dim_mm(val):
    try:
        f = float(val)
    except (ValueError, TypeError):
        return ""
    if f <= 0:
        return ""
    return str(int(round(f))) if abs(f - round(f)) < 0.05 else f"{f:.1f}"


def _build_large_infill_lines(spname, colorname, l_mm, h_mm, box_mm=None):
    raw_sp = clean_str(spname).lstrip('*').strip()
    line1 = re.sub(r'\s+', ' ', raw_sp)
    line1 = re.sub(r'\(\s+', '(', line1)
    line1 = re.sub(r'\s+\)', ')', line1)

    line2 = clean_str(colorname)

    l_s, h_s = _fmt_dim_mm(l_mm), _fmt_dim_mm(h_mm)
    if (not l_s or not h_s) and box_mm is not None:
        l_s = _fmt_dim_mm(box_mm[2] - box_mm[0])
        h_s = _fmt_dim_mm(box_mm[3] - box_mm[1])
    line3 = f"{l_s} × {h_s}" if (l_s and h_s) else ""

    return [ln for ln in (line1, line2, line3) if ln]


def _chain_polylines(segments, tol=5.0):
    segs = [list(s) for s in segments if len(s) >= 2]
    if not segs:
        return []
    chain = segs.pop(0)
    while segs:
        end_pt = chain[-1]
        best_idx, best_dist, reverse_seg = None, float('inf'), False
        for i, seg in enumerate(segs):
            d_s = math.hypot(seg[0][0] - end_pt[0], seg[0][1] - end_pt[1])
            d_e = math.hypot(seg[-1][0] - end_pt[0], seg[-1][1] - end_pt[1])
            if d_s < best_dist:
                best_dist, best_idx, reverse_seg = d_s, i, False
            if d_e < best_dist:
                best_dist, best_idx, reverse_seg = d_e, i, True
        if best_idx is None:
            break
        nxt = segs.pop(best_idx)
        if reverse_seg:
            nxt.reverse()
        chain.extend(nxt[1:] if best_dist <= tol else nxt)
    return chain


def _is_door_sash(sash_bars, open_info=None):
    for p, _poly, _base in sash_bars:
        if any(tok in clean_str(p.get("MATNAME")).lower() for tok in DOOR_SASH_TOKENS):
            return True
    return bool(open_info and 'двер' in clean_str(open_info.get("name")).lower())


def format_infill_label(spname, colorname='', thickness=None):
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
        hyphens = (m_par.group(1) if m_par else s).count('-')
        kam = '1К' if hyphens == 2 else ('2К' if hyphens >= 4 else ('1С' if hyphens == 0 else '1К'))

    suffixes = []
    if re.search(r'(?:солар|solar|(?:\d|\s)сол(?:\.|[^а-яё]|$))', s_low):
        col_clean = re.sub(r'^[^A-Za-zА-Яа-яЁё]+', '', clean_str(colorname))
        first_ch = col_clean[0].upper() if col_clean else ''
        lat_ch = CYR_TO_LAT_FIRST.get(first_ch, first_ch if ('A' <= first_ch <= 'Z') else '')
        suffixes.append(f"-S{lat_ch}")

    if re.search(r'(?:энерго|low-?e|\d+i\b)', s_low):
        suffixes.append("-I")

    return 'glass', kam + ''.join(suffixes)


def _compute_inner_box(bars, default_inset=44.0):
    xs = [pt[0] for _, poly, _ in bars for pt in poly]
    ys = [pt[1] for _, poly, _ in bars for pt in poly]
    if not xs or not ys:
        return None
    ux, uy = sorted({round(x, 1) for x in xs}), sorted({round(y, 1) for y in ys})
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
                    nxt.extend([(cx0, cy0, cx1, imp_y0), (cx0, imp_y1, cx1, cy1)])
                    continue
            else:
                if cx0 + 20 < imp_x0 and imp_x1 < cx1 - 20 and imp_y1 > cy0 + 20 and imp_y0 < cy1 - 20:
                    nxt.extend([(cx0, cy0, imp_x0, cy1), (imp_x1, cy0, cx1, cy1)])
                    continue
            nxt.append((cx0, cy0, cx1, cy1))
        cur = nxt
    return cur


def _compute_bead_inner_box(pts):
    """Вычисляет чистый внутренний световой проём по точкам полигонов штапика (без захода на сам штапик)."""
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    if not xs or not ys:
        return None
    ox0, ox1, oy0, oy1 = min(xs), max(xs), min(ys), max(ys)
    w, h = ox1 - ox0, oy1 - oy0
    if w <= 40.0 or h <= 40.0:
        return None

    ux = sorted({round(x, 1) for x in xs})
    uy = sorted({round(y, 1) for y in ys})

    if len(ux) >= 4 and 6.0 <= (ux[1] - ux[0]) <= 36.0 and 6.0 <= (ux[-1] - ux[-2]) <= 36.0:
        ix0, ix1 = ux[1], ux[-2]
    else:
        ins_x = min(18.0, w * 0.14)
        ix0, ix1 = ox0 + ins_x, ox1 - ins_x

    if len(uy) >= 4 and 6.0 <= (uy[1] - uy[0]) <= 36.0 and 6.0 <= (uy[-1] - uy[-2]) <= 36.0:
        iy0, iy1 = uy[1], uy[-2]
    else:
        ins_y = min(18.0, h * 0.14)
        iy0, iy1 = oy0 + ins_y, oy1 - ins_y

    if ix1 - ix0 <= 24.0 or iy1 - iy0 <= 24.0:
        return (ox0, oy0, ox1, oy1)
    return (ix0, iy0, ix1, iy1)


def _extract_opening_cells(parsed, bead_parts):
    cells_by_rama, beads_by_rama_obj = {}, {}
    for bp in (bead_parts or []):
        pts = parse_geometry_points(bp.get('GEOMETRY')) or parse_geometry_points(bp.get('GEOMETRYB'))
        if pts:
            beads_by_rama_obj.setdefault((bp.get('RAMAID'), bp.get('OBJID')), []).extend(pts)

    for (rid, _oid), pts in sorted(beads_by_rama_obj.items(), key=lambda x: (str(x[0][0]), int(x[0][1] or 0))):
        inner = _compute_bead_inner_box(pts)
        if inner is not None:
            cells_by_rama.setdefault(rid, []).append(inner)

    for rid in sorted({p.get('RAMAID') for p, _, _ in parsed if p.get('RAMAID') is not None}, key=str):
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
            if _is_shtulp_name(p.get('MATNAME')) or _is_shpros_name(p.get('MATNAME')):
                continue
            xs, ys = [pt[0] for pt in poly], [pt[1] for pt in poly]
            imp_boxes.append((min(xs), min(ys), max(xs), max(ys), (max(xs) - min(xs)) >= (max(ys) - min(ys))))

        sash_boxes, by_obj = [], {}
        for x in s_bars:
            by_obj.setdefault(x[0].get('OBJID'), []).append(x)
        for _oid, sb in by_obj.items():
            s_xs = [pt[0] for _, poly, _ in sb for pt in poly]
            s_ys = [pt[1] for _, poly, _ in sb for pt in poly]
            s_in = _compute_inner_box(sb, 60.0)
            if s_in:
                sash_boxes.append(((min(s_xs), min(s_ys), max(s_xs), max(s_ys)), s_in))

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


def _match_infill_to_cells(cells_by_rama, infill_rows, kolvo_kon=1):
    if not cells_by_rama or not infill_rows:
        return []
    copies = max(1, int(kolvo_kon or 1))
    expanded_rows = []
    for r in infill_rows:
        try:
            k_raw = int(round(float(r.get('KOLVO') or copies)))
        except (ValueError, TypeError):
            k_raw = copies
        per_copy = max(1, int(round(k_raw / copies))) if k_raw > copies else 1
        expanded_rows.extend([r] * min(per_copy, 12))

    def _pair_cost(box, b6):
        cw, ch = box[2] - box[0], box[3] - box[1]
        try:
            bl, bh = float(b6.get('L') or 0.0), float(b6.get('H') or 0.0)
        except (ValueError, TypeError):
            return 1e6
        if bl <= 0 or bh <= 0:
            return 1e5
        d_norm = min(
            abs((cw - 10.0) - bl) + abs((ch - 10.0) - bh),
            abs(cw - bl) + abs(ch - bh),
            abs((cw + 26.0) - bl) + abs((ch + 26.0) - bh),
        )
        d_rot = min(
            abs((cw - 10.0) - bh) + abs((ch - 10.0) - bl),
            abs(cw - bh) + abs(ch - bl),
            abs((cw + 26.0) - bh) + abs((ch + 26.0) - bl),
        ) + 25.0
        return min(d_norm, d_rot)

    def _assign_group(boxes_with_rid, rows):
        pairs = sorted(
            ((_pair_cost(b, r), ci, ri) for ci, (_rid, b) in enumerate(boxes_with_rid) for ri, r in enumerate(rows)),
            key=lambda x: (x[0], x[1], x[2])
        )
        used_c, used_r, matched = set(), set(), []
        for _cost, ci, ri in pairs:
            if ci in used_c or ri in used_r:
                continue
            used_c.add(ci)
            used_r.add(ri)
            r = rows[ri]
            kind, short_lbl = format_infill_label(r.get('SPNAME'), r.get('COLORNAME'), r.get('THICKNESS'))
            if kind and short_lbl:
                cell_rid, box_mm = boxes_with_rid[ci]
                large_lines = _build_large_infill_lines(
                    r.get('SPNAME'), r.get('COLORNAME'), r.get('L'), r.get('H'), box_mm=box_mm
                )
                matched.append({
                    'rama_id': cell_rid if cell_rid is not None else r.get('RAMAID'),
                    'box': box_mm,
                    'kind': kind,
                    'short_label': short_lbl,
                    'large_lines': large_lines,
                    'spname': clean_str(r.get('SPNAME')),
                    'colorname': clean_str(r.get('COLORNAME')),
                })
        return matched

    infill_by_rama, unassigned = {}, []
    for r in expanded_rows:
        rid = r.get('RAMAID')
        if rid is not None and rid in cells_by_rama:
            infill_by_rama.setdefault(rid, []).append(r)
        else:
            unassigned.append(r)

    result, unmatched_boxes = [], []
    for rid, boxes in cells_by_rama.items():
        r_rows = infill_by_rama.get(rid, [])
        if r_rows:
            result.extend(_assign_group([(rid, b) for b in boxes], r_rows))
        else:
            unmatched_boxes.extend((rid, b) for b in boxes)

    if unmatched_boxes and unassigned:
        result.extend(_assign_group(unmatched_boxes, unassigned))
    return result


# ================== РАСЧЁТ РАЗМЕРОВ ИМПОСТОВ, ШТУЛЬПОВ И НАЧАЛА СЛЕДУЮЩИХ РАМ ==================
def _assign_dimension_tiers(dims):
    ordered = sorted(dims, key=lambda d: (d['dist'], d['origin'], 1 if d['kind'] == 'frame' else 0))
    tiers_intervals, out = [], []
    for item in ordered:
        lo, hi = min(item['origin'], item['axis']), max(item['origin'], item['axis'])
        placed_tier = None
        for t_idx, intervals in enumerate(tiers_intervals):
            if all(hi <= a + 1.0 or lo >= b - 1.0 for a, b in intervals):
                intervals.append((lo, hi))
                placed_tier = t_idx
                break
        if placed_tier is None:
            placed_tier = len(tiers_intervals)
            tiers_intervals.append([(lo, hi)])
        d_copy = dict(item)
        d_copy['tier'] = placed_tier
        out.append(d_copy)
    return out, len(tiers_intervals)


def _collect_large_dimensions(parsed, min_x, min_y, max_x, max_y):
    """
    Собирает все размерные линии строго СНАРУЖИ чертежа (без размеров внутри):
      - горизонтальные импосты (рамные, створочные и стыки рам) распределяются
        на ЛЕВУЮ и ПРАВУЮ стороны от чертежа для удобства чтения;
      - вертикальные импосты (рамные, створочные и стыки рам) — на НИЖНЮЮ (и ВЕРХНЮЮ для фрамуг);
      - шпросы полностью исключаются.
    """
    rama_boxes = {}
    for p, poly, _base in parsed:
        if int(p.get("PROFILTYPE") or 0) != 1:
            continue
        rid = p.get("RAMAID")
        if rid is None:
            continue
        xs, ys = [pt[0] for pt in poly], [pt[1] for pt in poly]
        if not xs or not ys:
            continue
        if rid not in rama_boxes:
            rama_boxes[rid] = [min(xs), min(ys), max(xs), max(ys)]
        else:
            b = rama_boxes[rid]
            b[0], b[1] = min(b[0], min(xs)), min(b[1], min(ys))
            b[2], b[3] = max(b[2], max(xs)), max(b[3], max(ys))

    sash_outer_boxes, sashes_by_key = [], {}
    for p, poly, base in parsed:
        if int(p.get("PROFILTYPE") or 0) == 2:
            sashes_by_key.setdefault((p.get("RAMAID"), p.get("OBJID")), []).append((p, poly, base))
    for (rid, oid), sbars in sashes_by_key.items():
        xs = [pt[0] for _, poly, _ in sbars for pt in poly]
        ys = [pt[1] for _, poly, _ in sbars for pt in poly]
        if xs and ys:
            sash_outer_boxes.append((rid, oid, min(xs), min(ys), max(xs), max(ys)))

    horiz_raw, vert_raw = [], []
    if len(rama_boxes) > 1:
        for _rid, (rx0, ry0, rx1, ry1) in rama_boxes.items():
            if min_y + 1.0 < ry0 < max_y - 1.0:
                horiz_raw.append({
                    'origin': min_y, 'axis': ry0, 'dist': ry0 - min_y,
                    'span_0': rx0, 'span_1': rx1, 'kind': 'frame',
                })
            if min_x + 1.0 < rx0 < max_x - 1.0:
                vert_raw.append({
                    'origin': min_x, 'axis': rx0, 'dist': rx0 - min_x,
                    'span_0': ry0, 'span_1': ry1, 'kind': 'frame',
                })

    for p, poly, base in parsed:
        if int(p.get("PROFILTYPE") or 0) != 3:
            continue
        mname = clean_str(p.get("MATNAME")).lower()
        if 'порог' in mname or _is_shpros_name(mname):
            continue
        is_shtulp = _is_shtulp_name(mname)

        xs, ys = [pt[0] for pt in poly], [pt[1] for pt in poly]
        if not xs or not ys:
            continue

        if len(base) >= 2:
            b_dx, b_dy = abs(base[-1][0] - base[0][0]), abs(base[-1][1] - base[0][1])
            if b_dx > 5.0 and b_dy > 5.0 and min(b_dx, b_dy) / max(b_dx, b_dy) > 0.12:
                continue
            is_h = b_dx >= b_dy
        else:
            is_h = (max(xs) - min(xs)) >= (max(ys) - min(ys))

        bx, by = [pt[0] for pt in base], [pt[1] for pt in base]
        if is_h:
            axis_y = (by[0] + by[-1]) / 2.0 if len(by) >= 2 else (min(ys) + max(ys)) / 2.0
            span_x0, span_x1 = min(xs), max(xs)
            icx, icy = (span_x0 + span_x1) / 2.0, axis_y
        else:
            axis_x = (bx[0] + bx[-1]) / 2.0 if len(bx) >= 2 else (min(xs) + max(xs)) / 2.0
            span_y0, span_y1 = min(ys), max(ys)
            icx, icy = axis_x, (span_y0 + span_y1) / 2.0

        p_rid, parent_sash = p.get("RAMAID"), None
        if not is_shtulp:
            for rid, oid, sx0, sy0, sx1, sy1 in sash_outer_boxes:
                if rid == p_rid and (sx0 + 5.0 < icx < sx1 - 5.0) and (sy0 + 5.0 < icy < sy1 - 5.0):
                    parent_sash = (rid, oid, sx0, sy0, sx1, sy1)
                    break

        if parent_sash is not None:
            _rid, _oid, sx0, sy0, sx1, sy1 = parent_sash
            if is_h and (axis_y - sy0) > 1.0:
                horiz_raw.append({
                    'origin': sy0, 'axis': axis_y, 'dist': axis_y - sy0,
                    'span_0': sx0, 'span_1': sx1, 'kind': 'sash_impost',
                })
            elif not is_h and (axis_x - sx0) > 1.0:
                vert_raw.append({
                    'origin': sx0, 'axis': axis_x, 'dist': axis_x - sx0,
                    'span_0': sy0, 'span_1': sy1, 'kind': 'sash_impost',
                })
        else:
            rbox = rama_boxes.get(p_rid)
            item_x0, item_y0 = (rbox[0], rbox[1]) if rbox else (min_x, min_y)
            if is_h and (axis_y - item_y0) > 1.0:
                horiz_raw.append({
                    'origin': item_y0, 'axis': axis_y, 'dist': axis_y - item_y0,
                    'span_0': span_x0, 'span_1': span_x1, 'kind': 'impost',
                })
            elif not is_h and (axis_x - item_x0) > 1.0:
                vert_raw.append({
                    'origin': item_x0, 'axis': axis_x, 'dist': axis_x - item_x0,
                    'span_0': span_y0, 'span_1': span_y1, 'kind': 'impost',
                })

    def _dedup(raw_list):
        out = []
        for item in sorted(
            raw_list,
            key=lambda d: (round(d['origin'], 0), round(d['axis'], 0), 0 if d['kind'] == 'frame' else 1),
        ):
            if out and abs(item['origin'] - out[-1]['origin']) <= 1.0 and abs(item['axis'] - out[-1]['axis']) <= 1.0:
                out[-1]['span_0'] = min(out[-1]['span_0'], item['span_0'])
                out[-1]['span_1'] = max(out[-1]['span_1'], item['span_1'])
                if item['kind'] == 'frame':
                    out[-1]['kind'] = 'frame'
            else:
                out.append(dict(item))
        return out

    # Распределение горизонтальных размеров на ЛЕВУЮ и ПРАВУЮ стороны от чертежа
    left_raw, right_raw, center_h = [], [], []
    for item in _dedup(horiz_raw):
        dist_l = max(0.0, item['span_0'] - min_x)
        dist_r = max(0.0, max_x - item['span_1'])
        if dist_r < dist_l - 8.0:
            right_raw.append(item)
        elif dist_l < dist_r - 8.0:
            left_raw.append(item)
        else:
            center_h.append(item)

    for item in sorted(center_h, key=lambda d: (d['dist'], d['origin'])):
        _, l_tiers = _assign_dimension_tiers(left_raw + [item])
        _, r_tiers = _assign_dimension_tiers(right_raw + [item])
        if (r_tiers < l_tiers) or (r_tiers == l_tiers and len(right_raw) <= len(left_raw)):
            right_raw.append(item)
        else:
            left_raw.append(item)

    # Распределение вертикальных размеров на НИЖНЮЮ и ВЕРХНЮЮ стороны
    bottom_raw, top_raw = [], []
    for item in _dedup(vert_raw):
        dist_b = max(0.0, item['span_0'] - min_y)
        dist_t = max(0.0, max_y - item['span_1'])
        if dist_t < dist_b - 8.0:
            top_raw.append(item)
        else:
            bottom_raw.append(item)

    left_dims, left_tier_cnt = _assign_dimension_tiers(left_raw)
    right_dims, right_tier_cnt = _assign_dimension_tiers(right_raw)
    bottom_dims, bottom_tier_cnt = _assign_dimension_tiers(bottom_raw)
    top_dims, top_tier_cnt = _assign_dimension_tiers(top_raw)
    return (
        left_dims, left_tier_cnt,
        right_dims, right_tier_cnt,
        bottom_dims, bottom_tier_cnt,
        top_dims, top_tier_cnt,
    )


# ================== ЗАГРУЗКА ДАННЫХ ИЗ MYSQL ==================
def fetch_order_constructions_geometry(zaknum):
    zk = str(zaknum or '').strip()
    if not zk:
        return []
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True) as cur:
            cur.execute(
                f"""
                SELECT KONNUM, KONID, NUMIZDELIE, RAMAID, OBJID, ELEMID,
                       PROFILTYPE, CODE_DETAL, MATNAME, MATCOLOR, ORIENT, ORIENT2, OPENTYPE,
                       RUCHKA, RUCHKAPOS, ZAMOK, DUGA, LENGTH, GEOMETRYB, GEOMETRY
                FROM `{SRC_DB}`.`BASE7`
                WHERE ZAKNUM = %s
                  AND PROFILTYPE IN (1, 2, 3, 5)
                  AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%уплотн%'
                ORDER BY KONNUM, KONID, NUMIZDELIE, RAMAID, OBJID, ELEMID
                """,
                (zk,)
            )
            min_izd_by_kon, copies_by_kon, parts_by_kon, beads_by_kon, konid_by_kon = {}, {}, {}, {}, {}

            for row in cur.fetchall():
                knum = row.get('KONNUM') if row.get('KONNUM') is not None else row.get('KONID')
                if knum is None:
                    continue
                knum, izd, ptype = int(knum), int(row.get('NUMIZDELIE') or 1), int(row.get('PROFILTYPE') or 0)

                copies_by_kon.setdefault(knum, set()).add(izd)
                if row.get('KONID') is not None:
                    konid_by_kon.setdefault(knum, int(row['KONID']))

                prev_min = min_izd_by_kon.get(knum)
                if prev_min is None or izd < prev_min:
                    min_izd_by_kon[knum] = izd
                    parts_by_kon[knum], beads_by_kon[knum] = [], []

                if izd == min_izd_by_kon[knum]:
                    (beads_by_kon if ptype == 5 else parts_by_kon)[knum].append(row)

            if not parts_by_kon:
                return []

            openings_by_kon = {}
            try:
                cur.execute(
                    f"SELECT KONNUM, KONID, CODE_DETAL, TYPENAME, NAPRNAME, NAME "
                    f"FROM `{SRC_DB}`.`BASE8` WHERE ZAKNUM = %s",
                    (zk,)
                )
                for b8 in cur.fetchall():
                    knum = b8.get('KONNUM') if b8.get('KONNUM') is not None else b8.get('KONID')
                    cd = clean_str(b8.get('CODE_DETAL'))
                    if knum is not None and cd:
                        openings_by_kon.setdefault(int(knum), {})[cd] = {
                            'type': clean_str(b8.get('TYPENAME')).upper(),
                            'napr': clean_str(b8.get('NAPRNAME')),
                            'name': clean_str(b8.get('NAME')),
                        }
            except Exception:
                pass

            hinges_sum_by_kon = {}
            try:
                cur.execute(
                    f"SELECT KONNUM, KONID, MATNAME, EDIZM, KOLVOCLEAR, KOLVO "
                    f"FROM `{SRC_DB}`.`BASE3` WHERE ZAKNUM = %s "
                    f"AND LOWER(COALESCE(MATNAME, '')) LIKE '%петл%'",
                    (zk,)
                )
                for r in cur.fetchall():
                    edizm = clean_str(r.get('EDIZM')).lower()
                    if edizm and 'шт' not in edizm:
                        continue
                    mname = clean_str(r.get('MATNAME')).lower()
                    if any(ex in mname for ex in DOOR_HINGE_EXCLUDE) or not any(inc in mname for inc in DOOR_HINGE_INCLUDE):
                        continue
                    knum = r.get('KONNUM') if r.get('KONNUM') is not None else r.get('KONID')
                    if knum is None:
                        continue
                    qty_raw = r.get('KOLVOCLEAR') if r.get('KOLVOCLEAR') is not None else r.get('KOLVO')
                    try:
                        qty = float(qty_raw or 0.0)
                    except (ValueError, TypeError):
                        qty = 0.0
                    if qty > 0:
                        k_int = int(knum)
                        hinges_sum_by_kon[k_int] = hinges_sum_by_kon.get(k_int, 0.0) + qty
            except Exception:
                pass

            infill_by_kon = {}
            try:
                cur.execute(
                    f"SELECT KONNUM, KONID, RAMAID, ELEMID, SPNAME, L, H, KOLVO, COLORNAME, THICKNESS "
                    f"FROM `{SRC_DB}`.`BASE6` WHERE ZAKNUM = %s ORDER BY KONNUM, RAMAID, ELEMID",
                    (zk,)
                )
                for b6 in cur.fetchall():
                    knum = b6.get('KONNUM') if b6.get('KONNUM') is not None else b6.get('KONID')
                    if knum is not None:
                        infill_by_kon.setdefault(int(knum), []).append(b6)
            except Exception:
                pass

            meta_by_kon = {}
            try:
                cur.execute(
                    f"SELECT KONNUM, KONID, COLOR, KOLVO, L, H, PLMKV, "
                    f"KONISDOOR, KONISARKA, KONISNOSQ, PRIMPROIZV "
                    f"FROM `{SRC_DB}`.`BASE4` WHERE ZAKNUM = %s",
                    (zk,)
                )
                for b4 in cur.fetchall():
                    knum = b4.get('KONNUM') if b4.get('KONNUM') is not None else b4.get('KONID')
                    if knum is not None:
                        meta_by_kon[int(knum)] = b4
            except Exception:
                pass

            result = []
            for knum in sorted(parts_by_kon.keys()):
                k_parts = parts_by_kon[knum]
                has_geom = any(
                    parse_geometry_points(p.get('GEOMETRY')) or len(parse_geometry_points(p.get('GEOMETRYB'))) >= 2
                    for p in k_parts
                )
                if not has_geom:
                    continue
                meta = meta_by_kon.get(knum, {})
                copies = len(copies_by_kon.get(knum) or ()) or int(meta.get('KOLVO') or 1)
                total_h = hinges_sum_by_kon.get(knum, 0.0)
                result.append({
                    'zaknum': zk, 'konnum': knum, 'konid': konid_by_kon.get(knum, knum),
                    'kolvo_kon': copies, 'parts': k_parts, 'beads': beads_by_kon.get(knum, []),
                    'openings': openings_by_kon.get(knum, {}), 'infill': infill_by_kon.get(knum, []),
                    'door_hinges_base3': max(0, int(round(total_h / max(1, copies)))) if total_h > 0 else 0,
                    'meta': meta,
                })
            return result
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def fetch_construction_geometry(zaknum, konnum):
    target = int(konnum)
    for it in fetch_order_constructions_geometry(zaknum):
        if it['konnum'] == target or it['konid'] == target:
            return it
    return None

# ================== АНАЛИЗ ЗАКАЗОВ БЕЗ ЭСКИЗОВ (BASE10 / BASE7 / BASE6 / BASE3) ==================
NON_CONSTR_CATEGORY_META = [
    ("podokonnik",    "Подоконники",                         "#0369a1"),
    ("otliv",         "Отливы и козырьки",                   "#0f766e"),
    ("doborka",       "Доборные и соединительные профили",   "#4338ca"),
    ("shtapik",       "Штапики",                             "#6d28d9"),
    ("profile_other", "Прочие профили и длинномер",          "#475569"),
]

_BASE7_SKIP_TOKENS = (
    "трудозатрат", "уплотн", "дистанц", "шнур", "работа по",
)
_BASE7_ARM_TOKENS = ("арм ", "армир", "арм.")


def _classify_base7_accessory(matname, ptype=None):
    """Классифицирует строку BASE7 (без геометрии окна) по категории длинномера."""
    m = clean_str(matname).lower()
    if not m:
        return None
    if any(tok in m for tok in _BASE7_SKIP_TOKENS):
        return None
    if any(tok in m for tok in _BASE7_ARM_TOKENS):
        return "arm"
    if "подоконник" in m:
        return "podokonnik"
    if "отлив" in m or "козыр" in m:
        return "otliv"
    if any(tok in m for tok in (
        "добор", "расширит", "соединит", "соеденит", "грибок",
        "подставоч", "статич", "нащельник", "уголок", "пилястр", "порог", "брус",
    )):
        return "doborka"
    if "штапик" in m or str(ptype or "").strip() == "5":
        return "shtapik"
    return "profile_other"


def _to_float_safe(val, default=0.0):
    if val is None:
        return default
    try:
        return float(str(val).replace(",", ".").strip())
    except (ValueError, TypeError):
        return default


def fetch_order_non_construction_items(zaknum):
    """
    Анализирует заказ без оконных эскизов по таблицам BASE10, BASE7, BASE6 и BASE3.
    Возвращает словарь:
      - moskitki: список москитных сеток из BASE10 (с габаритами L x H и размерами пиления)
      - base7_groups: {cat_key: [сгруппированные позиции с LENGTH в мм, кол-вом шт. и итогом м]}
      - glass_items: список стеклопакетов / сэндвича из BASE6 (если есть)
      - base3_items: резервный список комплектующих из BASE3 (если BASE10/BASE7/BASE6 пусты)
    """
    zk = str(zaknum or "").strip()
    result = {
        "moskitki": [],
        "base7_groups": {},
        "glass_items": [],
        "base3_items": [],
    }
    if not zk:
        return result

    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True, buffered=True) as cur:
            # 1. BASE10 — Москитные сетки
            try:
                cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'BASE10'")
                if cur.fetchone():
                    cur.execute(
                        f"SELECT KONNUM, KONID, NAME, L, H, KOLVO, COLORNAME "
                        f"FROM `{SRC_DB}`.`BASE10` WHERE ZAKNUM = %s "
                        f"ORDER BY KONNUM, KONID, id",
                        (zk,),
                    )
                    for r in cur.fetchall():
                        name = clean_str(r.get("NAME")) or "Москитная сетка"
                        l_val = _to_float_safe(r.get("L"), 0.0)
                        h_val = _to_float_safe(r.get("H"), 0.0)
                        kol = int(round(_to_float_safe(r.get("KOLVO"), 1.0))) or 1
                        is_door = "дверн" in name.lower()
                        deduct = 50 if is_door else 64
                        l_cut = max(0.0, l_val - deduct) if l_val > 0 else 0.0
                        h_cut = max(0.0, h_val - deduct) if h_val > 0 else 0.0
                        knum = r.get("KONNUM") if r.get("KONNUM") not in (None, "", 0) else (r.get("KONID") or "")
                        result["moskitki"].append({
                            "kon": str(knum),
                            "name": name,
                            "l": l_val,
                            "h": h_val,
                            "l_cut": l_cut,
                            "h_cut": h_cut,
                            "deduct": deduct,
                            "kolvo": kol,
                            "color": clean_str(r.get("COLORNAME")),
                        })
            except Exception:
                pass

            # 2. BASE7 — Подоконники, отливы, козырьки, доборки, штапики, прочие профили с размерами
            try:
                cur.execute(
                    f"SELECT KONNUM, KONID, PROFILTYPE, RAZDEL, MATART, MATNAME, MATCOLOR, LENGTH "
                    f"FROM `{SRC_DB}`.`BASE7` WHERE ZAKNUM = %s "
                    f"ORDER BY KONNUM, KONID, MATNAME, LENGTH DESC",
                    (zk,),
                )
                grouped = {}
                arm_grouped = {}
                for r in cur.fetchall():
                    razdel = clean_str(r.get("RAZDEL")).lower()
                    if any(t in razdel for t in ("трудозатрат", "уплотн", "остеклен")):
                        continue
                    ptype = r.get("PROFILTYPE")
                    if str(ptype or "").strip() == "4":
                        continue
                    length_mm = _to_float_safe(r.get("LENGTH"), 0.0)
                    if length_mm <= 0:
                        continue
                    matname = clean_str(r.get("MATNAME")).lstrip("*").strip()
                    if not matname:
                        continue
                    cat = _classify_base7_accessory(matname, ptype=ptype)
                    if not cat:
                        continue
                    matcolor = clean_str(r.get("MATCOLOR"))
                    len_key = round(length_mm, 1)
                    target_dict = arm_grouped if cat == "arm" else grouped
                    gkey = (cat, matname, matcolor, len_key)
                    if gkey not in target_dict:
                        target_dict[gkey] = {
                            "category": cat,
                            "matart": clean_str(r.get("MATART")),
                            "matname": matname,
                            "matcolor": matcolor,
                            "length_mm": length_mm,
                            "qty": 0,
                        }
                    target_dict[gkey]["qty"] += 1

                # Если в BASE7 есть только армирование и ничего больше — покажем и его
                if not grouped and not result["moskitki"] and arm_grouped:
                    for item in arm_grouped.values():
                        item["category"] = "profile_other"
                        grouped[("profile_other", item["matname"], item["matcolor"], round(item["length_mm"], 1))] = item

                by_cat = {}
                for item in grouped.values():
                    item["total_m"] = round(item["length_mm"] * item["qty"] / 1000.0, 2)
                    by_cat.setdefault(item["category"], []).append(item)

                for cat_key in by_cat:
                    by_cat[cat_key].sort(key=lambda x: (x["matname"].lower(), x["matcolor"].lower(), -x["length_mm"]))
                result["base7_groups"] = by_cat
            except Exception:
                pass

            # 3. BASE6 — Стеклопакеты / сэндвич (если отдельный заказ на СП)
            try:
                cur.execute(
                    f"SELECT KONNUM, KONID, SPNAME, L, H, KOLVO, COLORNAME "
                    f"FROM `{SRC_DB}`.`BASE6` WHERE ZAKNUM = %s "
                    f"ORDER BY KONNUM, KONID, ELEMID",
                    (zk,),
                )
                for r in cur.fetchall():
                    spname = clean_str(r.get("SPNAME")).lstrip("*").strip()
                    l_val = _to_float_safe(r.get("L"), 0.0)
                    h_val = _to_float_safe(r.get("H"), 0.0)
                    kol = int(round(_to_float_safe(r.get("KOLVO"), 1.0))) or 1
                    if not spname and l_val <= 0 and h_val <= 0:
                        continue
                    knum = r.get("KONNUM") if r.get("KONNUM") not in (None, "", 0) else (r.get("KONID") or "")
                    result["glass_items"].append({
                        "kon": str(knum),
                        "spname": spname,
                        "l": l_val,
                        "h": h_val,
                        "kolvo": kol,
                        "color": clean_str(r.get("COLORNAME")),
                    })
            except Exception:
                pass

            # 4. BASE3 — резерв, если ничего не найдено в BASE10 / BASE7 / BASE6
            if not result["moskitki"] and not result["base7_groups"] and not result["glass_items"]:
                try:
                    cur.execute(
                        f"SELECT MATART, MATNAME, MATCOLOR, EDIZM, RAZDEL, "
                        f"       SUM(COALESCE(KOLVO, 0)) AS SUM_KOLVO "
                        f"FROM `{SRC_DB}`.`BASE3` WHERE ZAKNUM = %s "
                        f"GROUP BY MATART, MATNAME, MATCOLOR, EDIZM, RAZDEL "
                        f"HAVING SUM(COALESCE(KOLVO, 0)) > 0 "
                        f"ORDER BY MATNAME",
                        (zk,),
                    )
                    for r in cur.fetchall():
                        raz = clean_str(r.get("RAZDEL")).lower()
                        mname = clean_str(r.get("MATNAME")).lstrip("*").strip()
                        if not mname or "трудозатрат" in raz or "работ" in raz or mname.lower().startswith("работа по"):
                            continue
                        result["base3_items"].append({
                            "matart": clean_str(r.get("MATART")),
                            "matname": mname,
                            "matcolor": clean_str(r.get("MATCOLOR")),
                            "edizm": clean_str(r.get("EDIZM")),
                            "kolvo": round(_to_float_safe(r.get("SUM_KOLVO"), 0.0), 2),
                        })
                except Exception:
                    pass

        return result
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


# ================== ОТРИСОВКА ЭСКИЗА НА TK.CANVAS ==================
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

    return {
        "П": ((sx_max, sy_min), (sx_max, sy_max)),
        "Л": ((sx_min, sy_min), (sx_min, sy_max)),
        "Н": ((sx_min, sy_min), (sx_max, sy_min)),
        "В": ((sx_min, sy_max), (sx_max, sy_max)),
    }.get(hinge_orient)


def _canvas_draw_lock(canvas, cx, cy, px_per_mm=0.25):
    """Отрисовка накладки дверного замка в масштабе чертежа (реальный размер ~32 × 64 мм)."""
    hw = max(2.5, 16.0 * px_per_mm)
    hh = max(5.0, 32.0 * px_per_mm)
    ch = max(1.0, 6.0 * px_per_mm)

    outer = (
        cx - hw + ch, cy - hh,
        cx + hw - ch, cy - hh,
        cx + hw,      cy - hh + ch,
        cx + hw,      cy + hh - ch,
        cx + hw - ch, cy + hh,
        cx - hw + ch, cy + hh,
        cx - hw,      cy + hh - ch,
        cx - hw,      cy - hh + ch,
    )
    canvas.create_polygon(*outer, fill="#ffffff", outline="#0f172a", width=1.1)

    rw = max(1.3, 8.0 * px_per_mm)
    sw = max(0.7, 3.8 * px_per_mm)
    kh = max(0.6, 3.5 * px_per_mm)
    y_top = cy - hh * 0.60
    y_neck = cy - hh * 0.05
    y_bot = cy + hh * 0.62
    r_bot = max(0.5, 2.5 * px_per_mm)

    keyhole = (
        cx - rw + kh, y_top,
        cx + rw - kh, y_top,
        cx + rw,      y_top + kh,
        cx + rw,      y_neck - kh,
        cx + sw,      y_neck,
        cx + sw,      y_bot - r_bot,
        cx + sw * 0.5, y_bot,
        cx - sw * 0.5, y_bot,
        cx - sw,      y_bot - r_bot,
        cx - sw,      y_neck,
        cx - rw,      y_neck - kh,
        cx - rw,      y_top + kh,
    )
    canvas.create_polygon(*keyhole, fill="#ffffff", outline="#0f172a", width=1.0)


def _canvas_draw_handle(canvas, px_h, py_h, scx_px, scy_px, is_horizontal, is_door, px_per_mm=0.25):
    """
    Отрисовка ручки на большом чертеже в реальном масштабе (общая ширина ручки ~120 мм):
      - оконная: розетка (28 × 68 мм) + рычаг в сторону стеклопакета;
      - дверная: та же ручка + замок ниже розетки (межосевое ~92 мм).
    """
    bw = max(2.0, 14.0 * px_per_mm)
    bh = max(6.0, 34.0 * px_per_mm)
    lh = max(2.0, 9.5 * px_per_mm)
    llen = max(12.0, 106.0 * px_per_mm)

    lock_hh = max(5.0, 32.0 * px_per_mm)
    lock_offset = max(bh + lock_hh + 3.0, 92.0 * px_per_mm)

    if not is_horizontal:
        dir_x = 1.0 if scx_px >= px_h else -1.0
        canvas.create_rectangle(
            px_h - bw, py_h - bh, px_h + bw, py_h + bh,
            fill="#ffffff", outline="#0f172a", width=1.2,
        )
        x_start = px_h - dir_x * (bw * 0.45)
        x_end = px_h + dir_x * llen
        canvas.create_rectangle(
            min(x_start, x_end), py_h - lh, max(x_start, x_end), py_h + lh,
            fill="#ffffff", outline="#0f172a", width=1.2,
        )
        if is_door:
            _canvas_draw_lock(canvas, px_h, py_h + lock_offset, px_per_mm=px_per_mm)
    else:
        dir_y = 1.0 if scy_px >= py_h else -1.0
        canvas.create_rectangle(
            px_h - bh, py_h - bw, px_h + bh, py_h + bw,
            fill="#ffffff", outline="#0f172a", width=1.2,
        )
        y_start = py_h - dir_y * (bw * 0.45)
        y_end = py_h + dir_y * llen
        canvas.create_rectangle(
            px_h - lh, min(y_start, y_end), px_h + lh, max(y_start, y_end),
            fill="#ffffff", outline="#0f172a", width=1.2,
        )
        if is_door:
            _canvas_draw_lock(canvas, px_h + lock_offset, py_h, px_per_mm=px_per_mm)


def _canvas_draw_hinges(canvas, p1_px, p2_px, count, is_door, compact=False):
    if count <= 0:
        return
    dx, dy = p2_px[0] - p1_px[0], p2_px[1] - p1_px[1]
    seg_px = math.hypot(dx, dy)
    if seg_px < 8.0:
        return

    ux, uy = dx / seg_px, dy / seg_px
    nx, ny = -uy, ux

    if is_door:
        half_len = min(5.5, max(3.0, seg_px * 0.045)) if compact else min(9.0, max(5.0, seg_px * 0.045))
        half_thk, edge_ratio, fill_col = (2.6 if compact else 4.0), 0.10, "#1e293b"

        t0 = min(edge_ratio, max(0.06, (half_len + 3.0) / seg_px))
        t1 = 1.0 - t0
        ts = [0.5] if (count == 1 or t1 <= t0) else [t0 + i * (t1 - t0) / (count - 1) for i in range(count)]

        for t in ts:
            cx, cy = p1_px[0] + dx * t, p1_px[1] + dy * t
            corners = (
                cx - ux * half_len - nx * half_thk, cy - uy * half_len - ny * half_thk,
                cx + ux * half_len - nx * half_thk, cy + uy * half_len - ny * half_thk,
                cx + ux * half_len + nx * half_thk, cy + uy * half_len + ny * half_thk,
                cx - ux * half_len + nx * half_thk, cy - uy * half_len + ny * half_thk,
            )
            canvas.create_polygon(*corners, fill=fill_col, outline="#0f172a", width=1.0)
    else:
        is_vertical = abs(dy) >= abs(dx)
        if compact:
            half_len = min(7.6, max(4.4, seg_px * 0.064))
            half_thk = (1.7 / 1.5) if is_vertical else 1.7
        else:
            half_len = min(12.0, max(7.0, seg_px * 0.064))
            half_thk = 2.5

        half_len = min(half_len, seg_px * 0.22)
        t0, t1 = half_len / seg_px, 1.0 - half_len / seg_px
        ts = [0.5] if (count == 1 or t1 <= t0) else [t0, t1]

        for t in ts:
            cx, cy = p1_px[0] + dx * t, p1_px[1] + dy * t
            corners = (
                cx - ux * half_len - nx * half_thk, cy - uy * half_len - ny * half_thk,
                cx + ux * half_len - nx * half_thk, cy + uy * half_len - ny * half_thk,
                cx + ux * half_len + nx * half_thk, cy + uy * half_len + ny * half_thk,
                cx - ux * half_len + nx * half_thk, cy - uy * half_len + ny * half_thk,
            )
            canvas.create_polygon(*corners, fill="#475569", outline="#0f172a", width=1.0)
            cut_span = half_thk + 0.6
            canvas.create_line(
                cx - nx * cut_span, cy - ny * cut_span,
                cx + nx * cut_span, cy + ny * cut_span,
                fill="#ffffff", width=1.0
            )


def _canvas_draw_sandwich_hatch(canvas, x0, y0, x1, y1, compact=False, fill_color="#f1f5f9"):
    if x1 - x0 < 6 or y1 - y0 < 6:
        return
    canvas.create_rectangle(x0, y0, x1, y1, fill=fill_color, outline="")
    step = 7.0 if compact else 11.0
    s = x0 + y0 + step
    while s < x1 + y1:
        xa, xb = max(x0, s - y1), min(x1, s - y0)
        if xa < xb:
            canvas.create_line(xa, s - xa, xb, s - xb, fill="#64748b", width=1.0)
        s += step


def _canvas_draw_infill_badge(canvas, x0, y0, x1, y1, infill_info, compact=False, sandwich_bg="#ffffff"):
    """
    Отрисовка наименования СП / сэндвича строго внутри светового проёма:
      - для стеклопакетов (kind == 'glass') НЕ рисуется непрозрачный прямоугольник-подложка,
        поэтому текст никогда не затирает штапики, арочные рамы, импосты и шпросы;
      - для сэндвича подложка ограничена внутренним проёмом и опускается строго под слой 'struct_fg';
      - на малых/арочных проёмах шрифт уменьшается до 5 pt, при нехватке места текст сокращается
        до краткого кода + размера или краткого кода, чтобы не выходить на штапики.
    """
    bw, bh = x1 - x0, y1 - y0
    kind = infill_info.get('kind')
    short_label = infill_info.get('short_label', '')
    large_lines = infill_info.get('large_lines') or []

    def _lower_below_struct(item_id):
        try:
            canvas.tag_lower(item_id, "struct_fg")
        except Exception:
            pass

    if compact:
        if bw < 16 or bh < 14 or not short_label:
            return
        cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0

        if kind == 'glass':
            min_dim = min(bw, bh)
            if min_dim >= 22:
                mid_len = min(10.0, max(5.0, min_dim * 0.20))
                side_len, gap, inv_sq2 = mid_len * 0.62, max(2.4, mid_len * 0.34), 0.70710678
                slash_cy = cy - 6.0 if bh >= 32 else cy
                if slash_cy - mid_len * 0.5 >= y0 + 2.0:
                    for idx_line, length in ((-1, side_len), (0, mid_len), (1, side_len)):
                        ox = cx + idx_line * gap * inv_sq2
                        oy = slash_cy + idx_line * gap * inv_sq2
                        half = length * 0.5 * inv_sq2
                        canvas.create_line(ox - half, oy + half, ox + half, oy - half, fill="#0f172a", width=1.0)
                text_cy = cy + 5.5 if bh >= 32 else cy
            else:
                text_cy = cy
        else:
            text_cy = cy

        font_sz = 6 if (len(short_label) >= 6 and bw < 48) else 7
        if bw < 22:
            return

        txt_id = canvas.create_text(cx, text_cy, text=short_label, font=("Segoe UI", font_sz, "bold"), fill="#0f172a")
        bbox = canvas.bbox(txt_id)
        if bbox and ((bbox[2] - bbox[0]) > bw - 2 or (bbox[3] - bbox[1]) > bh - 2):
            canvas.itemconfigure(txt_id, font=("Segoe UI", 5, "bold"))
            bbox = canvas.bbox(txt_id)
        if bbox and ((bbox[2] - bbox[0]) > bw + 2 or (bbox[3] - bbox[1]) > bh + 2):
            canvas.delete(txt_id)
            return

        if kind == 'sandwich' and bbox:
            bx0 = max(x0 + 2.0, bbox[0] - 2.0)
            by0 = max(y0 + 2.0, bbox[1] - 1.0)
            bx1 = min(x1 - 2.0, bbox[2] + 2.0)
            by1 = min(y1 - 2.0, bbox[3] + 1.0)
            if bx1 > bx0 and by1 > by0:
                bg_id = canvas.create_rectangle(bx0, by0, bx1, by1, fill=sandwich_bg, outline="")
                canvas.tag_lower(bg_id, txt_id)
                _lower_below_struct(bg_id)
        return

    if bw < 26 or bh < 20 or not large_lines:
        return

    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    max_txt_w = max(20, int(bw - 10))
    max_txt_h = max(16, int(bh - 8))

    # Варианты текста от полного к компактному, чтобы никогда не наезжать на штапики/арки
    dim_line = large_lines[-1] if (len(large_lines) >= 2 and "×" in large_lines[-1]) else ""
    candidates = ["\n".join(large_lines)]
    if short_label and dim_line:
        candidates.append(f"{short_label}\n{dim_line}")
    if short_label:
        candidates.append(short_label)

    txt_id = None
    bbox = None
    fitted = False
    for cand_idx, cand_text in enumerate(candidates):
        start_fs = 9 if cand_idx == 0 else 7
        if txt_id is not None:
            canvas.delete(txt_id)
        font_sz = start_fs
        txt_id = canvas.create_text(
            cx, cy, text=cand_text, width=max_txt_w, justify=tk.CENTER,
            font=("Segoe UI", font_sz, "bold"), fill="#0f172a"
        )
        bbox = canvas.bbox(txt_id)
        while bbox and font_sz > 5:
            if (bbox[2] - bbox[0]) <= max_txt_w + 1 and (bbox[3] - bbox[1]) <= max_txt_h:
                break
            font_sz -= 1
            canvas.itemconfigure(txt_id, font=("Segoe UI", font_sz, "bold"))
            bbox = canvas.bbox(txt_id)
        if bbox and (bbox[2] - bbox[0]) <= bw - 4 and (bbox[3] - bbox[1]) <= bh - 4:
            fitted = True
            break

    if not bbox or not fitted:
        if txt_id is not None:
            canvas.delete(txt_id)
        return

    th = bbox[3] - bbox[1]
    if kind == 'glass' and bh >= th + 28 and bw >= 28:
        mid_len = min(13.0, max(6.5, min(bw, bh) * 0.14))
        new_top = bbox[1] + 7.0
        new_bot = bbox[3] + 7.0
        slash_cy = new_top - 8.0
        if new_bot <= y1 - 3.0 and (slash_cy - mid_len * 0.5) >= y0 + 3.0:
            canvas.move(txt_id, 0, 7.0)
            bbox = canvas.bbox(txt_id)
            side_len, gap, inv_sq2 = mid_len * 0.62, max(2.6, mid_len * 0.34), 0.70710678
            for idx_line, length in ((-1, side_len), (0, mid_len), (1, side_len)):
                ox = cx + idx_line * gap * inv_sq2
                oy = slash_cy + idx_line * gap * inv_sq2
                half = length * 0.5 * inv_sq2
                canvas.create_line(ox - half, oy + half, ox + half, oy - half, fill="#0f172a", width=1.1)

    # Для сэндвича — аккуратная подложка строго внутри проёма и НИЖЕ слоя профилей/штапиков
    if kind == 'sandwich' and bbox:
        bx0 = max(x0 + 2.0, bbox[0] - 3.0)
        by0 = max(y0 + 2.0, bbox[1] - 2.0)
        bx1 = min(x1 - 2.0, bbox[2] + 3.0)
        by1 = min(y1 - 2.0, bbox[3] + 2.0)
        if bx1 > bx0 and by1 > by0:
            bg_id = canvas.create_rectangle(bx0, by0, bx1, by1, fill=sandwich_bg, outline="")
            canvas.tag_lower(bg_id, txt_id)
            _lower_below_struct(bg_id)


def _canvas_draw_dim_label(canvas, x, y, text, color="#0f172a", bg="#ffffff", angle=0, font_size=9):
    est_w, est_h = len(text) * (font_size * 0.64) + 6, font_size + 4
    if angle == 90:
        canvas.create_rectangle(x - est_h / 2.0, y - est_w / 2.0, x + est_h / 2.0, y + est_w / 2.0, fill=bg, outline="")
        try:
            canvas.create_text(x, y, text=text, angle=90, font=("Segoe UI", font_size, "bold"), fill=color)
        except tk.TclError:
            canvas.create_text(x, y, text=text, font=("Segoe UI", max(7, font_size - 1), "bold"), fill=color)
    else:
        canvas.create_rectangle(x - est_w / 2.0, y - est_h / 2.0, x + est_w / 2.0, y + est_h / 2.0, fill=bg, outline="")
        canvas.create_text(x, y, text=text, font=("Segoe UI", font_size, "bold"), fill=color)


def _draw_large_dimensions(canvas, to_px, min_x, min_y, max_x, max_y,
                           left_dims, left_tier_cnt, right_dims, right_tier_cnt,
                           bottom_dims, bottom_tier_cnt, top_dims, top_tier_cnt,
                           tier_step=24):
    x0_px, y0_px = to_px(min_x, min_y)
    x1_px, y1_px = to_px(max_x, max_y)

    # 1. ЛЕВАЯ сторона (левые импосты + общий габарит высоты)
    outer_dim_x = x0_px - 20 - left_tier_cnt * tier_step
    canvas.create_line(x0_px - 3, y0_px, outer_dim_x - 4, y0_px, fill="#94a3b8", width=1.0)
    canvas.create_line(x0_px - 3, y1_px, outer_dim_x - 4, y1_px, fill="#94a3b8", width=1.0)

    for item in left_dims:
        dim_x = x0_px - 20 - item['tier'] * tier_step
        _, ay_px = to_px(min_x, item['axis'])
        _, oy_px = to_px(min_x, item['origin'])
        col = "#1d4ed8" if item['kind'] == 'frame' else "#0f766e"

        canvas.create_line(x0_px - 3, ay_px, dim_x - 4, ay_px, fill="#94a3b8", width=1.0)
        if abs(item['origin'] - min_y) > 1.0:
            canvas.create_line(x0_px - 3, oy_px, dim_x - 4, oy_px, fill="#94a3b8", width=1.0)

        canvas.create_line(dim_x, ay_px, dim_x, oy_px, fill=col, arrow=tk.BOTH, width=1.2)
        _canvas_draw_dim_label(canvas, dim_x, (oy_px + ay_px) / 2.0, f"{round(item['dist']):.0f}", color=col, angle=90, font_size=8)

    canvas.create_line(outer_dim_x, y1_px, outer_dim_x, y0_px, fill="#334155", arrow=tk.BOTH, width=1.3)
    _canvas_draw_dim_label(canvas, outer_dim_x, (y0_px + y1_px) / 2.0, f"{round(max_y - min_y):.0f}", color="#0f172a", angle=90, font_size=9)

    # 2. ПРАВАЯ сторона (правые и вынесенные импосты / створочные импосты)
    for item in right_dims:
        dim_x = x1_px + 20 + item['tier'] * tier_step
        _, ay_px = to_px(max_x, item['axis'])
        _, oy_px = to_px(max_x, item['origin'])
        col = "#1d4ed8" if item['kind'] == 'frame' else "#0f766e"

        canvas.create_line(x1_px + 3, ay_px, dim_x + 4, ay_px, fill="#94a3b8", width=1.0)
        canvas.create_line(x1_px + 3, oy_px, dim_x + 4, oy_px, fill="#94a3b8", width=1.0)
        canvas.create_line(dim_x, ay_px, dim_x, oy_px, fill=col, arrow=tk.BOTH, width=1.2)
        _canvas_draw_dim_label(canvas, dim_x, (oy_px + ay_px) / 2.0, f"{round(item['dist']):.0f}", color=col, angle=90, font_size=8)

    # 3. НИЖНЯЯ сторона (вертикальные импосты + общий габарит ширины)
    outer_dim_y = y0_px + 20 + bottom_tier_cnt * tier_step
    canvas.create_line(x0_px, y0_px + 3, x0_px, outer_dim_y + 4, fill="#94a3b8", width=1.0)
    canvas.create_line(x1_px, y0_px + 3, x1_px, outer_dim_y + 4, fill="#94a3b8", width=1.0)

    for item in bottom_dims:
        dim_y = y0_px + 20 + item['tier'] * tier_step
        ax_px, _ = to_px(item['axis'], min_y)
        ox_px, _ = to_px(item['origin'], min_y)
        col = "#1d4ed8" if item['kind'] == 'frame' else "#0f766e"

        canvas.create_line(ax_px, y0_px + 3, ax_px, dim_y + 4, fill="#94a3b8", width=1.0)
        if abs(item['origin'] - min_x) > 1.0:
            canvas.create_line(ox_px, y0_px + 3, ox_px, dim_y + 4, fill="#94a3b8", width=1.0)

        canvas.create_line(ox_px, dim_y, ax_px, dim_y, fill=col, arrow=tk.BOTH, width=1.2)
        _canvas_draw_dim_label(canvas, (ox_px + ax_px) / 2.0, dim_y, f"{round(item['dist']):.0f}", color=col, angle=0, font_size=8)

    canvas.create_line(x0_px, outer_dim_y, x1_px, outer_dim_y, fill="#334155", arrow=tk.BOTH, width=1.3)
    _canvas_draw_dim_label(canvas, (x0_px + x1_px) / 2.0, outer_dim_y, f"{round(max_x - min_x):.0f} мм", color="#0f172a", angle=0, font_size=9)

    # 4. ВЕРХНЯЯ сторона (вертикальные импосты в верхней зоне / фрамугах)
    for item in top_dims:
        dim_y = y1_px - 20 - item['tier'] * tier_step
        ax_px, _ = to_px(item['axis'], max_y)
        ox_px, _ = to_px(item['origin'], max_y)
        col = "#1d4ed8" if item['kind'] == 'frame' else "#0f766e"

        canvas.create_line(ax_px, y1_px - 3, ax_px, dim_y - 4, fill="#94a3b8", width=1.0)
        canvas.create_line(ox_px, y1_px - 3, ox_px, dim_y - 4, fill="#94a3b8", width=1.0)
        canvas.create_line(ox_px, dim_y, ax_px, dim_y, fill=col, arrow=tk.BOTH, width=1.2)
        _canvas_draw_dim_label(canvas, (ox_px + ax_px) / 2.0, dim_y, f"{round(item['dist']):.0f}", color=col, angle=0, font_size=8)


def draw_construction_on_canvas(canvas, data, compact=False):
    canvas.delete("all")
    if not data or not data.get("parts"):
        return

    parts = data["parts"]
    bead_parts = data.get("beads") or []
    openings = data.get("openings") or {}
    infill_rows = data.get("infill") or []
    kolvo_kon = int(data.get("kolvo_kon") or 1)
    door_hinges_base3 = int(data.get("door_hinges_base3") or 0)
    kon_color_fallback = clean_str((data.get("meta") or {}).get("COLOR"))

    parsed, all_x, all_y = [], [], []
    for p in parts:
        poly = parse_geometry_points(p.get("GEOMETRY"))
        base = parse_geometry_points(p.get("GEOMETRYB"))
        if not poly and len(base) >= 2:
            poly = base
        if not poly:
            continue
        for x, y in poly:
            all_x.append(x)
            all_y.append(y)
        parsed.append((p, poly, base))

    if not all_x or not all_y:
        return

    matched_infills = (
        _match_infill_to_cells(_extract_opening_cells(parsed, bead_parts), infill_rows, kolvo_kon=kolvo_kon)
        if infill_rows else []
    )

    default_profile_fill = resolve_profile_pale_color(kon_color_fallback)
    rama_profile_colors = {}
    for p, _poly, _base in parsed:
        if int(p.get("PROFILTYPE") or 0) not in (1, 2, 3):
            continue
        if "порог" in clean_str(p.get("MATNAME")).lower():
            continue
        col_hex = resolve_profile_pale_color(p.get("MATCOLOR"), kon_color_fallback)
        rid = p.get("RAMAID")
        if col_hex != '#ffffff':
            if rid is not None and rid not in rama_profile_colors:
                rama_profile_colors[rid] = col_hex
            if default_profile_fill == '#ffffff':
                default_profile_fill = col_hex
        elif rid is not None and rid not in rama_profile_colors:
            rama_profile_colors[rid] = '#ffffff'

    min_x, max_x = min(all_x), max(all_x)
    min_y, max_y = min(all_y), max(all_y)
    w_mm, h_mm = max(max_x - min_x, 1.0), max(max_y - min_y, 1.0)

    tier_step = 24
    left_dims, left_tier_cnt = [], 0
    right_dims, right_tier_cnt = [], 0
    bottom_dims, bottom_tier_cnt = [], 0
    top_dims, top_tier_cnt = [], 0
    if not compact:
        (
            left_dims, left_tier_cnt,
            right_dims, right_tier_cnt,
            bottom_dims, bottom_tier_cnt,
            top_dims, top_tier_cnt,
        ) = _collect_large_dimensions(
            parsed, min_x, min_y, max_x, max_y
        )

    cw, ch = canvas.winfo_width(), canvas.winfo_height()
    if cw < 40:
        cw = int(float(canvas.cget("width") or (210 if compact else 480)))
    if ch < 40:
        ch = int(float(canvas.cget("height") or (210 if compact else 480)))

    if compact:
        pad_l, pad_r, pad_t, pad_b = 30, 10, 10, 24
    else:
        pad_l = 42 + (left_tier_cnt + 1) * tier_step
        pad_r = (42 + right_tier_cnt * tier_step) if right_tier_cnt > 0 else 28
        pad_b = 34 + (bottom_tier_cnt + 1) * tier_step
        pad_t = (34 + top_tier_cnt * tier_step) if top_tier_cnt > 0 else 24

    avail_w, avail_h = max(cw - pad_l - pad_r, 30), max(ch - pad_t - pad_b, 30)
    scale = min(avail_w / w_mm, avail_h / h_mm)
    draw_w, draw_h = w_mm * scale, h_mm * scale
    off_x, off_y = pad_l + (avail_w - draw_w) / 2.0, pad_t + (avail_h - draw_h) / 2.0

    def to_px(x_mm, y_mm):
        return off_x + (x_mm - min_x) * scale, off_y + (max_y - y_mm) * scale

    def flat_px(pts):
        out = []
        for x, y in pts:
            px, py = to_px(x, y)
            out.extend((px, py))
        return out

    # 1. Фон стекла
    ramas_base = {}
    for p, _poly, base in parsed:
        if int(p.get("PROFILTYPE") or 0) == 1 and len(base) >= 2:
            ramas_base.setdefault(p.get("RAMAID"), []).append(base)
    for _rid, segs in ramas_base.items():
        contour = _chain_polylines(segs)
        if len(contour) >= 3:
            canvas.create_polygon(flat_px(contour), fill="#e0f2fe", outline="", width=0)

    # 2. Заливка и штриховка сэндвич-панелей
    sandwich_fills = {}
    for idx_inf, inf in enumerate(matched_infills):
        if inf['kind'] == 'sandwich':
            sw_fill = (
                "#f1f5f9"
                if compact
                else _resolve_sandwich_fill_color(inf, rama_profile_colors, default_profile_fill)
            )
            sandwich_fills[idx_inf] = sw_fill
            box_mm = inf['box']
            x0_p, y1_p = to_px(box_mm[0], box_mm[1])
            x1_p, y0_p = to_px(box_mm[2], box_mm[3])
            _canvas_draw_sandwich_hatch(canvas, x0_p, y0_p, x1_p, y1_p, compact=compact, fill_color=sw_fill)

    # 3. Профили (рама/порог -> импост/штульп -> створка)
    profile_w = 1.0 if compact else 1.2
    for target_ptype in (1, 3, 2):
        for p, poly, _base in parsed:
            if int(p.get("PROFILTYPE") or 0) != target_ptype:
                continue
            mname = clean_str(p.get("MATNAME")).lower()
            if target_ptype == 1 and "порог" in mname:
                fill_col = "#94a3b8"
            else:
                fill_col = resolve_profile_pale_color(p.get("MATCOLOR"), kon_color_fallback)

            if len(poly) >= 3:
                canvas.create_polygon(flat_px(poly), fill=fill_col, outline="#1e293b", width=profile_w, tags=("struct_fg",))
            elif len(poly) == 2:
                canvas.create_line(flat_px(poly), fill="#1e293b", width=2.0, tags=("struct_fg",))

    # 3.1. Штапики (только на большом чертеже, поверх стеклопакетов/сэндвича)
    if not compact and bead_parts:
        for bp in bead_parts:
            poly = parse_geometry_points(bp.get("GEOMETRY"))
            if not poly:
                poly = parse_geometry_points(bp.get("GEOMETRYB"))
            if not poly:
                continue
            fill_col = resolve_profile_pale_color(bp.get("MATCOLOR"), kon_color_fallback)
            if len(poly) >= 3:
                canvas.create_polygon(flat_px(poly), fill=fill_col, outline="#1e293b", width=profile_w, tags=("struct_fg",))
            elif len(poly) == 2:
                canvas.create_line(flat_px(poly), fill="#1e293b", width=profile_w, tags=("struct_fg",))

    # 4. Створки: линии открывания, ручки, петли
    sashes = {}
    for p, poly, base in parsed:
        if int(p.get("PROFILTYPE") or 0) == 2:
            sashes.setdefault((p.get("RAMAID"), p.get("OBJID")), []).append((p, poly, base))

    sash_entries, door_sash_count = [], 0
    for _skey, sash_bars in sashes.items():
        open_info = handle_bar = fallback_open_type = None
        for p, poly, base in sash_bars:
            cd_base = clean_str(p.get("CODE_DETAL")).split()[0] if clean_str(p.get("CODE_DETAL")) else ""
            if cd_base in openings:
                open_info = openings[cd_base]
            if _is_truthy_flag(p.get("RUCHKA")):
                handle_bar = (p, poly, base)
            if p.get("OPENTYPE") not in (None, "", "\\N"):
                try:
                    fallback_open_type = int(p.get("OPENTYPE"))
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

    open_w = 1.0 if compact else 1.2
    for sash_bars, open_info, handle_bar, fallback_open_type, is_door in sash_entries:
        s_xs = [pt[0] for _, poly, _ in sash_bars for pt in poly]
        s_ys = [pt[1] for _, poly, _ in sash_bars for pt in poly]
        if not s_xs or not s_ys:
            continue
        sx_min, sx_max, sy_min, sy_max = min(s_xs), max(s_xs), min(s_ys), max(s_ys)
        ux, uy = sorted({round(x, 1) for x in s_xs}), sorted({round(y, 1) for y in s_ys})
        ix0, ix1 = (ux[1], ux[-2]) if len(ux) >= 4 else (sx_min + 55, sx_max - 55)
        iy0, iy1 = (uy[1], uy[-2]) if len(uy) >= 4 else (sy_min + 55, sy_max - 55)

        tname, napr = (open_info or {}).get("type", ""), (open_info or {}).get("napr", "")
        if not tname and (fallback_open_type or handle_bar):
            if fallback_open_type == 4:
                tname = "О"
            else:
                tname = "П"
                if fallback_open_type == 2 or (handle_bar and clean_str(handle_bar[0].get("ORIENT")) == "Л"):
                    napr = "Пр"
                elif fallback_open_type == 1 or (handle_bar and clean_str(handle_bar[0].get("ORIENT")) == "П"):
                    napr = "Лв"

        if tname in ("П", "ПО"):
            if napr == "Пр":
                canvas.create_line(*to_px(ix1, iy0), *to_px(ix0, (iy0 + iy1) / 2.0), *to_px(ix1, iy1),
                                   fill="#2563eb", width=open_w)
            elif napr == "Лв":
                canvas.create_line(*to_px(ix0, iy0), *to_px(ix1, (iy0 + iy1) / 2.0), *to_px(ix0, iy1),
                                   fill="#2563eb", width=open_w)
        if tname in ("ПО", "О"):
            canvas.create_line(*to_px(ix0, iy0), *to_px((ix0 + ix1) / 2.0, iy1), *to_px(ix1, iy0),
                               fill="#2563eb", width=open_w)

        if handle_bar:
            hp, hpoly, _hbase = handle_bar
            px_h, py_h = to_px(
                sum(pt[0] for pt in hpoly) / len(hpoly),
                sum(pt[1] for pt in hpoly) / len(hpoly),
            )
            is_h_handle = clean_str(hp.get("ORIENT2")).upper() == "H"
            if compact:
                h_half, h_w = 5, 2.6
                if is_h_handle:
                    canvas.create_line(px_h - h_half, py_h, px_h + h_half, py_h, fill="#dc2626", width=h_w, capstyle=tk.ROUND)
                else:
                    canvas.create_line(px_h, py_h - h_half, px_h, py_h + h_half, fill="#dc2626", width=h_w, capstyle=tk.ROUND)
            else:
                scx_px, scy_px = to_px((sx_min + sx_max) / 2.0, (sy_min + sy_max) / 2.0)
                _canvas_draw_handle(
                    canvas, px_h, py_h, scx_px, scy_px,
                    is_horizontal=is_h_handle, is_door=is_door, px_per_mm=scale
                )

        hinge_seg = _find_hinge_segment(sash_bars, handle_bar, tname, napr, sx_min, sx_max, sy_min, sy_max)
        if hinge_seg:
            if is_door:
                hinge_cnt = base3_hinges_per_door
                if hinge_cnt <= 0 and open_info:
                    m = re.search(r'(\d+)\s*шт', open_info.get("name", "").lower())
                    if m:
                        hinge_cnt = max(2, int(m.group(1)))
                hinge_cnt = hinge_cnt if hinge_cnt > 0 else 3
            else:
                hinge_cnt = 2
            _canvas_draw_hinges(canvas, to_px(*hinge_seg[0]), to_px(*hinge_seg[1]), hinge_cnt, is_door, compact=compact)

    # 5. Надписи заполнения поверх линий открывания
    for idx_inf, inf in enumerate(matched_infills):
        box_mm = inf['box']
        x0_p, y1_p = to_px(box_mm[0], box_mm[1])
        x1_p, y0_p = to_px(box_mm[2], box_mm[3])
        sw_fill = sandwich_fills.get(idx_inf, "#f1f5f9")
        sw_badge_bg = "#ffffff" if sw_fill == "#f1f5f9" else sw_fill
        _canvas_draw_infill_badge(canvas, x0_p, y0_p, x1_p, y1_p, inf, compact=compact, sandwich_bg=sw_badge_bg)

    # 6. Размерные линии
    if compact:
        x0_px, y0_px = to_px(min_x, min_y)
        x1_px, y1_px = to_px(max_x, max_y)

        dim_y = y0_px + 7
        canvas.create_line(x0_px, dim_y, x1_px, dim_y, fill="#475569", width=1.0)
        canvas.create_line(x0_px, dim_y - 2, x0_px, dim_y + 2, fill="#475569", width=1.0)
        canvas.create_line(x1_px, dim_y - 2, x1_px, dim_y + 2, fill="#475569", width=1.0)
        canvas.create_text((x0_px + x1_px) / 2.0, dim_y + 8, text=f"{round(w_mm):.0f}",
                           font=("Segoe UI", 8, "bold"), fill="#0f172a")

        dim_x = x0_px - 7
        canvas.create_line(dim_x, y1_px, dim_x, y0_px, fill="#475569", width=1.0)
        canvas.create_line(dim_x - 2, y1_px, dim_x + 2, y1_px, fill="#475569", width=1.0)
        canvas.create_line(dim_x - 2, y0_px, dim_x + 2, y0_px, fill="#475569", width=1.0)
        try:
            canvas.create_text(dim_x - 10, (y0_px + y1_px) / 2.0, text=f"{round(h_mm):.0f}",
                               angle=90, font=("Segoe UI", 8, "bold"), fill="#0f172a")
        except tk.TclError:
            canvas.create_text(dim_x - 13, (y0_px + y1_px) / 2.0, text=f"{round(h_mm):.0f}",
                               font=("Segoe UI", 7, "bold"), fill="#0f172a")
    else:
        _draw_large_dimensions(
            canvas, to_px, min_x, min_y, max_x, max_y,
            left_dims, left_tier_cnt, right_dims, right_tier_cnt,
            bottom_dims, bottom_tier_cnt, top_dims, top_tier_cnt,
            tier_step=tier_step
        )


# ================== ВИДЖЕТ ОДИНОЧНОЙ КОНСТРУКЦИИ ==================
class ConstructionCanvas(tk.Frame):
    def __init__(self, parent, bg="#ffffff", compact=False):
        super().__init__(parent, bg=bg)
        self.data = None
        self.compact = compact

        self.lbl_title = tk.Label(
            self, text="Конструкция не выбрана", bg="#1e293b", fg="#f8fafc",
            font=("Segoe UI", 9, "bold"), anchor="w", padx=8, pady=4,
        )
        self.lbl_title.pack(side=tk.TOP, fill=tk.X)

        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0)
        self.canvas.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.canvas.bind("<Configure>", lambda _e: self.redraw())

    def set_data(self, data):
        self.data = data
        if not data or not data.get("parts"):
            self.lbl_title.configure(text="Геометрия конструкции не найдена")
            self.canvas.delete("all")
            return
        meta = data.get("meta") or {}
        color = clean_str(meta.get("COLOR"))
        kolvo = data.get("kolvo_kon") or meta.get("KOLVO")
        door_hinges = data.get("door_hinges_base3") or 0
        extra = []
        if color:
            extra.append(f"Цвет: {color}")
        if kolvo:
            extra.append(f"Кол-во: {kolvo} шт.")
        if door_hinges > 0:
            extra.append(f"Петли дв.: {door_hinges} шт.")
        extra_str = ("  |  " + "  •  ".join(extra)) if extra else ""
        self.lbl_title.configure(text=f"Заказ {data.get('zaknum', '')} — Конструкция {data.get('konnum', '')}{extra_str}")
        self.redraw()

    def load_construction(self, zaknum, konnum):
        try:
            data = fetch_construction_geometry(zaknum, konnum)
        except Exception as e:
            self.data = None
            self.lbl_title.configure(text=f"Ошибка чтения геометрии: {e}")
            self.canvas.delete("all")
            return False
        if not data:
            self.data = None
            self.lbl_title.configure(text=f"Заказ {zaknum}, К{konnum}: геометрия в BASE7 не найдена")
            self.canvas.delete("all")
            return False
        self.set_data(data)
        return True

    def clear(self):
        self.data = None
        self.lbl_title.configure(text="Конструкция не выбрана")
        self.canvas.delete("all")

    def redraw(self):
        draw_construction_on_canvas(self.canvas, self.data, compact=self.compact)


# ================== ОКНО С ПЛИТКОЙ КВАДРАТНЫХ ЭСКИЗОВ ЗАКАЗА ==================
class OrderConstructionsPopup(tk.Toplevel):
    TILE_SIZE = 228
    TILE_PAD = 6

    def __init__(self, parent, zaknum, order_info=None):
        super().__init__(parent)
        self.zaknum = str(zaknum or "").strip()
        self.order_info = order_info or {}
        self.constructions = []
        self.tile_widgets = []
        self._current_cols = 0
        self._list_mode = False
        self._scroll_win_id = None

        self.title(f"Эскизы конструкций — Заказ {self.zaknum}")
        self.transient(parent)
        self.configure(bg="#e2e8f0")

        self._build_ui()
        self.bind("<Escape>", lambda _e: self.destroy())
        self.bind("<MouseWheel>", self._on_mousewheel)
        self.bind("<Button-4>", lambda _e: self.scroll_canvas.yview_scroll(-2, "units"))
        self.bind("<Button-5>", lambda _e: self.scroll_canvas.yview_scroll(2, "units"))

        self._load_and_render()

    def _build_ui(self):
        hdr = tk.Frame(self, bg="#0f172a", padx=10, pady=6)
        hdr.pack(side=tk.TOP, fill=tk.X)

        info_parts = [f"Заказ: {self.zaknum}"]
        if self.order_info.get("seriya"):
            info_parts.append(str(self.order_info["seriya"]))
        if self.order_info.get("color"):
            info_parts.append(str(self.order_info["color"]))
        izd_cnt = self.order_info.get("izdel") or self.order_info.get("kolvo")
        if izd_cnt:
            info_parts.append(f"Изделий: {izd_cnt}")

        tk.Label(
            hdr, text="   •   ".join(info_parts), bg="#0f172a", fg="#f8fafc",
            font=("Segoe UI", 10, "bold"), anchor="w",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        tk.Button(
            hdr, text="✕ Закрыть", command=self.destroy,
            bg="#334155", fg="#f8fafc", activebackground="#475569", activeforeground="#ffffff",
            font=("Segoe UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=2, cursor="hand2"
        ).pack(side=tk.RIGHT)

        adress_txt = clean_str(self.order_info.get("adress"))
        if adress_txt:
            addr_bar = tk.Frame(self, bg="#1e293b", padx=10, pady=4)
            addr_bar.pack(side=tk.TOP, fill=tk.X)
            tk.Label(
                addr_bar,
                text=f"📍 Адрес объекта: {adress_txt}",
                bg="#1e293b",
                fg="#e2e8f0",
                font=("Segoe UI", 9),
                anchor="w",
            ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        body = tk.Frame(self, bg="#e2e8f0")
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.scroll_canvas = tk.Canvas(body, bg="#e2e8f0", highlightthickness=0)
        self.vsb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.scroll_canvas.yview)
        self.scroll_canvas.configure(yscrollcommand=self.vsb.set)
        self.vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.scroll_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.grid_frame = tk.Frame(self.scroll_canvas, bg="#e2e8f0", padx=6, pady=6)
        self._scroll_win_id = self.scroll_canvas.create_window((0, 0), window=self.grid_frame, anchor="nw")
        self.grid_frame.bind(
            "<Configure>",
            lambda _e: self.scroll_canvas.configure(scrollregion=self.scroll_canvas.bbox("all"))
        )
        self.scroll_canvas.bind("<Configure>", self._on_scroll_canvas_resize)

        self.lbl_footer = tk.Label(
            self, text="Загрузка геометрии конструкций из BASE7...", bg="#f1f5f9", fg="#475569",
            font=("Segoe UI", 8), anchor="w", padx=10, pady=4,
        )
        self.lbl_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _on_mousewheel(self, event):
        if event.delta:
            steps = int(-1 * (event.delta / 120))
            self.scroll_canvas.yview_scroll(steps if steps != 0 else (-1 if event.delta > 0 else 1), "units")

    def _load_and_render(self):
        try:
            self.constructions = fetch_order_constructions_geometry(self.zaknum)
        except Exception as e:
            self.geometry("460x180")
            tk.Label(
                self.grid_frame, text=f"Ошибка чтения геометрии из {SRC_DB}.BASE7:\n{e}",
                bg="#e2e8f0", fg="#b91c1c", font=("Segoe UI", 9, "bold"), padx=16, pady=20
            ).pack()
            self.lbl_footer.configure(text="Ошибка БД")
            return

        if not self.constructions:
            try:
                non_constr = fetch_order_non_construction_items(self.zaknum)
            except Exception as e:
                non_constr = None
                self.geometry("480x180")
                tk.Label(
                    self.grid_frame, text=f"Ошибка чтения состава заказа из БД:\n{e}",
                    bg="#e2e8f0", fg="#b91c1c", font=("Segoe UI", 9, "bold"), padx=16, pady=20
                ).pack()
                self.lbl_footer.configure(text="Ошибка БД")
                return

            has_any = bool(
                non_constr and (
                    non_constr.get("moskitki")
                    or non_constr.get("base7_groups")
                    or non_constr.get("glass_items")
                    or non_constr.get("base3_items")
                )
            )
            if has_any:
                self._render_non_construction_view(non_constr)
                return

            self.geometry("500x170")
            tk.Label(
                self.grid_frame,
                text=f"По заказу «{self.zaknum}» не найдено ни конструкций с геометрией,\n"
                     f"ни москитных сеток, ни комплектующих (BASE7 / BASE10 / BASE6 / BASE3).",
                bg="#e2e8f0", fg="#475569", font=("Segoe UI", 9, "bold"), padx=16, pady=24, justify=tk.CENTER,
            ).pack()
            self.lbl_footer.configure(text="Конструкций: 0")
            return

        n = len(self.constructions)
        scr_w, scr_h = self.winfo_screenwidth(), self.winfo_screenheight()
        step_px = self.TILE_SIZE + self.TILE_PAD * 2
        max_cols = max(1, min(5, (scr_w - 140) // step_px))
        init_cols = max(1, min(n, max_cols))
        init_rows = math.ceil(n / init_cols)

        win_w = max(360, min(scr_w - 80, init_cols * step_px + 38))
        win_h = max(310, min(int(scr_h * 0.82), init_rows * step_px + 112))

        try:
            px = self.master.winfo_rootx() + (self.master.winfo_width() - win_w) // 2
            py = self.master.winfo_rooty() + (self.master.winfo_height() - win_h) // 2
        except Exception:
            px, py = (scr_w - win_w) // 2, (scr_h - win_h) // 2
        self.geometry(f"{win_w}x{win_h}+{max(20, min(px, scr_w - win_w - 20))}+{max(20, min(py, scr_h - win_h - 40))}")
        self.minsize(step_px + 42, step_px + 90)

        for c_data in self.constructions:
            self.tile_widgets.append((self._create_square_tile(c_data), c_data))

        self._layout_tiles(init_cols)
        self.lbl_footer.configure(
            text=f"Конструкций в заказе: {n}   •   Двойной клик по эскизу — крупный чертёж с размерами   •   Esc — закрыть"
        )

    def _create_square_tile(self, c_data):
        card = tk.Frame(
            self.grid_frame, width=self.TILE_SIZE, height=self.TILE_SIZE,
            bg="#ffffff", highlightthickness=1, highlightbackground="#94a3b8",
        )
        card.pack_propagate(False)

        knum, kolvo = c_data.get("konnum", ""), int(c_data.get("kolvo_kon") or 1)
        title_txt = f"К{knum}" + (f"  ×{kolvo} шт." if kolvo > 1 else "  (1 шт.)")
        top = tk.Label(card, text=title_txt, bg="#f1f5f9", fg="#0f172a",
                       font=("Segoe UI", 8, "bold"), anchor="w", padx=6, pady=2)
        top.pack(side=tk.TOP, fill=tk.X)

        cv = tk.Canvas(card, width=self.TILE_SIZE - 2, height=self.TILE_SIZE - 22, bg="#ffffff", highlightthickness=0)
        cv.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        draw_construction_on_canvas(cv, c_data, compact=True)

        for w in (card, top, cv):
            w.bind("<Double-1>", lambda _e, d=c_data: self._open_large_view(d))
        return card

    def _layout_tiles(self, cols):
        cols = max(1, int(cols))
        if cols == self._current_cols:
            return
        self._current_cols = cols
        for idx, (tile, _data) in enumerate(self.tile_widgets):
            tile.grid(row=idx // cols, column=idx % cols, padx=self.TILE_PAD, pady=self.TILE_PAD, sticky="nw")

    def _render_non_construction_view(self, summary):
        self._list_mode = True
        moskitki = summary.get("moskitki") or []
        b7_groups = summary.get("base7_groups") or {}
        glass_items = summary.get("glass_items") or []
        b3_items = summary.get("base3_items") or []

        # Определяем понятный заголовок окна и сводку разделов
        summary_badges = []
        title_tags = []
        if moskitki:
            tot_ms = sum(int(x.get("kolvo") or 0) for x in moskitki)
            summary_badges.append(f"Москитные сетки: {tot_ms} шт.")
            title_tags.append("Москитные сетки")

        for cat_key, cat_title, _cat_col in NON_CONSTR_CATEGORY_META:
            items = b7_groups.get(cat_key) or []
            if items:
                tot_q = sum(int(x.get("qty") or 0) for x in items)
                tot_m = sum(float(x.get("total_m") or 0.0) for x in items)
                summary_badges.append(f"{cat_title}: {tot_q} шт. ({tot_m:.2f} м)")
                title_tags.append(cat_title)

        if glass_items:
            tot_gl = sum(int(x.get("kolvo") or 0) for x in glass_items)
            summary_badges.append(f"Стеклопакеты / Сэндвич: {tot_gl} шт.")
            title_tags.append("Стеклопакеты / Сэндвич")

        if b3_items:
            summary_badges.append(f"Комплектующие: {len(b3_items)} поз.")
            title_tags.append("Комплектующие")

        hdr_prefix = " + ".join(title_tags[:3]) if title_tags else "Состав заказа"
        self.title(f"{hdr_prefix} — Заказ {self.zaknum}")

        # Верхняя информационная плашка
        banner = tk.Frame(self.grid_frame, bg="#fef3c7", highlightthickness=1, highlightbackground="#f59e0b", padx=10, pady=6)
        banner.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))
        tk.Label(
            banner,
            text="Эскизов окон/дверей в заказе нет   •   " + "   |   ".join(summary_badges),
            bg="#fef3c7", fg="#78350f", font=("Segoe UI", 9, "bold"), anchor="w", justify=tk.LEFT,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        total_rows_visual = 0

        def _add_section_table(section_title, header_bg, cols_spec, row_tuples):
            nonlocal total_rows_visual
            card = tk.Frame(
                self.grid_frame, bg="#ffffff", highlightthickness=1, highlightbackground="#94a3b8"
            )
            card.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))

            tk.Label(
                card, text=section_title, bg=header_bg, fg="#ffffff",
                font=("Segoe UI", 9, "bold"), anchor="w", padx=10, pady=5,
            ).pack(side=tk.TOP, fill=tk.X)

            tbl_wrap = tk.Frame(card, bg="#ffffff")
            tbl_wrap.pack(side=tk.TOP, fill=tk.X)

            vis_h = max(1, min(len(row_tuples), 14))
            total_rows_visual += vis_h + 2

            tree = ttk.Treeview(
                tbl_wrap,
                columns=[c[0] for c in cols_spec],
                show="headings",
                height=vis_h,
                selectmode="browse",
            )
            for cid, ctitle, cw, canchor, cstretch in cols_spec:
                tree.heading(cid, text=ctitle)
                tree.column(cid, width=cw, minwidth=min(cw, 40), anchor=canchor, stretch=cstretch)

            tree.tag_configure("even", background="#ffffff")
            tree.tag_configure("odd", background="#f8fafc")

            for idx, rvals in enumerate(row_tuples):
                tree.insert("", tk.END, values=rvals, tags=("even" if idx % 2 == 0 else "odd",))

            if len(row_tuples) > 14:
                sb = ttk.Scrollbar(tbl_wrap, orient=tk.VERTICAL, command=tree.yview)
                tree.configure(yscrollcommand=sb.set)
                sb.pack(side=tk.RIGHT, fill=tk.Y)
            tree.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 1. Москитные сетки (BASE10)
        if moskitki:
            tot_ms = sum(int(x.get("kolvo") or 0) for x in moskitki)
            ms_cols = [
                ("kon",    "К",                46, tk.CENTER, False),
                ("name",   "Москитная сетка", 260, tk.W,      True),
                ("dims",   "Габариты (мм)",   120, tk.CENTER, False),
                ("cut",    "Пиление (мм)",    135, tk.CENTER, False),
                ("kolvo",  "Кол-во",           64, tk.CENTER, False),
                ("color",  "Цвет",            140, tk.W,      False),
            ]
            ms_rows = []
            for m in moskitki:
                l_s, h_s = _fmt_dim_mm(m["l"]), _fmt_dim_mm(m["h"])
                lc_s, hc_s = _fmt_dim_mm(m["l_cut"]), _fmt_dim_mm(m["h_cut"])
                dims_txt = f"{l_s} × {h_s}" if (l_s and h_s) else "—"
                cut_txt = f"{lc_s} × {hc_s} (-{m['deduct']})" if (lc_s and hc_s) else "—"
                ms_rows.append((
                    f"К{m['kon']}" if m["kon"] else "",
                    m["name"],
                    dims_txt,
                    cut_txt,
                    f"{m['kolvo']} шт.",
                    m["color"] or "—",
                ))
            _add_section_table(f"🦟 Москитные сетки (BASE10) — всего {tot_ms} шт.", "#0f766e", ms_cols, ms_rows)

        # 2. Подоконники, отливы, козырьки, доборки, штапики, прочие профили (BASE7)
        b7_cols = [
            ("matname",  "Наименование",  330, tk.W,      True),
            ("length",   "Размер (мм)",   105, tk.E,      False),
            ("qty",      "Кол-во",         75, tk.CENTER, False),
            ("total_m",  "Итого (м)",      90, tk.E,      False),
            ("matcolor", "Цвет",          160, tk.W,      False),
        ]
        for cat_key, cat_title, cat_bg in NON_CONSTR_CATEGORY_META:
            items = b7_groups.get(cat_key) or []
            if not items:
                continue
            tot_q = sum(int(x.get("qty") or 0) for x in items)
            tot_m = sum(float(x.get("total_m") or 0.0) for x in items)
            b7_rows = [
                (
                    it["matname"],
                    _fmt_dim_mm(it["length_mm"]),
                    f"{it['qty']} шт.",
                    f"{it['total_m']:.2f}",
                    it["matcolor"] or "—",
                )
                for it in items
            ]
            _add_section_table(
                f"📏 {cat_title} (BASE7) — {tot_q} шт. / {tot_m:.2f} м",
                cat_bg, b7_cols, b7_rows,
            )

        # 3. Стеклопакеты / Сэндвич (BASE6)
        if glass_items:
            tot_gl = sum(int(x.get("kolvo") or 0) for x in glass_items)
            gl_cols = [
                ("kon",    "К",                         46, tk.CENTER, False),
                ("spname", "Формула / Наименование",   330, tk.W,      True),
                ("dims",   "Габариты L × H (мм)",      135, tk.CENTER, False),
                ("kolvo",  "Кол-во",                    70, tk.CENTER, False),
                ("color",  "Цвет",                     150, tk.W,      False),
            ]
            gl_rows = []
            for g in glass_items:
                l_s, h_s = _fmt_dim_mm(g["l"]), _fmt_dim_mm(g["h"])
                gl_rows.append((
                    f"К{g['kon']}" if g["kon"] else "",
                    g["spname"],
                    f"{l_s} × {h_s}" if (l_s and h_s) else "—",
                    f"{g['kolvo']} шт.",
                    g["color"] or "—",
                ))
            _add_section_table(f"🪟 Стеклопакеты и сэндвич (BASE6) — всего {tot_gl} шт.", "#1d4ed8", gl_cols, gl_rows)

        # 4. Резерв комплектующих (BASE3)
        if b3_items:
            b3_cols = [
                ("matart",   "Артикул",       120, tk.W,      False),
                ("matname",  "Наименование",  360, tk.W,      True),
                ("kolvo",    "Кол-во",         85, tk.E,      False),
                ("edizm",    "Ед.",            60, tk.CENTER, False),
                ("matcolor", "Цвет",          140, tk.W,      False),
            ]
            b3_rows = [
                (
                    it["matart"],
                    it["matname"],
                    f"{it['kolvo']:g}",
                    it["edizm"],
                    it["matcolor"] or "—",
                )
                for it in b3_items
            ]
            _add_section_table(f"📦 Комплектующие (BASE3) — {len(b3_items)} поз.", "#334155", b3_cols, b3_rows)

        scr_w, scr_h = self.winfo_screenwidth(), self.winfo_screenheight()
        win_w = min(scr_w - 80, 860)
        est_h = 165 + total_rows_visual * 26
        win_h = max(300, min(int(scr_h * 0.80), est_h))

        try:
            px = self.master.winfo_rootx() + (self.master.winfo_width() - win_w) // 2
            py = self.master.winfo_rooty() + (self.master.winfo_height() - win_h) // 2
        except Exception:
            px, py = (scr_w - win_w) // 2, (scr_h - win_h) // 2

        self.geometry(f"{win_w}x{win_h}+{max(20, min(px, scr_w - win_w - 20))}+{max(20, min(py, scr_h - win_h - 40))}")
        self.minsize(640, 280)
        self.lbl_footer.configure(
            text="   •   ".join(summary_badges) + "   •   Esc — закрыть"
        )

    def _on_scroll_canvas_resize(self, event):
        if self._list_mode:
            if self._scroll_win_id is not None:
                self.scroll_canvas.itemconfigure(self._scroll_win_id, width=event.width)
        else:
            step_px = self.TILE_SIZE + self.TILE_PAD * 2
            new_cols = max(1, max(event.width - 12, step_px) // step_px)
            if self.tile_widgets and new_cols != self._current_cols:
                self._layout_tiles(new_cols)
        self.scroll_canvas.configure(scrollregion=self.scroll_canvas.bbox("all"))

    def _open_large_view(self, c_data):
        dlg = tk.Toplevel(self)
        dlg.title(f"Заказ {c_data.get('zaknum')} — Конструкция К{c_data.get('konnum')}")
        dlg.geometry("780x780")
        dlg.minsize(520, 520)
        dlg.transient(self)
        view = ConstructionCanvas(dlg, compact=False)
        view.pack(fill=tk.BOTH, expand=True)
        view.set_data(c_data)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Тест плитки эскизов заказа")
    root.geometry("360x120")
    bar = ttk.Frame(root, padding=12)
    bar.pack(fill=tk.X)
    ttk.Label(bar, text="Заказ:").pack(side=tk.LEFT)
    var_z = tk.StringVar(value="Р-29091-2")
    ttk.Entry(bar, textvariable=var_z, width=18).pack(side=tk.LEFT, padx=6)
    ttk.Button(bar, text="Показать конструкции",
               command=lambda: OrderConstructionsPopup(root, var_z.get().strip())).pack(side=tk.LEFT)
    root.mainloop()