# -*- coding: utf-8 -*-
"""
Модуль 2: cutting_engine.py (v5.10 — шпрос исключён по RAZDEL='остекление', MATNAME и MATART)
Геометрический анализ заготовок из BASE7:
  - Расчет работ W0301 (примыкание импоста + направление UP/DOWN/LEFT/RIGHT)
  - Расчет работы 1901 (фрез. 3 отв. под ручку оконной створки: (L+6)/2 или триггер RUC-XXX+3 из BASE4)
  - Группировка пар для режима «Парный раскрой (×2 палки)»
  - 3 алгоритма линейного раскроя (FFD, BFD, Комбинаторный минимум неликвида)
    с разделением зон «Мусор / Неликвид / Деловой обрезок» и поддержкой параметров профиля.
"""

import math
import re
from config_db import (
    SCRAP_LIMIT_RAMA,
    SCRAP_LIMIT_OTHER,
    parse_angle_2digits
)


# ================== ГЕОМЕТРИЯ И ПРОВЕРКИ ТИПОВ ПРОФИЛЯ ==================
def parse_geometry_b(geom_b_str):
    """Извлекает координаты (x1, y1, x2, y2) из строки GEOMETRYB вида '0;1215|2680;1215|'."""
    s = str(geom_b_str or '').strip().replace(',', '.')
    if '|' not in s or ';' not in s:
        return None
    pts = [p.split(';') for p in s.split('|') if ';' in p]
    if len(pts) < 2:
        return None
    try:
        return float(pts[0][0]), float(pts[0][1]), float(pts[1][0]), float(pts[1][1])
    except ValueError:
        return None


def is_shtulp_profile(row):
    """Проверяет, является ли профиль штульпом."""
    return 'штульп' in str(row.get('MATNAME') or '').lower()


def is_shpros_profile(row):
    """Проверяет, является ли профиль шпросом / декоративной раскладкой (учитывается в СП, не импост)."""
    raz = str(row.get('RAZDEL') or '').strip().lower()
    if raz == 'остекление':
        return True
    m = str(row.get('MATNAME') or '').lower()
    a = str(row.get('MATART') or '').lower()
    return (
        any(tok in m for tok in ('шпрос', 'шпр ', 'шпр.', 'shpros', 'раскладк', 'фальш'))
        or ('шпр' in a)
        or ('shpr' in a)
    )


def is_door_sash_profile(row):
    """Отличает дверную створку (Т118 / Створка двери) от оконной створки."""
    matname = str(row.get('MATNAME') or '').lower()
    return ('двер' in matname) or ('т118' in matname) or ('t118' in matname)


# ================== РАСЧЕТ РАБОТЫ 1901 (РУЧКА ОКОННОЙ СТВОРКИ) ==================
def calc_work_1901_for_row(row):
    """
    Рассчитывает работу 1901 (фрез. 3 отв. под ручку) только для оконных створок:
      - Условие: PROFILTYPE == 2, RUCHKA == 1, не дверная створка.
      - Если в BASE4.PRIMPROIZV (по ZAKID и KONID) есть триггер RUC-<число> (напр. RUC-350),
        координата = <число> + 3 мм.
      - Иначе по умолчанию: координата = (LENGTH + 6) / 2.
    """
    ptype = str(row.get('PROFILTYPE') or '').strip()
    if ptype != '2' or is_door_sash_profile(row):
        return None

    ruchka_raw = str(row.get('RUCHKA') or '').strip()
    if ruchka_raw not in ('1', '1.0', 'True', 'true'):
        return None

    length = float(row.get('LENGTH') or 0.0)
    if length <= 0:
        return None

    prim_str = str(row.get('PRIMPROIZV') or '').strip()
    m = re.search(r'RUC\s*-\s*(\d+(?:[.,]\d+)?)', prim_str, flags=re.IGNORECASE)
    if m:
        ruc_val = float(m.group(1).replace(',', '.'))
        pos_mm = round(ruc_val + 3.0, 1)
        rule_tag = f"RUC-{ruc_val:g}+3"
    else:
        pos_mm = round((length + 6.0) / 2.0, 1)
        rule_tag = "(L+6)/2"

    return {
        'code': '1901',
        'name': 'Фрез. 3 отв. под ручку',
        'pos_mm': pos_mm,
        'rule': rule_tag,
        'sob_code': f"W1901/00/{int(round(pos_mm * 10)):05d}/00000"
    }


# ================== ОБОГАЩЕНИЕ ДЕТАЛЕЙ РАБОТАМИ W0301 И 1901 ==================
def enrich_parts_with_works(rows):
    """
    Для каждой строки из BASE7:
      1) Нормализует углы реза двумя цифрами (45, 90, 51, 39).
      2) Вычисляет список работ W0301 (расположение импоста + направление UP/DOWN/LEFT/RIGHT).
      3) Вычисляет работу 1901 (фрез. 3 отв. под ручку для оконных створок).
    """
    imposts_by_group = {}
    shpros_by_group = {}
    for r in rows:
        ptype = str(r.get('PROFILTYPE') or '').strip()
        ang_l_int, ang_l_str = parse_angle_2digits(r.get('ANGLE_L'), ptype)
        ang_r_int, ang_r_str = parse_angle_2digits(r.get('ANGLE_R'), ptype)
        r['_ang_l_int'] = ang_l_int
        r['_ang_r_int'] = ang_r_int
        r['_ang_l_str'] = ang_l_str
        r['_ang_r_str'] = ang_r_str

        if ptype == '3' and not is_shtulp_profile(r):
            gb = parse_geometry_b(r.get('GEOMETRYB'))
            if gb:
                key = (str(r.get('ZAKNUM') or '').strip(),
                       r.get('KONNUM'),
                       r.get('RAMAID'))
                entry = {
                    'CODE_DETAL': str(r.get('CODE_DETAL') or '').strip(),
                    'ELEMID': r.get('ELEMID'),
                    'coords': gb
                }
                if is_shpros_profile(r):
                    shpros_by_group.setdefault(key, []).append(entry)
                else:
                    imposts_by_group.setdefault(key, []).append(entry)

    for r in rows:
        r['w0301_list'] = []
        r['work_1901'] = calc_work_1901_for_row(r)
        if is_shpros_profile(r):
            continue

        impost_raw = str(r.get('IMPOST') or '').strip()
        if not impost_raw or impost_raw in ('\\N', 'None', 'nan'):
            continue

        try:
            raw_vals = [float(x.replace(',', '.')) for x in impost_raw.split(';') if x.strip()]
        except ValueError:
            continue
        if not raw_vals:
            continue

        code_detal = str(r.get('CODE_DETAL') or '').strip()
        ptype = str(r.get('PROFILTYPE') or '').strip()
        orient = str(r.get('ORIENT') or '').strip()
        orient2 = str(r.get('ORIENT2') or '').strip()
        length = float(r.get('LENGTH') or 0.0)
        gb = parse_geometry_b(r.get('GEOMETRYB'))

        if gb:
            x1, y1, x2, y2 = gb
            geom_len = math.hypot(x2 - x1, y2 - y1)
            weld_allowance = round((length - geom_len) / 2.0, 1) if ptype in ('1', '2') else 0.0
            impost_inset = round((geom_len - length) / 2.0, 1) if ptype == '3' else 0.0
        else:
            x1 = y1 = x2 = y2 = 0.0
            weld_allowance = 3.0 if ptype in ('1', '2') else 0.0
            impost_inset = 0.0

        key = (str(r.get('ZAKNUM') or '').strip(), r.get('KONNUM'), r.get('RAMAID'))
        candidate_imposts = imposts_by_group.get(key, [])
        candidate_shpros = shpros_by_group.get(key, [])

        works = []
        seen = set()
        for val in raw_vals:
            if ptype in ('1', '2'):
                if orient in ('П', 'Н'):
                    sob_pos = round(length - (val + weld_allowance), 1)
                else:
                    sob_pos = round(val + weld_allowance, 1)
            else:
                sob_pos = round(val, 1)

            directions = []
            attached = []
            if gb:
                if orient2 == 'H':
                    gx = min(x1, x2) + impost_inset + val
                    gy = y1
                else:
                    gx = x1
                    gy = min(y1, y2) + impost_inset + val

                for imp in candidate_imposts:
                    if imp['CODE_DETAL'] == code_detal:
                        continue
                    ix1, iy1, ix2, iy2 = imp['coords']
                    if abs(ix1 - gx) <= 2.5 and abs(iy1 - gy) <= 2.5:
                        ox, oy = ix2, iy2
                    elif abs(ix2 - gx) <= 2.5 and abs(iy2 - gy) <= 2.5:
                        ox, oy = ix1, iy1
                    else:
                        continue

                    if orient2 == 'H':
                        d = 'UP' if oy > gy else 'DOWN'
                    else:
                        d = 'RIGHT' if ox > gx else 'LEFT'
                    directions.append(d)
                    attached.append(imp['CODE_DETAL'])

                # Если координата IMPOST попала на шпрос (а не на реальный импост) — W0301 не формируем
                if not directions and candidate_shpros:
                    hits_shpros = any(
                        (abs(sh['coords'][0] - gx) <= 2.5 and abs(sh['coords'][1] - gy) <= 2.5)
                        or (abs(sh['coords'][2] - gx) <= 2.5 and abs(sh['coords'][3] - gy) <= 2.5)
                        for sh in candidate_shpros
                    )
                    if hits_shpros:
                        continue

            dir_str = '+'.join(sorted(set(directions))) if directions else ''
            dedup = (sob_pos, dir_str)
            if dedup not in seen:
                seen.add(dedup)
                works.append({
                    'pos_mm': sob_pos,
                    'sob_code': f"W0301/00/{int(round(sob_pos * 10)):05d}/00000",
                    'direction': dir_str,
                    'attached': attached
                })

        works.sort(key=lambda w: w['pos_mm'], reverse=True)
        r['w0301_list'] = works


# ================== ПАРНЫЙ РАСКРОЙ И 3 СПОСОБА УКЛАДКИ ==================
def get_scrap_threshold(ptype):
    return SCRAP_LIMIT_RAMA if int(ptype) == 1 else SCRAP_LIMIT_OTHER


def mult_val(m):
    return int(m) if m else 1


def resolve_waste_and_scrap_limits(ptype, scrap_limit_override=None, waste_limit_override=0.0):
    """
    Возвращает (usable_limit, waste_limit) в мм:
      - usable_limit: минимальная длина делового обрезка (всё меньше идёт в отход, is_scrap=True).
        Если оба порога <= 0, подставляется стандартный порог типа профиля (исключает
        запись коротких обрезков в деловые).
      - waste_limit: верхняя граница зоны «Мусор» (<= usable_limit).
        Диапазон (waste_limit, usable_limit) — зона неликвида, которой избегает алгоритм DFS.
    """
    raw_waste = max(0.0, float(waste_limit_override or 0.0))
    if scrap_limit_override is None:
        usable_limit = max(float(get_scrap_threshold(ptype)), raw_waste)
    else:
        raw_scrap = max(0.0, float(scrap_limit_override))
        usable_limit = max(raw_scrap, raw_waste)
        if usable_limit <= 0.0:
            usable_limit = float(get_scrap_threshold(ptype))

    waste_limit = min(raw_waste, usable_limit)
    return usable_limit, waste_limit


def split_parts_for_paired_cutting(parts):
    """Группирует одинаковые по длине и углам детали в пары для одновременного реза в 2 палки."""
    buckets = {}
    for p in parts:
        plen = round(float(p.get('LENGTH') or 0.0), 1)
        if plen <= 0:
            continue
        ang_l = p.get('_ang_l_int', 45)
        ang_r = p.get('_ang_r_int', 45)
        bkey = (plen, ang_l, ang_r)
        buckets.setdefault(bkey, []).append(p)

    pairs_list = []
    singles_list = []

    for bkey, plist in buckets.items():
        plist_sorted = sorted(
            plist,
            key=lambda x: (
                str(x.get('ZAKNUM') or ''),
                int(x.get('KONNUM') or 0),
                int(x.get('OBJID') or 0),
                int(x.get('ELEMID') or 0)
            )
        )
        i = 0
        while i + 1 < len(plist_sorted):
            p1 = plist_sorted[i]
            p2 = plist_sorted[i + 1]
            c1 = str(p1.get('CODE_DETAL') or '').strip()
            c2 = str(p2.get('CODE_DETAL') or '').strip()

            combined_w0301 = []
            for w in p1.get('w0301_list', []):
                wc = dict(w)
                wc['bar_tag'] = 'П1'
                combined_w0301.append(wc)
            for w in p2.get('w0301_list', []):
                wc = dict(w)
                wc['bar_tag'] = 'П2'
                combined_w0301.append(wc)

            combined_w1901 = []
            if p1.get('work_1901'):
                w1 = dict(p1['work_1901'])
                w1['bar_tag'] = 'П1'
                combined_w1901.append(w1)
            if p2.get('work_1901'):
                w2 = dict(p2['work_1901'])
                w2['bar_tag'] = 'П2'
                combined_w1901.append(w2)

            pair_obj = dict(p1)
            pair_obj['_is_pair'] = True
            pair_obj['_pair_items'] = (p1, p2)
            pair_obj['CODE_DETAL'] = f"{c1} + {c2}"
            pair_obj['w0301_list'] = combined_w0301
            pair_obj['work_1901_list'] = combined_w1901
            pairs_list.append(pair_obj)
            i += 2

        if i < len(plist_sorted):
            single_obj = dict(plist_sorted[i])
            single_obj['_is_pair'] = False
            singles_list.append(single_obj)

    return pairs_list, singles_list


def build_bar_info(parts_list, bar_len, trim_loss, kerf, ptype, bar_multiplier=1,
                   scrap_limit_override=None, waste_limit_override=0.0):
    mult = mult_val(bar_multiplier)
    one_bar_parts_mm = round(sum(float(p.get('LENGTH') or 0.0) for p in parts_list), 1)
    one_bar_saw_waste = round(trim_loss + len(parts_list) * kerf, 1)
    one_bar_used_mm = round(one_bar_parts_mm + one_bar_saw_waste, 1)
    one_bar_rem_mm = max(0.0, round(bar_len - one_bar_used_mm, 1))

    eff_limit, waste_limit = resolve_waste_and_scrap_limits(
        ptype, scrap_limit_override, waste_limit_override
    )
    is_scrap = (one_bar_rem_mm < eff_limit)
    is_waste = is_scrap and (waste_limit > 0.0) and (one_bar_rem_mm <= waste_limit)
    is_illiquid = is_scrap and not is_waste

    return {
        'bar_length': bar_len,
        'bar_multiplier': mult,
        'trim_loss': trim_loss,
        'kerf': kerf,
        'parts': list(parts_list),
        'one_bar_parts_mm': one_bar_parts_mm,
        'one_bar_saw_waste_mm': one_bar_saw_waste,
        'used_mm': one_bar_used_mm,
        'rem_mm': one_bar_rem_mm,
        'scrap_limit': eff_limit,
        'waste_limit': waste_limit,
        'is_scrap': is_scrap,
        'is_waste': is_waste,
        'is_illiquid': is_illiquid,
        'physical_bars_count': mult,
        'physical_parts_count': len(parts_list) * mult,
        'sum_parts_mm': round(one_bar_parts_mm * mult, 1),
        'total_bar_len_mm': round(bar_len * mult, 1),
        'saw_waste_mm': round(one_bar_saw_waste * mult, 1),
        'scrap_rem_mm': round((one_bar_rem_mm if is_scrap else 0.0) * mult, 1),
        'usable_rem_mm': round((0.0 if is_scrap else one_bar_rem_mm) * mult, 1),
        'irrev_waste_mm': round((one_bar_saw_waste + (one_bar_rem_mm if is_scrap else 0.0)) * mult, 1)
    }


def _get_effective_bar_len(plen, bar_length, trim_loss, kerf):
    if plen + trim_loss + kerf > bar_length:
        return max(6500.0, math.ceil((plen + trim_loss + kerf) / 500.0) * 500.0)
    return bar_length


def _pack_1d_ffd(items, ptype, bar_length, trim_loss, kerf, bar_multiplier=1,
                 scrap_limit=None, waste_limit=0.0):
    sorted_items = sorted(
        items,
        key=lambda p: (float(p.get('LENGTH') or 0.0), str(p.get('CODE_DETAL') or '')),
        reverse=True
    )
    bars = []
    for item in sorted_items:
        plen = round(float(item.get('LENGTH') or 0.0), 1)
        if plen <= 0:
            continue
        eff_len = _get_effective_bar_len(plen, bar_length, trim_loss, kerf)
        placed = False
        for b in bars:
            if b['bar_length'] == eff_len and b['used_mm'] + plen + kerf <= b['bar_length'] + 1e-6:
                new_parts = b['parts'] + [item]
                b.update(build_bar_info(new_parts, eff_len, trim_loss, kerf, ptype, bar_multiplier, scrap_limit, waste_limit))
                placed = True
                break
        if not placed:
            bars.append(build_bar_info([item], eff_len, trim_loss, kerf, ptype, bar_multiplier, scrap_limit, waste_limit))
    return bars


def _pack_1d_bfd(items, ptype, bar_length, trim_loss, kerf, bar_multiplier=1,
                 scrap_limit=None, waste_limit=0.0):
    sorted_items = sorted(
        items,
        key=lambda p: (float(p.get('LENGTH') or 0.0), str(p.get('CODE_DETAL') or '')),
        reverse=True
    )
    bars = []
    for item in sorted_items:
        plen = round(float(item.get('LENGTH') or 0.0), 1)
        if plen <= 0:
            continue
        eff_len = _get_effective_bar_len(plen, bar_length, trim_loss, kerf)
        best_idx = -1
        best_rem = float('inf')
        for idx, b in enumerate(bars):
            if b['bar_length'] == eff_len:
                rem_after = b['bar_length'] - (b['used_mm'] + plen + kerf)
                if rem_after >= -1e-6 and rem_after < best_rem:
                    best_rem = rem_after
                    best_idx = idx
        if best_idx >= 0:
            new_parts = bars[best_idx]['parts'] + [item]
            bars[best_idx].update(
                build_bar_info(new_parts, eff_len, trim_loss, kerf, ptype, bar_multiplier, scrap_limit, waste_limit)
            )
        else:
            bars.append(build_bar_info([item], eff_len, trim_loss, kerf, ptype, bar_multiplier, scrap_limit, waste_limit))
    return bars


def _pack_1d_min_scrap(items, ptype, bar_length, trim_loss, kerf, bar_multiplier=1,
                       scrap_limit=None, waste_limit=0.0):
    remaining = sorted(
        [p for p in items if float(p.get('LENGTH') or 0.0) > 0],
        key=lambda p: (float(p.get('LENGTH') or 0.0), str(p.get('CODE_DETAL') or '')),
        reverse=True
    )
    bars = []
    usable_limit, eff_waste_limit = resolve_waste_and_scrap_limits(ptype, scrap_limit, waste_limit)
    good_waste_zone = eff_waste_limit if eff_waste_limit > 0.0 else 25.0

    while remaining:
        first = remaining[0]
        f_len = round(float(first.get('LENGTH') or 0.0), 1)
        eff_len = _get_effective_bar_len(f_len, bar_length, trim_loss, kerf)
        capacity = eff_len - trim_loss

        weights = [round(float(p.get('LENGTH') or 0.0), 1) + kerf for p in remaining]

        best_combo = [0]
        best_penalty = float('inf')
        n = len(remaining)
        steps = [0]
        max_steps = 1200

        def dfs(start_idx, current_indices, current_used):
            nonlocal best_combo, best_penalty
            steps[0] += 1
            rem = max(0.0, round(capacity - current_used, 1))

            if rem <= 25.0:
                penalty = rem
            elif rem <= good_waste_zone:
                penalty = 30.0 + rem * 1.5
            elif rem < usable_limit:
                penalty = 1000.0 + rem * 10.0
            else:
                penalty = 100.0 + rem * 0.4

            if penalty < best_penalty:
                best_penalty = penalty
                best_combo = list(current_indices)

            if best_penalty <= 2.0 or steps[0] >= max_steps:
                return

            prev_w = -1.0
            for i in range(start_idx, n):
                w = weights[i]
                if abs(w - prev_w) < 1e-4:
                    continue
                if current_used + w <= capacity + 1e-6:
                    prev_w = w
                    current_indices.append(i)
                    dfs(i + 1, current_indices, current_used + w)
                    current_indices.pop()
                    if best_penalty <= 2.0 or steps[0] >= max_steps:
                        return

        dfs(1, [0], weights[0])
        chosen_set = set(best_combo)
        bar_parts = [remaining[i] for i in best_combo]
        remaining = [remaining[i] for i in range(n) if i not in chosen_set]
        bars.append(build_bar_info(bar_parts, eff_len, trim_loss, kerf, ptype, bar_multiplier, scrap_limit, waste_limit))

    return bars


def run_cutting_with_mode(parts, ptype, pack_fn, bar_length=6000.0, trim_loss=40.0, kerf=5.0,
                          paired_mode=False, scrap_limit=None, waste_limit=0.0):
    if not paired_mode or int(ptype) not in (1, 2):
        single_items = []
        for p in parts:
            cp = dict(p)
            cp['_is_pair'] = False
            single_items.append(cp)
        return pack_fn(single_items, ptype, bar_length, trim_loss, kerf, bar_multiplier=1,
                       scrap_limit=scrap_limit, waste_limit=waste_limit)

    pairs_list, singles_list = split_parts_for_paired_cutting(parts)
    paired_bars = pack_fn(pairs_list, ptype, bar_length, trim_loss, kerf, bar_multiplier=2,
                          scrap_limit=scrap_limit, waste_limit=waste_limit) if pairs_list else []

    if paired_bars:
        last_pb = paired_bars[-1]
        unpacked_from_last = []
        for pair_item in last_pb['parts']:
            p1, p2 = pair_item.get('_pair_items', (pair_item, pair_item))
            c1, c2 = dict(p1), dict(p2)
            c1['_is_pair'] = False
            c2['_is_pair'] = False
            unpacked_from_last.extend([c1, c2])

        need_for_one_bar = last_pb['trim_loss'] + sum(
            float(x.get('LENGTH') or 0.0) + last_pb['kerf'] for x in unpacked_from_last
        )
        if need_for_one_bar <= last_pb['bar_length'] + 1e-6:
            paired_bars.pop()
            singles_list = unpacked_from_last + singles_list

    single_bars = pack_fn(singles_list, ptype, bar_length, trim_loss, kerf, bar_multiplier=1,
                          scrap_limit=scrap_limit, waste_limit=waste_limit) if singles_list else []
    return paired_bars + single_bars


CUTTING_METHODS = {
    1: ("Способ 1: Стандартный (FFD / .sob)", _pack_1d_ffd),
    2: ("Способ 2: Плотное заполнение (BFD)", _pack_1d_bfd),
    3: ("Способ 3: Минимум неликвида (Точный)", _pack_1d_min_scrap),
}