# -*- coding: utf-8 -*-
"""
Движок 2D гильотинного раскроя стекла и сэндвича (авторезка + ручная ломка).
Содержит 8 независимых алгоритмов оптимизации:
  1. xyz_traverses    — X-Y-Z Траверсы (классический 3-стадийный под ручную ломку)
  2. knapsack_strips  — Рюкзак по полосам (подбор ширин траверс + парные блоки + 1D BFD)
  3. guillotine_tree  — Гильотинное дерево Best-Fit (полистной 4-стадийный)
  4. grasp_multistart — GRASP Мультистарт (RCL-поиск с приоритетом деловых остатков)
  5. dp_shelves       — DP Полки (1D-рюкзак по строкам, сквозные полки под ручную ломку)
  6. global_bestfit   — Глобальный Best-Fit (поиск по всем открытым листам)
  7. two_stage_xy     — Чистый 2-стадийный X-Y (минимальная сложность ручной ломки)
  8. lns_repack       — LNS Перепаковка (разборка и перепаковка слабых листов)
"""

from __future__ import annotations

import random
import time
from dataclasses import dataclass, field
from typing import Callable


@dataclass
class CutItem:
    uid: int
    w: int
    h: int
    code: str
    zaknum: str = ""
    konnum: str = ""
    rama_id: str = ""
    spname: str = ""
    layer: str = ""
    color_name: str = ""
    igu_uid: int = 0
    harp_no: int = 0
    harp_slot: int = 0
    harp_label: str = ""
    is_sandwich: bool = False


@dataclass
class PlacedItem:
    item: CutItem
    x: int
    y: int
    w: int
    h: int
    rotated: bool


@dataclass
class CutLine:
    stage: int   # 1=X, 2=Y, 3=Z, 4=W
    x1: int
    y1: int
    x2: int
    y2: int


@dataclass
class RemnantRect:
    x: int
    y: int
    w: int
    h: int


@dataclass
class SheetPlan:
    sheet_idx: int
    material_code: str
    sheet_w: int
    sheet_h: int
    trim_mm: int
    placements: list[PlacedItem] = field(default_factory=list)
    cuts: list[CutLine] = field(default_factory=list)
    remnants: list[RemnantRect] = field(default_factory=list)

    @property
    def used_area(self) -> int:
        return sum(p.w * p.h for p in self.placements)

    @property
    def total_area(self) -> int:
        return self.sheet_w * self.sheet_h

    @property
    def remnant_area(self) -> int:
        return sum(r.w * r.h for r in self.remnants)

    @property
    def waste_with_rem_pct(self) -> float:
        return ((self.total_area - self.used_area) / self.total_area * 100.0) if self.total_area > 0 else 0.0

    @property
    def waste_clean_pct(self) -> float:
        if self.total_area <= 0:
            return 0.0
        scrap = max(0, self.total_area - self.used_area - self.remnant_area)
        return scrap / self.total_area * 100.0


@dataclass
class MethodResult:
    method_key: str
    method_name: str
    material_code: str
    plans: list[SheetPlan]
    sheets_count: int
    pieces_count: int
    waste_clean_pct: float
    waste_with_rem_pct: float
    remnants_count: int
    remnants_area_m2: float
    cuts_count: int
    elapsed_ms: float
    is_best: bool = False


def compute_batch_metrics(plans: list[SheetPlan]) -> tuple[int, int, float, float, int, float, int]:
    if not plans:
        return 0, 0, 0.0, 0.0, 0, 0.0, 0
    tot = sum(p.total_area for p in plans)
    used = sum(p.used_area for p in plans)
    rem = sum(p.remnant_area for p in plans)
    rem_cnt = sum(len(p.remnants) for p in plans)
    pcs = sum(len(p.placements) for p in plans)
    cuts = sum(len(p.cuts) for p in plans)
    waste_with_rem = ((tot - used) / tot * 100.0) if tot > 0 else 0.0
    waste_clean = (max(0, tot - used - rem) / tot * 100.0) if tot > 0 else 0.0
    return len(plans), pcs, waste_clean, waste_with_rem, rem_cnt, rem / 1_000_000.0, cuts


def _valid_rem(rem: int, min_waste: int) -> bool:
    return rem == 0 or rem >= min_waste


def _valid_outer(rem: int, min_waste: int, trim_mm: int) -> bool:
    return rem == 0 or rem >= min_waste or (rem + trim_mm >= min_waste)


def _eval_key(plans: list[SheetPlan]) -> tuple[int, float, float, int]:
    sh, _, w_clean, w_rem, _, _, cuts = compute_batch_metrics(plans)
    return (sh, round(w_clean, 4), round(w_rem, 4), cuts)


# ==============================================================================
# ОБЩИЙ КОНВЕРТЕР ДЛЯ 3-СТАДИЙНЫХ ТРАВЕРС (Методы 1 и 2)
# ==============================================================================
def _build_xyz_plans(
    ws_list: list[dict],
    transposed: bool,
    material_code: str,
    sheet_w: int,
    sheet_h: int,
    trim_mm: int,
    remnant_min_mm: int,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    plans: list[SheetPlan] = []
    for idx, ws in enumerate(ws_list, start=1):
        plan = SheetPlan(idx, material_code, sheet_w, sheet_h, trim_mm)
        for st in ws["stripes"]:
            cx = st["x"] + st["w"]
            if cx < ws["uw"]:
                if not transposed:
                    plan.cuts.append(CutLine(1, trim_mm + cx, trim_mm, trim_mm + cx, trim_mm + uh))
                else:
                    plan.cuts.append(CutLine(1, trim_mm, trim_mm + cx, trim_mm + uw, trim_mm + cx))
            for blk in st["blocks"]:
                cy = blk["y"] + blk["h"]
                if cy < ws["uh"]:
                    if not transposed:
                        plan.cuts.append(CutLine(2, trim_mm + st["x"], trim_mm + cy, trim_mm + st["x"] + st["w"], trim_mm + cy))
                    else:
                        plan.cuts.append(CutLine(2, trim_mm + cy, trim_mm + st["x"], trim_mm + cy, trim_mm + st["x"] + st["w"]))
                for it, rel_x, ow, oh, rot in blk["items"]:
                    px, py = st["x"] + rel_x, blk["y"]
                    if not transposed:
                        plan.placements.append(PlacedItem(it, trim_mm + px, trim_mm + py, ow, oh, rot))
                        if rel_x + ow < st["w"]:
                            plan.cuts.append(CutLine(3, trim_mm + px + ow, trim_mm + py, trim_mm + px + ow, trim_mm + py + blk["h"]))
                        if oh < blk["h"]:
                            plan.cuts.append(CutLine(4, trim_mm + px, trim_mm + py + oh, trim_mm + px + ow, trim_mm + py + oh))
                    else:
                        plan.placements.append(PlacedItem(it, trim_mm + py, trim_mm + px, oh, ow, not rot))
                        if rel_x + ow < st["w"]:
                            plan.cuts.append(CutLine(3, trim_mm + py, trim_mm + px + ow, trim_mm + py + blk["h"], trim_mm + px + ow))
                        if oh < blk["h"]:
                            plan.cuts.append(CutLine(4, trim_mm + py + oh, trim_mm + px, trim_mm + py + oh, trim_mm + px + ow))

            rem_h = ws["uh"] - st["used_h"]
            if rem_h > 0:
                rw, rh = (rem_h, st["w"]) if transposed else (st["w"], rem_h)
                rx, ry = (trim_mm + st["used_h"], trim_mm + st["x"]) if transposed else (trim_mm + st["x"], trim_mm + st["used_h"])
                if min(rw, rh) >= remnant_min_mm:
                    plan.remnants.append(RemnantRect(rx, ry, rw, rh))

        rem_x = ws["uw"] - ws["used_x"]
        if rem_x > 0:
            rw, rh = (ws["uh"], rem_x) if transposed else (rem_x, ws["uh"])
            rx, ry = (trim_mm, trim_mm + ws["used_x"]) if transposed else (trim_mm + ws["used_x"], trim_mm)
            if min(rw, rh) >= remnant_min_mm:
                plan.remnants.append(RemnantRect(rx, ry, rw, rh))
        plans.append(plan)
    return plans


# ==============================================================================
# СПОСОБ 1: X-Y-Z Траверсы (ручная ломка)
# ==============================================================================
def method_xyz_traverses(
    items: list[CutItem], material_code: str, sheet_w: int, sheet_h: int,
    trim_mm: int, min_waste_mm: int, allow_rotate: bool, remnant_min_mm: int,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    sort_keys = [
        lambda x: (-max(x.w, x.h), -min(x.w, x.h)),
        lambda x: (-(x.w * x.h), -max(x.w, x.h)),
        lambda x: (-min(x.w, x.h), -max(x.w, x.h)),
    ]
    best_eval = None
    best_plans: list[SheetPlan] = []

    for sk in sort_keys:
        ordered = sorted(items, key=sk)
        for transposed in (False, True):
            UW, UH = (uh, uw) if transposed else (uw, uh)
            for prefer_tall in (False, True):
                sheets: list[dict] = []
                for it in ordered:
                    orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
                    valid = [(ow, oh, r) for ow, oh, r in orients if ow <= UW and oh <= UH]
                    if not valid:
                        raise ValueError(f"Деталь {it.w}×{it.h} мм не помещается в рабочую зону {uw}×{uh} мм.")

                    best_c = None
                    for s_i, sh in enumerate(sheets):
                        for st_i, st in enumerate(sh["stripes"]):
                            for b_i, blk in enumerate(st["blocks"]):
                                rw = st["w"] - blk["used_w"]
                                for ow, oh, r in valid:
                                    if ow <= rw and oh <= blk["h"] and _valid_rem(rw - ow, min_waste_mm) and _valid_rem(blk["h"] - oh, min_waste_mm):
                                        sc = (0, s_i, (blk["h"] - oh) * ow + (rw - ow) * 2)
                                        if best_c is None or sc < best_c[0]:
                                            best_c = (sc, ("blk", s_i, st_i, b_i, ow, oh, r))
                            rh = UH - st["used_h"]
                            for ow, oh, r in valid:
                                if ow <= st["w"] and oh <= rh and _valid_rem(st["w"] - ow, min_waste_mm) and _valid_outer(rh - oh, min_waste_mm, trim_mm):
                                    sc = (1, s_i, st["w"] - ow, -oh if prefer_tall else oh)
                                    if best_c is None or sc < best_c[0]:
                                        best_c = (sc, ("st", s_i, st_i, ow, oh, r))
                        rx = UW - sh["used_x"]
                        for ow, oh, r in valid:
                            if ow <= rx and oh <= UH and _valid_outer(rx - ow, min_waste_mm, trim_mm) and _valid_outer(UH - oh, min_waste_mm, trim_mm):
                                sc = (2, s_i, -ow if prefer_tall else ow, rx - ow)
                                if best_c is None or sc < best_c[0]:
                                    best_c = (sc, ("sh", s_i, ow, oh, r))

                    if best_c is not None:
                        act = best_c[1]
                        if act[0] == "blk":
                            _, s_i, st_i, b_i, ow, oh, r = act
                            blk = sheets[s_i]["stripes"][st_i]["blocks"][b_i]
                            blk["items"].append((it, blk["used_w"], ow, oh, r))
                            blk["used_w"] += ow
                        elif act[0] == "st":
                            _, s_i, st_i, ow, oh, r = act
                            st = sheets[s_i]["stripes"][st_i]
                            st["blocks"].append({"y": st["used_h"], "h": oh, "used_w": ow, "items": [(it, 0, ow, oh, r)]})
                            st["used_h"] += oh
                        else:
                            _, s_i, ow, oh, r = act
                            sh = sheets[s_i]
                            sh["stripes"].append({
                                "x": sh["used_x"], "w": ow, "used_h": oh,
                                "blocks": [{"y": 0, "h": oh, "used_w": ow, "items": [(it, 0, ow, oh, r)]}],
                            })
                            sh["used_x"] += ow
                    else:
                        ow, oh, r = min(
                            valid,
                            key=lambda o: (
                                0 if (_valid_rem(UW - o[0], min_waste_mm) and _valid_rem(UH - o[1], min_waste_mm)) else 1,
                                -o[0] if prefer_tall else o[0],
                            ),
                        )
                        sheets.append({
                            "uw": UW, "uh": UH, "used_x": ow,
                            "stripes": [{
                                "x": 0, "w": ow, "used_h": oh,
                                "blocks": [{"y": 0, "h": oh, "used_w": ow, "items": [(it, 0, ow, oh, r)]}],
                            }],
                        })

                plans = _build_xyz_plans(sheets, transposed, material_code, sheet_w, sheet_h, trim_mm, remnant_min_mm)
                ev = _eval_key(plans)
                if best_eval is None or ev < best_eval:
                    best_eval, best_plans = ev, plans

    return best_plans


# ==============================================================================
# СПОСОБ 2: Рюкзак по полосам (2D Strips)
# ==============================================================================
def _fill_traverse_for_width(remaining: list[CutItem], w_t: int, uh: int, min_waste: int, trim_mm: int, allow_rotate: bool):
    avail = list(range(len(remaining)))
    blocks = []
    used_h = 0
    used_area = 0
    used_indices: list[int] = []

    while avail:
        rem_h = uh - used_h
        if rem_h <= 0:
            break

        by_dim: dict[tuple[int, int], list[int]] = {}
        for idx in avail:
            by_dim.setdefault((remaining[idx].w, remaining[idx].h), []).append(idx)

        dim_keys = list(by_dim.keys())
        best_blk = None

        for dk in dim_keys:
            idx = by_dim[dk][0]
            it = remaining[idx]
            orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
            for ow, oh, rot in orients:
                if ow <= w_t and oh <= rem_h and _valid_rem(w_t - ow, min_waste) and _valid_outer(rem_h - oh, min_waste, trim_mm):
                    sc = (-((ow * oh) / (w_t * oh)), w_t - ow, -(ow * oh))
                    if best_blk is None or sc < best_blk[0]:
                        best_blk = (sc, oh, [(it, 0, ow, oh, rot)], [idx])

        if best_blk is None or (-best_blk[0][0]) < 0.96:
            cand_singles = []
            for dk in dim_keys[:24]:
                it = remaining[by_dim[dk][0]]
                orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
                for ow, oh, rot in orients:
                    if ow < w_t and oh <= rem_h and _valid_outer(rem_h - oh, min_waste, trim_mm):
                        cand_singles.append((dk, ow, oh, rot))

            for i in range(len(cand_singles)):
                dk1, w1, h1, r1 = cand_singles[i]
                for j in range(i, len(cand_singles)):
                    dk2, w2, h2, r2 = cand_singles[j]
                    if dk1 == dk2 and len(by_dim[dk1]) < 2:
                        continue
                    tw = w1 + w2
                    if tw > w_t or not _valid_rem(w_t - tw, min_waste):
                        continue
                    bh = max(h1, h2)
                    if bh > rem_h or not _valid_outer(rem_h - bh, min_waste, trim_mm):
                        continue
                    if not _valid_rem(bh - h1, min_waste) or not _valid_rem(bh - h2, min_waste):
                        continue
                    sc = (-((w1 * h1 + w2 * h2) / (w_t * bh)), w_t - tw, -(w1 * h1 + w2 * h2))
                    if best_blk is None or sc < best_blk[0]:
                        idx1 = by_dim[dk1][0]
                        idx2 = by_dim[dk2][1] if dk1 == dk2 else by_dim[dk2][0]
                        best_blk = (
                            sc, bh,
                            [(remaining[idx1], 0, w1, h1, r1), (remaining[idx2], w1, w2, h2, r2)],
                            [idx1, idx2],
                        )

        # Fallback для первого элемента траверсы, если край < min_waste при trim_mm == 0
        if best_blk is None and not blocks:
            for dk in dim_keys:
                idx = by_dim[dk][0]
                it = remaining[idx]
                orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
                for ow, oh, rot in orients:
                    if ow <= w_t and oh <= rem_h:
                        sc = (w_t - ow, -(ow * oh))
                        if best_blk is None or sc < best_blk[0]:
                            best_blk = (sc, oh, [(it, 0, ow, oh, rot)], [idx])

        if best_blk is None:
            break

        _, bh, spec, idxs = best_blk
        blocks.append({"y": used_h, "h": bh, "used_w": sum(x[2] for x in spec), "items": spec})
        used_h += bh
        used_area += sum(x[2] * x[3] for x in spec)
        for ix in idxs:
            avail.remove(ix)
            used_indices.append(ix)

    fill_ratio = used_area / (w_t * uh) if (w_t * uh) > 0 else 0.0
    return used_indices, blocks, used_h, used_area, fill_ratio


def method_knapsack_strips(
    items: list[CutItem], material_code: str, sheet_w: int, sheet_h: int,
    trim_mm: int, min_waste_mm: int, allow_rotate: bool, remnant_min_mm: int,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    best_eval = None
    best_plans: list[SheetPlan] = []

    for transposed in (False, True):
        UW, UH = (uh, uw) if transposed else (uw, uh)
        remaining = sorted(items, key=lambda x: (-(x.w * x.h), -max(x.w, x.h)))
        traverses: list[dict] = []

        while remaining:
            cand_widths: list[int] = []
            seen_w: set[int] = set()
            for it in remaining[:30]:
                ws = [it.w, it.h] if allow_rotate else [it.w]
                for w_c in ws:
                    other = it.h if w_c == it.w else it.w
                    if w_c <= UW and other <= UH and w_c not in seen_w:
                        seen_w.add(w_c)
                        cand_widths.append(w_c)
                    if len(cand_widths) >= 12:
                        break
                if len(cand_widths) >= 12:
                    break

            if not cand_widths:
                it0 = remaining[0]
                raise ValueError(f"Деталь {it0.w}×{it0.h} мм не помещается в рабочую зону {uw}×{uh} мм.")

            best_t = None
            for w_t in cand_widths:
                used_idxs, blks, u_h, u_area, ratio = _fill_traverse_for_width(
                    remaining, w_t, UH, min_waste_mm, trim_mm, allow_rotate
                )
                if not used_idxs:
                    continue
                sc = (-ratio, -u_area)
                if best_t is None or sc < best_t[0]:
                    best_t = (sc, w_t, used_idxs, blks, u_h)

            if best_t is None:
                it0 = remaining[0]
                raise ValueError(f"Не удалось уложить деталь {it0.w}×{it0.h} мм в траверсу.")

            _, w_t, used_idxs, blks, u_h = best_t
            traverses.append({"w": w_t, "used_h": u_h, "blocks": blks})
            used_set = set(used_idxs)
            remaining = [it for idx, it in enumerate(remaining) if idx not in used_set]

        traverses.sort(key=lambda t: -t["w"])
        sheets: list[dict] = []
        for tr in traverses:
            best_s = None
            for s_i, sh in enumerate(sheets):
                rx = UW - sh["used_x"]
                if tr["w"] <= rx and _valid_outer(rx - tr["w"], min_waste_mm, trim_mm):
                    sc = (rx - tr["w"], s_i)
                    if best_s is None or sc < best_s[0]:
                        best_s = (sc, s_i)
            if best_s is not None:
                sh = sheets[best_s[1]]
                sh["stripes"].append({"x": sh["used_x"], "w": tr["w"], "used_h": tr["used_h"], "blocks": tr["blocks"]})
                sh["used_x"] += tr["w"]
            else:
                sheets.append({
                    "uw": UW, "uh": UH, "used_x": tr["w"],
                    "stripes": [{"x": 0, "w": tr["w"], "used_h": tr["used_h"], "blocks": tr["blocks"]}],
                })

        plans = _build_xyz_plans(sheets, transposed, material_code, sheet_w, sheet_h, trim_mm, remnant_min_mm)
        ev = _eval_key(plans)
        if best_eval is None or ev < best_eval:
            best_eval, best_plans = ev, plans

    return best_plans


# ==============================================================================
# ОБЩЕЕ ЯДРО ГИЛЬОТИННОГО ДЕРЕВА (Методы 3, 4, 6, 8)
# ==============================================================================
@dataclass
class _FreeRect:
    x: int
    y: int
    w: int
    h: int
    stage: int
    last_axis: str


def _next_stage(cur_stage: int, last_axis: str, cut_axis: str) -> int:
    return cur_stage + 1 if (last_axis == "" or last_axis != cut_axis) else cur_stage


def _can_split(fr: _FreeRect, rem_w: int, rem_h: int, max_stage: int) -> tuple[bool, bool]:
    if rem_w == 0 and rem_h == 0:
        return True, True
    if rem_w == 0:
        return (_next_stage(fr.stage, fr.last_axis, "H") <= max_stage), False
    if rem_h == 0:
        return False, (_next_stage(fr.stage, fr.last_axis, "V") <= max_stage)
    return (
        _next_stage(_next_stage(fr.stage, fr.last_axis, "H"), "H", "V") <= max_stage,
        _next_stage(_next_stage(fr.stage, fr.last_axis, "V"), "V", "H") <= max_stage,
    )


def _do_split(sh: dict, fr: _FreeRect, ow: int, oh: int, split_rule: str, can_h: bool, can_v: bool) -> None:
    rw, rh = fr.w - ow, fr.h - oh
    if rw == 0 and rh == 0:
        return
    if rw == 0:
        st1 = _next_stage(fr.stage, fr.last_axis, "H")
        sh["cuts"].append(CutLine(st1, fr.x, fr.y + oh, fr.x + fr.w, fr.y + oh))
        sh["free"].append(_FreeRect(fr.x, fr.y + oh, fr.w, rh, st1, "H"))
    elif rh == 0:
        st1 = _next_stage(fr.stage, fr.last_axis, "V")
        sh["cuts"].append(CutLine(st1, fr.x + ow, fr.y, fr.x + ow, fr.y + fr.h))
        sh["free"].append(_FreeRect(fr.x + ow, fr.y, rw, fr.h, st1, "V"))
    else:
        if can_h and not can_v:
            split_h = True
        elif can_v and not can_h:
            split_h = False
        elif split_rule == "MIN_AREA":
            split_h = min(fr.w * rh, rw * oh) <= min(rw * fr.h, ow * rh)
        elif split_rule == "SLAS":
            split_h = rw < rh
        elif split_rule == "LAS":
            split_h = max(fr.w * rh, rw * oh) >= max(rw * fr.h, ow * rh)
        elif split_rule == "H_FIRST":
            split_h = True
        else:
            split_h = False

        if split_h:
            st1 = _next_stage(fr.stage, fr.last_axis, "H")
            st2 = _next_stage(st1, "H", "V")
            sh["cuts"].append(CutLine(st1, fr.x, fr.y + oh, fr.x + fr.w, fr.y + oh))
            sh["cuts"].append(CutLine(st2, fr.x + ow, fr.y, fr.x + ow, fr.y + oh))
            sh["free"].append(_FreeRect(fr.x, fr.y + oh, fr.w, rh, st1, "H"))
            sh["free"].append(_FreeRect(fr.x + ow, fr.y, rw, oh, st2, "V"))
        else:
            st1 = _next_stage(fr.stage, fr.last_axis, "V")
            st2 = _next_stage(st1, "V", "H")
            sh["cuts"].append(CutLine(st1, fr.x + ow, fr.y, fr.x + ow, fr.y + fr.h))
            sh["cuts"].append(CutLine(st2, fr.x, fr.y + oh, fr.x + ow, fr.y + oh))
            sh["free"].append(_FreeRect(fr.x + ow, fr.y, rw, fr.h, st1, "V"))
            sh["free"].append(_FreeRect(fr.x, fr.y + oh, ow, rh, st2, "H"))


def _raw_to_plans(
    raw_sheets: list[dict], material_code: str, sheet_w: int, sheet_h: int, trim_mm: int, remnant_min_mm: int,
) -> list[SheetPlan]:
    plans: list[SheetPlan] = []
    for idx, sh in enumerate(raw_sheets, start=1):
        plan = SheetPlan(idx, material_code, sheet_w, sheet_h, trim_mm)
        for it, px, py, ow, oh, rot in sh["placed"]:
            plan.placements.append(PlacedItem(it, trim_mm + px, trim_mm + py, ow, oh, rot))
        for c in sh["cuts"]:
            plan.cuts.append(CutLine(c.stage, trim_mm + c.x1, trim_mm + c.y1, trim_mm + c.x2, trim_mm + c.y2))
        for fr in sh["free"]:
            if min(fr.w, fr.h) >= remnant_min_mm:
                plan.remnants.append(RemnantRect(trim_mm + fr.x, trim_mm + fr.y, fr.w, fr.h))
        plans.append(plan)
    return plans


# ==============================================================================
# СПОСОБ 3: Гильотинное дерево (Best-Fit)
# ==============================================================================
def _pack_guillotine_det(
    items: list[CutItem], uw: int, uh: int, trim_mm: int, min_waste: int,
    allow_rotate: bool, split_rule: str, score_mode: str, first_tall: bool, max_stage: int = 4,
) -> list[dict]:
    remaining = list(items)
    sheets: list[dict] = []

    while remaining:
        sh = {"free": [_FreeRect(0, 0, uw, uh, 0, "")], "placed": [], "cuts": []}
        sheets.append(sh)

        seed = remaining.pop(0)
        orients = [(seed.w, seed.h, False)] + ([(seed.h, seed.w, True)] if allow_rotate and seed.w != seed.h else [])
        valid_o = [o for o in orients if o[0] <= uw and o[1] <= uh]
        if not valid_o:
            raise ValueError(f"Деталь {seed.w}×{seed.h} мм не помещается в рабочую зону {uw}×{uh} мм.")
        ow, oh, rot = min(
            valid_o,
            key=lambda o: (0 if (_valid_rem(uw - o[0], min_waste) and _valid_rem(uh - o[1], min_waste)) else 1, -o[1] if first_tall else -o[0]),
        )
        fr0 = sh["free"].pop(0)
        sh["placed"].append((seed, 0, 0, ow, oh, rot))
        ch, cv = _can_split(fr0, fr0.w - ow, fr0.h - oh, max_stage)
        _do_split(sh, fr0, ow, oh, split_rule, ch, cv)

        while remaining and sh["free"]:
            best = None
            seen_dims: set[tuple[int, int]] = set()
            for r_idx, it in enumerate(remaining):
                dk = (it.w, it.h)
                if dk in seen_dims:
                    continue
                seen_dims.add(dk)
                orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
                mn_i, mx_i = (it.w, it.h) if it.w <= it.h else (it.h, it.w)

                for f_idx, fr in enumerate(sh["free"]):
                    if mn_i > (fr.w if fr.w <= fr.h else fr.h) or mx_i > (fr.h if fr.w <= fr.h else fr.w):
                        continue
                    for ow, oh, rot in orients:
                        if ow > fr.w or oh > fr.h:
                            continue
                        rw, rh = fr.w - ow, fr.h - oh
                        ok_w = _valid_outer(rw, min_waste, trim_mm) if (fr.x + fr.w == uw) else _valid_rem(rw, min_waste)
                        ok_h = _valid_outer(rh, min_waste, trim_mm) if (fr.y + fr.h == uh) else _valid_rem(rh, min_waste)
                        if not (ok_w and ok_h):
                            continue
                        ch, cv = _can_split(fr, rw, rh, max_stage)
                        if not (ch or cv):
                            continue
                        ex = 0 if (rw == 0 and rh == 0) else (1 if (rw == 0 or rh == 0) else 2)
                        sr = min(rw, rh)
                        area = ow * oh
                        if score_mode == "BIG_TIGHT":
                            sc = (sr // 30, -area, sr)
                        elif score_mode == "BSSF":
                            sc = (ex, sr, -area, max(rw, rh))
                        else:
                            sc = (ex, fr.w * fr.h - area, -area)
                        if best is None or sc < best[0]:
                            best = (sc, r_idx, f_idx, ow, oh, rot, ch, cv)

            if best is None:
                break
            _, r_idx, f_idx, ow, oh, rot, ch, cv = best
            it = remaining.pop(r_idx)
            fr = sh["free"].pop(f_idx)
            sh["placed"].append((it, fr.x, fr.y, ow, oh, rot))
            _do_split(sh, fr, ow, oh, split_rule, ch, cv)

    return sheets


def method_guillotine_tree(
    items: list[CutItem], material_code: str, sheet_w: int, sheet_h: int,
    trim_mm: int, min_waste_mm: int, allow_rotate: bool, remnant_min_mm: int,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    sort_orders = [
        sorted(items, key=lambda x: (-(x.w * x.h), -max(x.w, x.h))),
        sorted(items, key=lambda x: (-max(x.w, x.h), -min(x.w, x.h))),
    ]
    strategies = [
        ("LAS",     "BIG_TIGHT", False),
        ("LAS",     "BIG_TIGHT", True),
        ("LAS",     "BSSF",      False),
        ("SLAS",    "BSSF",      False),
        ("H_FIRST", "BIG_TIGHT", False),
        ("V_FIRST", "BIG_TIGHT", True),
    ]
    best_eval = None
    best_plans: list[SheetPlan] = []
    for ordered in sort_orders:
        for split_rule, score_mode, ft in strategies:
            raw = _pack_guillotine_det(ordered, uw, uh, trim_mm, min_waste_mm, allow_rotate, split_rule, score_mode, ft)
            plans = _raw_to_plans(raw, material_code, sheet_w, sheet_h, trim_mm, remnant_min_mm)
            ev = _eval_key(plans)
            if best_eval is None or ev < best_eval:
                best_eval, best_plans = ev, plans
    return best_plans


# ==============================================================================
# СПОСОБ 4: GRASP Мультистарт (остатки)
# ==============================================================================
def method_grasp_multistart(
    items: list[CutItem], material_code: str, sheet_w: int, sheet_h: int,
    trim_mm: int, min_waste_mm: int, allow_rotate: bool, remnant_min_mm: int, n_trials: int = 16,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    rng = random.Random(2026)
    base_orders = [
        sorted(items, key=lambda x: (-(x.w * x.h), -max(x.w, x.h))),
        sorted(items, key=lambda x: (-max(x.w, x.h), -min(x.w, x.h))),
        sorted(items, key=lambda x: (-min(x.w, x.h), -max(x.w, x.h))),
        sorted(items, key=lambda x: (-(x.w + x.h), -(x.w * x.h))),
    ]
    splits = ("LAS", "SLAS", "H_FIRST", "V_FIRST")
    best_eval = None
    best_plans: list[SheetPlan] = []

    for t in range(n_trials):
        rem_items = list(base_orders[t % len(base_orders)])
        split_rule = splits[(t // 2) % len(splits)]
        first_tall = bool(t % 2)
        sheets: list[dict] = []

        while rem_items:
            sh = {"free": [_FreeRect(0, 0, uw, uh, 0, "")], "placed": [], "cuts": []}
            sheets.append(sh)

            s_idx = 0 if (t < 4 or len(rem_items) <= 1) else rng.randint(0, min(2, len(rem_items) - 1))
            seed = rem_items.pop(s_idx)
            orients = [(seed.w, seed.h, False)] + ([(seed.h, seed.w, True)] if allow_rotate and seed.w != seed.h else [])
            valid_o = [o for o in orients if o[0] <= uw and o[1] <= uh]
            if not valid_o:
                raise ValueError(f"Деталь {seed.w}×{seed.h} мм не помещается в рабочую зону {uw}×{uh} мм.")
            ow, oh, rot = min(
                valid_o,
                key=lambda o: (0 if (_valid_rem(uw - o[0], min_waste_mm) and _valid_rem(uh - o[1], min_waste_mm)) else 1, -o[1] if first_tall else -o[0]),
            )
            fr0 = sh["free"].pop(0)
            sh["placed"].append((seed, 0, 0, ow, oh, rot))
            ch, cv = _can_split(fr0, fr0.w - ow, fr0.h - oh, 4)
            _do_split(sh, fr0, ow, oh, split_rule, ch, cv)

            while rem_items and sh["free"]:
                cands = []
                seen: set[tuple[int, int]] = set()
                for r_idx, it in enumerate(rem_items):
                    dk = (it.w, it.h)
                    if dk in seen:
                        continue
                    seen.add(dk)
                    orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
                    mn_i, mx_i = (it.w, it.h) if it.w <= it.h else (it.h, it.w)

                    for f_idx, fr in enumerate(sh["free"]):
                        if mn_i > (fr.w if fr.w <= fr.h else fr.h) or mx_i > (fr.h if fr.w <= fr.h else fr.w):
                            continue
                        for ow, oh, rot in orients:
                            if ow > fr.w or oh > fr.h:
                                continue
                            rw, rh = fr.w - ow, fr.h - oh
                            ok_w = _valid_outer(rw, min_waste_mm, trim_mm) if (fr.x + fr.w == uw) else _valid_rem(rw, min_waste_mm)
                            ok_h = _valid_outer(rh, min_waste_mm, trim_mm) if (fr.y + fr.h == uh) else _valid_rem(rh, min_waste_mm)
                            if not (ok_w and ok_h):
                                continue
                            ch, cv = _can_split(fr, rw, rh, 4)
                            if not (ch or cv):
                                continue
                            sr = min(rw, rh)
                            area = ow * oh
                            rem_bonus = -1 if ((rw >= remnant_min_mm and fr.h >= remnant_min_mm) or (rh >= remnant_min_mm and fr.w >= remnant_min_mm)) else 0
                            sc = (sr // 25, rem_bonus, -area, sr)
                            cands.append((sc, r_idx, f_idx, ow, oh, rot, ch, cv))

                if not cands:
                    break
                cands.sort(key=lambda x: x[0])
                pick = cands[0] if (t < 4 or len(cands) == 1 or rng.random() < 0.72) else cands[1]
                _, r_idx, f_idx, ow, oh, rot, ch, cv = pick
                it = rem_items.pop(r_idx)
                fr = sh["free"].pop(f_idx)
                sh["placed"].append((it, fr.x, fr.y, ow, oh, rot))
                _do_split(sh, fr, ow, oh, split_rule, ch, cv)

        plans = _raw_to_plans(sheets, material_code, sheet_w, sheet_h, trim_mm, remnant_min_mm)
        ev = _eval_key(plans)
        if best_eval is None or ev < best_eval:
            best_eval, best_plans = ev, plans

    return best_plans


# ==============================================================================
# СПОСОБ 5: DP Полки (1D-рюкзак по строкам — сквозные полки под ручную ломку)
# ==============================================================================
def _knapsack_1d_row(cands: list[tuple[int, int, int, bool, int]], cap: int, min_waste: int, trim_mm: int):
    dp: dict[int, tuple[int, tuple[int, ...]]] = {0: (0, ())}
    for c_i, (_idx, ow, _oh, _rot, area) in enumerate(cands):
        new_dp = dict(dp)
        for uw, (ua, chosen) in dp.items():
            nw = uw + ow
            if nw <= cap:
                na = ua + area
                prev = new_dp.get(nw)
                if prev is None or na > prev[0]:
                    new_dp[nw] = (na, chosen + (c_i,))
        if len(new_dp) > 140:
            buckets: dict[int, tuple[int, tuple[int, tuple[int, ...]]]] = {}
            for w_k, val in new_dp.items():
                bk = w_k // 12
                if bk not in buckets or val[0] > buckets[bk][1][0]:
                    buckets[bk] = (w_k, val)
            dp = {w_k: val for w_k, val in buckets.values()}
        else:
            dp = new_dp

    best_area = -1
    best_chosen: tuple[int, ...] = ()
    for uw, (ua, chosen) in dp.items():
        if chosen and _valid_outer(cap - uw, min_waste, trim_mm) and ua > best_area:
            best_area, best_chosen = ua, chosen
    if not best_chosen:
        for uw, (ua, chosen) in dp.items():
            if chosen and ua > best_area:
                best_area, best_chosen = ua, chosen
    return [cands[c_i] for c_i in best_chosen]


def method_dp_shelves(
    items: list[CutItem], material_code: str, sheet_w: int, sheet_h: int,
    trim_mm: int, min_waste_mm: int, allow_rotate: bool, remnant_min_mm: int,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    best_ev = None
    best_plans: list[SheetPlan] = []

    for transposed in (False, True):
        UW, UH = (uh, uw) if transposed else (uw, uh)
        remaining = list(items)
        shelves: list[dict] = []

        while remaining:
            remaining.sort(key=lambda x: (-max(x.w, x.h), -(x.w * x.h)))
            cand_hs: list[int] = []
            seen_h: set[int] = set()
            for it in remaining[:20]:
                for hc in ([it.h, it.w] if allow_rotate else [it.h]):
                    other = it.w if hc == it.h else it.h
                    if hc <= UH and other <= UW and hc not in seen_h:
                        seen_h.add(hc)
                        cand_hs.append(hc)
                    if len(cand_hs) >= 8:
                        break
                if len(cand_hs) >= 8:
                    break

            if not cand_hs:
                it0 = remaining[0]
                raise ValueError(f"Деталь {it0.w}×{it0.h} мм не помещается в рабочую зону {uw}×{uh} мм.")

            best_sh = None
            for sh_h in cand_hs:
                cands = []
                for idx, it in enumerate(remaining):
                    opts = []
                    if it.h <= sh_h and it.w <= UW and _valid_rem(sh_h - it.h, min_waste_mm):
                        opts.append((it.w, it.h, False))
                    if allow_rotate and it.w != it.h and it.w <= sh_h and it.h <= UW and _valid_rem(sh_h - it.w, min_waste_mm):
                        opts.append((it.h, it.w, True))
                    if opts:
                        ow, oh, rot = min(opts, key=lambda o: (sh_h - o[1], -o[0]))
                        cands.append((idx, ow, oh, rot, ow * oh))
                if not cands:
                    continue
                cands.sort(key=lambda c: (sh_h - c[2], -c[4]))
                picked = _knapsack_1d_row(cands[:28], UW, min_waste_mm, trim_mm)
                if not picked:
                    continue
                area = sum(p[4] for p in picked)
                sc = (-(area / (UW * sh_h)), -area)
                if best_sh is None or sc < best_sh[0]:
                    best_sh = (sc, sh_h, picked)

            if best_sh is None:
                it0 = remaining[0]
                raise ValueError(f"Не удалось уложить деталь {it0.w}×{it0.h} мм в полку.")

            _, sh_h, picked = best_sh
            cur_x = 0
            shelf_items = []
            used_idxs: set[int] = set()
            for idx, ow, oh, rot, _ in picked:
                shelf_items.append((remaining[idx], cur_x, ow, oh, rot))
                cur_x += ow
                used_idxs.add(idx)
            shelves.append({"h": sh_h, "used_w": cur_x, "items": shelf_items})
            remaining = [it for i, it in enumerate(remaining) if i not in used_idxs]

        shelves.sort(key=lambda s: -s["h"])
        raw_sheets: list[dict] = []
        for sf in shelves:
            best_s = None
            for si, sh in enumerate(raw_sheets):
                rh = UH - sh["used_h"]
                if sf["h"] <= rh and _valid_outer(rh - sf["h"], min_waste_mm, trim_mm):
                    sc = (rh - sf["h"], si)
                    if best_s is None or sc < best_s[0]:
                        best_s = (sc, si)
            if best_s is not None:
                sh = raw_sheets[best_s[1]]
                sh["shelves"].append((sh["used_h"], sf))
                sh["used_h"] += sf["h"]
            else:
                raw_sheets.append({"used_h": sf["h"], "shelves": [(0, sf)]})

        plans: list[SheetPlan] = []
        for idx, sh in enumerate(raw_sheets, start=1):
            plan = SheetPlan(idx, material_code, sheet_w, sheet_h, trim_mm)
            for sy, sf in sh["shelves"]:
                if sy + sf["h"] < UH:
                    if not transposed:
                        plan.cuts.append(CutLine(1, trim_mm, trim_mm + sy + sf["h"], trim_mm + UW, trim_mm + sy + sf["h"]))
                    else:
                        plan.cuts.append(CutLine(1, trim_mm + sy + sf["h"], trim_mm, trim_mm + sy + sf["h"], trim_mm + UW))
                for it, px, ow, oh, rot in sf["items"]:
                    if not transposed:
                        plan.placements.append(PlacedItem(it, trim_mm + px, trim_mm + sy, ow, oh, rot))
                        if px + ow < UW:
                            plan.cuts.append(CutLine(2, trim_mm + px + ow, trim_mm + sy, trim_mm + px + ow, trim_mm + sy + sf["h"]))
                        if oh < sf["h"]:
                            plan.cuts.append(CutLine(3, trim_mm + px, trim_mm + sy + oh, trim_mm + px + ow, trim_mm + sy + oh))
                    else:
                        plan.placements.append(PlacedItem(it, trim_mm + sy, trim_mm + px, oh, ow, not rot))
                        if px + ow < UW:
                            plan.cuts.append(CutLine(2, trim_mm + sy, trim_mm + px + ow, trim_mm + sy + sf["h"], trim_mm + px + ow))
                        if oh < sf["h"]:
                            plan.cuts.append(CutLine(3, trim_mm + sy + oh, trim_mm + px, trim_mm + sy + oh, trim_mm + px + ow))
                rem_w = UW - sf["used_w"]
                if rem_w > 0:
                    rw, rh = (sf["h"], rem_w) if transposed else (rem_w, sf["h"])
                    rx, ry = (trim_mm + sy, trim_mm + sf["used_w"]) if transposed else (trim_mm + sf["used_w"], trim_mm + sy)
                    if min(rw, rh) >= remnant_min_mm:
                        plan.remnants.append(RemnantRect(rx, ry, rw, rh))
            rem_h = UH - sh["used_h"]
            if rem_h > 0:
                rw, rh = (rem_h, UW) if transposed else (UW, rem_h)
                rx, ry = (trim_mm + sh["used_h"], trim_mm) if transposed else (trim_mm, trim_mm + sh["used_h"])
                if min(rw, rh) >= remnant_min_mm:
                    plan.remnants.append(RemnantRect(rx, ry, rw, rh))
            plans.append(plan)

        ev = _eval_key(plans)
        if best_ev is None or ev < best_ev:
            best_ev, best_plans = ev, plans

    return best_plans


# ==============================================================================
# СПОСОБ 6: Глобальный Best-Fit (поиск по всем открытым листам)
# ==============================================================================
def method_global_bestfit(
    items: list[CutItem], material_code: str, sheet_w: int, sheet_h: int,
    trim_mm: int, min_waste_mm: int, allow_rotate: bool, remnant_min_mm: int,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    sort_keys = [
        lambda x: (-(x.w * x.h), -max(x.w, x.h)),
        lambda x: (-max(x.w, x.h), -min(x.w, x.h)),
        lambda x: (-(x.w + x.h), -(x.w * x.h)),
        lambda x: (-min(x.w, x.h), -(x.w * x.h)),
    ]
    best_ev = None
    best_plans: list[SheetPlan] = []

    for sk in sort_keys:
        ordered = sorted(items, key=sk)
        for split_rule in ("LAS", "SLAS", "MIN_AREA"):
            for fit_mode in ("BAF", "BSSF"):
                sheets: list[dict] = []
                for it in ordered:
                    orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
                    best = None
                    for s_i, sh in enumerate(sheets):
                        for f_i, fr in enumerate(sh["free"]):
                            for ow, oh, rot in orients:
                                if ow > fr.w or oh > fr.h:
                                    continue
                                rw, rh = fr.w - ow, fr.h - oh
                                ok_w = _valid_outer(rw, min_waste_mm, trim_mm) if (fr.x + fr.w == uw) else _valid_rem(rw, min_waste_mm)
                                ok_h = _valid_outer(rh, min_waste_mm, trim_mm) if (fr.y + fr.h == uh) else _valid_rem(rh, min_waste_mm)
                                if not (ok_w and ok_h):
                                    continue
                                ch, cv = _can_split(fr, rw, rh, 4)
                                if not (ch or cv):
                                    continue
                                exact = 0 if (rw == 0 and rh == 0) else (1 if (rw == 0 or rh == 0) else 2)
                                sc = (exact, fr.w * fr.h - ow * oh, min(rw, rh), s_i) if fit_mode == "BAF" else (exact, min(rw, rh), max(rw, rh), s_i)
                                if best is None or sc < best[0]:
                                    best = (sc, s_i, f_i, ow, oh, rot, ch, cv)

                    if best is None:
                        valid_o = [o for o in orients if o[0] <= uw and o[1] <= uh]
                        if not valid_o:
                            raise ValueError(f"Деталь {it.w}×{it.h} мм не помещается в рабочую зону {uw}×{uh} мм.")
                        sh = {"free": [_FreeRect(0, 0, uw, uh, 0, "")], "placed": [], "cuts": []}
                        sheets.append(sh)
                        ow, oh, rot = min(valid_o, key=lambda o: -o[0])
                        fr = sh["free"].pop(0)
                        sh["placed"].append((it, 0, 0, ow, oh, rot))
                        ch, cv = _can_split(fr, fr.w - ow, fr.h - oh, 4)
                        _do_split(sh, fr, ow, oh, split_rule, ch, cv)
                    else:
                        _, s_i, f_i, ow, oh, rot, ch, cv = best
                        sh = sheets[s_i]
                        fr = sh["free"].pop(f_i)
                        sh["placed"].append((it, fr.x, fr.y, ow, oh, rot))
                        _do_split(sh, fr, ow, oh, split_rule, ch, cv)

                plans = _raw_to_plans(sheets, material_code, sheet_w, sheet_h, trim_mm, remnant_min_mm)
                ev = _eval_key(plans)
                if best_ev is None or ev < best_ev:
                    best_ev, best_plans = ev, plans

    return best_plans


# ==============================================================================
# СПОСОБ 7: Чистый 2-стадийный X-Y (самая простая ручная ломка)
# ==============================================================================
def method_two_stage_xy(
    items: list[CutItem], material_code: str, sheet_w: int, sheet_h: int,
    trim_mm: int, min_waste_mm: int, allow_rotate: bool, remnant_min_mm: int,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    best_ev = None
    best_plans: list[SheetPlan] = []

    for transposed in (False, True):
        UW, UH = (uh, uw) if transposed else (uw, uh)
        for sk in (
            lambda x: (-max(x.w, x.h), -min(x.w, x.h)),
            lambda x: (-min(x.w, x.h), -max(x.w, x.h)),
            lambda x: (-(x.w * x.h), -max(x.w, x.h)),
        ):
            ordered = sorted(items, key=sk)
            for orient_pref in (0, 1):
                stripes: list[dict] = []
                for it in ordered:
                    orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
                    valid = [o for o in orients if o[0] <= UW and o[1] <= UH]
                    if not valid:
                        raise ValueError(f"Деталь {it.w}×{it.h} мм не помещается в рабочую зону {uw}×{uh} мм.")
                    best_st = None
                    for st_i, st in enumerate(stripes):
                        rh = UH - st["used_h"]
                        for ow, oh, rot in valid:
                            if ow <= st["w"] and oh <= rh and _valid_rem(st["w"] - ow, min_waste_mm) and _valid_outer(rh - oh, min_waste_mm, trim_mm):
                                sc = (st["w"] - ow, rh - oh)
                                if best_st is None or sc < best_st[0]:
                                    best_st = (sc, st_i, ow, oh, rot)
                    if best_st is not None:
                        _, st_i, ow, oh, rot = best_st
                        st = stripes[st_i]
                        st["items"].append((it, st["used_h"], ow, oh, rot))
                        st["used_h"] += oh
                    else:
                        ow, oh, rot = min(valid, key=lambda o: (-o[1] if orient_pref == 0 else -o[0]))
                        stripes.append({"w": ow, "used_h": oh, "items": [(it, 0, ow, oh, rot)]})

                stripes.sort(key=lambda s: -s["w"])
                raw_sheets: list[dict] = []
                for st in stripes:
                    best_s = None
                    for si, sh in enumerate(raw_sheets):
                        rx = UW - sh["used_x"]
                        if st["w"] <= rx and _valid_outer(rx - st["w"], min_waste_mm, trim_mm):
                            sc = (rx - st["w"], si)
                            if best_s is None or sc < best_s[0]:
                                best_s = (sc, si)
                    if best_s is not None:
                        sh = raw_sheets[best_s[1]]
                        sh["stripes"].append((sh["used_x"], st))
                        sh["used_x"] += st["w"]
                    else:
                        raw_sheets.append({"used_x": st["w"], "stripes": [(0, st)]})

                plans: list[SheetPlan] = []
                for idx, sh in enumerate(raw_sheets, start=1):
                    pl = SheetPlan(idx, material_code, sheet_w, sheet_h, trim_mm)
                    for sx, st in sh["stripes"]:
                        if sx + st["w"] < UW:
                            if not transposed:
                                pl.cuts.append(CutLine(1, trim_mm + sx + st["w"], trim_mm, trim_mm + sx + st["w"], trim_mm + UH))
                            else:
                                pl.cuts.append(CutLine(1, trim_mm, trim_mm + sx + st["w"], trim_mm + UH, trim_mm + sx + st["w"]))
                        for it, py, ow, oh, rot in st["items"]:
                            if not transposed:
                                pl.placements.append(PlacedItem(it, trim_mm + sx, trim_mm + py, ow, oh, rot))
                                if py + oh < UH:
                                    pl.cuts.append(CutLine(2, trim_mm + sx, trim_mm + py + oh, trim_mm + sx + st["w"], trim_mm + py + oh))
                                if ow < st["w"]:
                                    pl.cuts.append(CutLine(3, trim_mm + sx + ow, trim_mm + py, trim_mm + sx + ow, trim_mm + py + oh))
                            else:
                                pl.placements.append(PlacedItem(it, trim_mm + py, trim_mm + sx, oh, ow, not rot))
                                if py + oh < UH:
                                    pl.cuts.append(CutLine(2, trim_mm + py + oh, trim_mm + sx, trim_mm + py + oh, trim_mm + sx + st["w"]))
                                if ow < st["w"]:
                                    pl.cuts.append(CutLine(3, trim_mm + py, trim_mm + sx + ow, trim_mm + py + oh, trim_mm + sx + ow))
                        rem_h = UH - st["used_h"]
                        if rem_h > 0:
                            rw, rh = (rem_h, st["w"]) if transposed else (st["w"], rem_h)
                            rx, ry = (trim_mm + st["used_h"], trim_mm + sx) if transposed else (trim_mm + sx, trim_mm + st["used_h"])
                            if min(rw, rh) >= remnant_min_mm:
                                pl.remnants.append(RemnantRect(rx, ry, rw, rh))
                    rem_x = UW - sh["used_x"]
                    if rem_x > 0:
                        rw, rh = (UH, rem_x) if transposed else (rem_x, UH)
                        rx, ry = (trim_mm, trim_mm + sh["used_x"]) if transposed else (trim_mm + sh["used_x"], trim_mm)
                        if min(rw, rh) >= remnant_min_mm:
                            pl.remnants.append(RemnantRect(rx, ry, rw, rh))
                    plans.append(pl)

                ev = _eval_key(plans)
                if best_ev is None or ev < best_ev:
                    best_ev, best_plans = ev, plans

    return best_plans


# ==============================================================================
# СПОСОБ 8: LNS Перепаковка (Ruin & Recreate слабых листов)
# ==============================================================================
def _pack_one_sheet_ratio(
    rem_items: list[CutItem], uw: int, uh: int, trim_mm: int, min_waste: int,
    allow_rotate: bool, split_rule: str, first_tall: bool,
) -> dict:
    sh = {"free": [_FreeRect(0, 0, uw, uh, 0, "")], "placed": [], "cuts": []}
    seed = rem_items.pop(0)
    orients = [(seed.w, seed.h, False)] + ([(seed.h, seed.w, True)] if allow_rotate and seed.w != seed.h else [])
    valid_o = [o for o in orients if o[0] <= uw and o[1] <= uh]
    if not valid_o:
        raise ValueError(f"Деталь {seed.w}×{seed.h} мм не помещается в рабочую зону {uw}×{uh} мм.")
    ow, oh, rot = min(valid_o, key=lambda o: (-o[1] if first_tall else -o[0]))
    fr0 = sh["free"].pop(0)
    sh["placed"].append((seed, 0, 0, ow, oh, rot))
    ch, cv = _can_split(fr0, fr0.w - ow, fr0.h - oh, 4)
    _do_split(sh, fr0, ow, oh, split_rule, ch, cv)

    while rem_items and sh["free"]:
        best = None
        seen: set[tuple[int, int]] = set()
        for r_idx, it in enumerate(rem_items):
            dk = (it.w, it.h)
            if dk in seen:
                continue
            seen.add(dk)
            orients = [(it.w, it.h, False)] + ([(it.h, it.w, True)] if allow_rotate and it.w != it.h else [])
            mn_i, mx_i = (it.w, it.h) if it.w <= it.h else (it.h, it.w)
            for f_idx, fr in enumerate(sh["free"]):
                if mn_i > (fr.w if fr.w <= fr.h else fr.h) or mx_i > (fr.h if fr.w <= fr.h else fr.w):
                    continue
                for ow, oh, rot in orients:
                    if ow > fr.w or oh > fr.h:
                        continue
                    rw, rh = fr.w - ow, fr.h - oh
                    ok_w = _valid_outer(rw, min_waste, trim_mm) if (fr.x + fr.w == uw) else _valid_rem(rw, min_waste)
                    ok_h = _valid_outer(rh, min_waste, trim_mm) if (fr.y + fr.h == uh) else _valid_rem(rh, min_waste)
                    if not (ok_w and ok_h):
                        continue
                    ch, cv = _can_split(fr, rw, rh, 4)
                    if not (ch or cv):
                        continue
                    ratio = (ow * oh) / (fr.w * fr.h)
                    sc = (min(rw, rh) // 20, -ratio, -(ow * oh))
                    if best is None or sc < best[0]:
                        best = (sc, r_idx, f_idx, ow, oh, rot, ch, cv)
        if best is None:
            break
        _, r_idx, f_idx, ow, oh, rot, ch, cv = best
        it = rem_items.pop(r_idx)
        fr = sh["free"].pop(f_idx)
        sh["placed"].append((it, fr.x, fr.y, ow, oh, rot))
        _do_split(sh, fr, ow, oh, split_rule, ch, cv)
    return sh


def method_lns_repack(
    items: list[CutItem], material_code: str, sheet_w: int, sheet_h: int,
    trim_mm: int, min_waste_mm: int, allow_rotate: bool, remnant_min_mm: int, n_rounds: int = 12,
) -> list[SheetPlan]:
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    rng = random.Random(31415)

    rem = sorted(items, key=lambda x: (-(x.w * x.h), -max(x.w, x.h)))
    best_raw: list[dict] = []
    while rem:
        best_raw.append(_pack_one_sheet_ratio(rem, uw, uh, trim_mm, min_waste_mm, allow_rotate, "LAS", False))

    best_plans = _raw_to_plans(best_raw, material_code, sheet_w, sheet_h, trim_mm, remnant_min_mm)
    best_ev = _eval_key(best_plans)

    if len(best_raw) >= 2:
        for rnd in range(n_rounds):
            indexed = sorted(range(len(best_raw)), key=lambda i: sum(p[3] * p[4] for p in best_raw[i]["placed"]))
            k_ruin = min(len(best_raw), 2 + (rnd % 3))
            ruin_set = set(indexed[:k_ruin])
            if len(best_raw) > k_ruin and rnd % 2 == 1:
                ruin_set.add(rng.choice(indexed[k_ruin:]))

            kept = [sh for i, sh in enumerate(best_raw) if i not in ruin_set]
            pool = [p[0] for i in ruin_set for p in best_raw[i]["placed"]]

            mode = rnd % 4
            if mode == 0:
                pool.sort(key=lambda x: (-max(x.w, x.h), -min(x.w, x.h)))
            elif mode == 1:
                pool.sort(key=lambda x: (-(x.w * x.h), -max(x.w, x.h)))
            elif mode == 2:
                pool.sort(key=lambda x: (-min(x.w, x.h), -(x.w * x.h)))
            else:
                rng.shuffle(pool)

            sr = "LAS" if rnd % 2 == 0 else "SLAS"
            ft = bool((rnd // 2) % 2)
            rebuilt = []
            while pool:
                rebuilt.append(_pack_one_sheet_ratio(pool, uw, uh, trim_mm, min_waste_mm, allow_rotate, sr, ft))

            cand_raw = kept + rebuilt
            cand_plans = _raw_to_plans(cand_raw, material_code, sheet_w, sheet_h, trim_mm, remnant_min_mm)
            ev = _eval_key(cand_plans)
            if ev < best_ev:
                best_ev, best_raw, best_plans = ev, cand_raw, cand_plans

    return best_plans


# ==============================================================================
# РЕЕСТР ВСЕХ 8 СПОСОБОВ РАСКРОЯ
# ==============================================================================
CUTTING_METHODS: list[tuple[str, str, Callable[..., list[SheetPlan]]]] = [
    ("xyz_traverses",    "1. X-Y-Z Траверсы (ручн. ломка)",  method_xyz_traverses),
    ("knapsack_strips",  "2. Рюкзак по полосам (2D Strips)", method_knapsack_strips),
    ("guillotine_tree",  "3. Гильотинное дерево (Best-Fit)", method_guillotine_tree),
    ("grasp_multistart", "4. GRASP Мультистарт (остатки)",   method_grasp_multistart),
    ("dp_shelves",       "5. DP Полки (1D рюкзак строк)",    method_dp_shelves),
    ("global_bestfit",   "6. Глобальный Best-Fit (все л.)",  method_global_bestfit),
    ("two_stage_xy",     "7. Чистый 2-стадийный X-Y",        method_two_stage_xy),
    ("lns_repack",       "8. LNS Перепаковка (слаб. листы)", method_lns_repack),
]


def run_methods_for_material(
    items: list[CutItem],
    material_code: str,
    sheet_w: int = 3210,
    sheet_h: int = 2250,
    trim_mm: int = 20,
    min_waste_mm: int = 20,
    allow_rotate: bool = True,
    remnant_min_mm: int = 500,
    selected_method_key: str = "auto",
    on_method_done: Callable[[MethodResult], None] | None = None,
) -> tuple[MethodResult, list[MethodResult]]:
    if not items:
        raise ValueError("Список заготовок пуст.")
    uw, uh = sheet_w - 2 * trim_mm, sheet_h - 2 * trim_mm
    if uw <= 0 or uh <= 0:
        raise ValueError(f"Некорректный формат листа {sheet_w}×{sheet_h} при торцевании {trim_mm} мм.")

    methods_to_run = (
        CUTTING_METHODS
        if selected_method_key == "auto"
        else [m for m in CUTTING_METHODS if m[0] == selected_method_key]
    )
    if not methods_to_run:
        methods_to_run = CUTTING_METHODS

    results: list[MethodResult] = []
    for m_key, m_name, fn in methods_to_run:
        t0 = time.perf_counter()
        plans = fn(
            items=items,
            material_code=material_code,
            sheet_w=sheet_w,
            sheet_h=sheet_h,
            trim_mm=trim_mm,
            min_waste_mm=min_waste_mm,
            allow_rotate=allow_rotate,
            remnant_min_mm=remnant_min_mm,
        )
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        sh_cnt, pcs_cnt, w_clean, w_rem, rem_cnt, rem_m2, cuts_cnt = compute_batch_metrics(plans)
        res = MethodResult(
            method_key=m_key,
            method_name=m_name,
            material_code=material_code,
            plans=plans,
            sheets_count=sh_cnt,
            pieces_count=pcs_cnt,
            waste_clean_pct=w_clean,
            waste_with_rem_pct=w_rem,
            remnants_count=rem_cnt,
            remnants_area_m2=rem_m2,
            cuts_count=cuts_cnt,
            elapsed_ms=elapsed_ms,
        )
        results.append(res)
        if on_method_done is not None:
            on_method_done(res)

    best = min(
        results,
        key=lambda r: (r.sheets_count, round(r.waste_clean_pct, 4), round(r.waste_with_rem_pct, 4), r.cuts_count),
    )
    best.is_best = True
    return best, results