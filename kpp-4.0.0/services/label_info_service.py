#!/usr/bin/env -S python3
# -*- coding: utf-8 -*-
"""
Формирование полных данных по детали в формате модуля печати этикеток ERP
(nakl_raskroy.py v7.4: CODE_DETAL, сокращения профиля/штапика, цвет, L + углы,
фурнитура и открывание строго по створке / изделию RAMAID без утечки на глухари,
уплотнитель, штапик, примечание, дата отгрузки и номер машины).
"""

import re
from datetime import date, datetime
from typing import Optional

import pymysql
from pymysql.cursors import DictCursor

from models import Detal, LabelInfo

ABBREV_RULES = [
    (re.compile(r"\*?\s*штапик", re.IGNORECASE), " "),
    (re.compile(r"створка", re.IGNORECASE), "СТВ"),
    (re.compile(r"константа|constanta", re.IGNORECASE), "КОН"),
    (re.compile(r"интел+ио", re.IGNORECASE), "ИНТ"),
    (re.compile(r"делайт", re.IGNORECASE), "ДЛТ"),
    (re.compile(r"грацио", re.IGNORECASE), "ГРЦ"),
    (re.compile(r"двери", re.IGNORECASE), "ДВР"),
    (re.compile(r"импост", re.IGNORECASE), "ИМП"),
]

_LOCK_EXCLUDE_TOKENS = (
    "туалет", "планк", "ответн", "сердцев", "цилиндр", "ключ",
    "накладк", "винт", "саморез", "армир", "м/с", "моск", "ручк",
)
_HINGE_INCLUDE_TOKENS = (
    "двер", "elementis", "элементис", "iq+", "iq ", "vinaks", "винакс",
    "3d", "dr.hahn", "hahn", "simonswerk", "fapim", "roto door", "скрыт",
)
_HINGE_EXCLUDE_TOKENS = (
    "м/с", "моск", "окон", "s-3", "верхн", "нижн", "накладк", "колпач",
    "винт", "саморез", "штифт", "шаблон", "декор", "подклад", "втулк", "ответн",
)
_SHPROS_TOKENS = ("шпрос", "shpros", "раскладк", "фальш")


def _is_shpros_name(matname) -> bool:
    m = _clean_str(matname).lower()
    return any(tok in m for tok in _SHPROS_TOKENS)


def _find_col_ci(cols: list[str], exact_cands: list[str], substr_cands: list[str] = ()) -> Optional[str]:
    cmap = {c.strip().lower(): c for c in cols}
    for cand in exact_cands:
        if cand.lower() in cmap:
            return cmap[cand.lower()]
    for c in cols:
        cl = c.strip().lower()
        if any(sub.lower() in cl for sub in substr_cands):
            return c
    return None


def _is_piece_edizm(edizm) -> bool:
    e = _clean_str(edizm).lower()
    return (not e) or ("шт" in e) or ("компл" in e) or ("к-т" in e)


def parse_locks_and_hinges_rows(rows: list[dict]) -> tuple[str, str]:
    """
    Формирует строки «Замок» (артикул и наименование) и «Петли» (артикул, наименование, цвет)
    из набора записей BASE14 / CCALC_TBL, уже отфильтрованного по изделию (RAMAID).
    """
    lock_furn: list[str] = []
    lock_any: list[str] = []
    hinges: list[str] = []

    for r in (rows or ()):
        raw_name = _clean_str(r.get("MATNAME"))
        if not raw_name:
            continue
        m_low = re.sub(r"\s+", " ", raw_name.lower()).strip()
        if not _is_piece_edizm(r.get("EDIZM")):
            continue
        art = _clean_str(r.get("MATART")) or _clean_str(r.get("ART"))
        name_clean = re.sub(r"\s+", " ", raw_name.lstrip("*").strip())
        raz_low = _clean_str(r.get("RAZDEL")).lower()

        # 1. Замок (артикул и наименование)
        if "замок" in m_low and not any(ex in m_low for ex in _LOCK_EXCLUDE_TOKENS):
            if art and art.lower() not in name_clean.lower():
                entry_l = f"{art} {name_clean}"
            else:
                entry_l = name_clean
            if raz_low == "фурнитура":
                if entry_l not in lock_furn:
                    lock_furn.append(entry_l)
            if entry_l not in lock_any:
                lock_any.append(entry_l)

        # 2. Петли (артикул, наименование, цвет)
        if (
            "петл" in m_low
            and any(inc in m_low for inc in _HINGE_INCLUDE_TOKENS)
            and not any(ex in m_low for ex in _HINGE_EXCLUDE_TOKENS)
        ):
            col_s = clean_color(r.get("MATCOLOR"))
            parts_h = []
            if art and art.lower() not in name_clean.lower():
                parts_h.append(art)
            parts_h.append(name_clean)
            if col_s and col_s.lower() not in name_clean.lower():
                parts_h.append(col_s)
            entry_h = " ".join(parts_h)
            if entry_h not in hinges:
                hinges.append(entry_h)

    locks_final = lock_furn if lock_furn else lock_any
    return "; ".join(locks_final), "; ".join(hinges)


def _extract_locks_and_hinges_from_base14(
    cur,
    src_db: str,
    zk: str,
    resolved_k_vals: set[int],
    rama_id: Optional[int],
) -> tuple[str, str, bool]:
    """
    Читает замки и петли строго ПО ИЗДЕЛИЮ (ZAKNUM + KONID/KONNUM + RAMAID) из CCALC.BASE14.
    Возвращает (lock_info, hinge_info, resolved_ok).
    """
    try:
        cur.execute(f"SHOW TABLES FROM `{src_db}` LIKE 'BASE14'")
        if not cur.fetchone():
            return "", "", False
        cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`BASE14`")
        b14_cols = [r["Field"] for r in cur.fetchall()]
        c_zak = _find_col_ci(b14_cols, ["ZAKNUM"], ["zak"])
        c_name = _find_col_ci(b14_cols, ["MATNAME", "NAME"], ["matname", "name"])
        if not c_zak or not c_name:
            return "", "", False
        c_matart = _find_col_ci(b14_cols, ["MATART"], [])
        c_art = _find_col_ci(b14_cols, ["ART"], ["art"])
        c_col = _find_col_ci(b14_cols, ["MATCOLOR", "MATKOLOR", "COLOR", "COLORNAME"], ["color", "kolor", "цвет"])
        c_raz = _find_col_ci(b14_cols, ["RAZDEL"], ["razdel"])
        c_ed = _find_col_ci(b14_cols, ["EDIZM"], ["edizm"])
        c_kid = _find_col_ci(b14_cols, ["KONID"], [])
        c_knum = _find_col_ci(b14_cols, ["KONNUM"], [])
        c_rama = _find_col_ci(b14_cols, ["RAMAID"], ["rama"])

        sel = [
            f"`{c_matart}` AS MATART" if c_matart else "'' AS MATART",
            f"`{c_art}` AS ART" if c_art else "'' AS ART",
            f"`{c_name}` AS MATNAME",
            f"`{c_col}` AS MATCOLOR" if c_col else "'' AS MATCOLOR",
            f"`{c_raz}` AS RAZDEL" if c_raz else "'' AS RAZDEL",
            f"`{c_ed}` AS EDIZM" if c_ed else "'' AS EDIZM",
        ]
        where_parts = [f"`{c_zak}` = %s"]
        params: list = [zk]
        if resolved_k_vals and (c_kid or c_knum):
            kv_list = sorted(resolved_k_vals)
            ph_k = ", ".join(["%s"] * len(kv_list))
            k_conds = []
            if c_kid:
                k_conds.append(f"`{c_kid}` IN ({ph_k})")
                params.extend(kv_list)
            if c_knum:
                k_conds.append(f"`{c_knum}` IN ({ph_k})")
                params.extend(kv_list)
            where_parts.append("(" + " OR ".join(k_conds) + ")")

        # Строгий отбор по изделию (RAMAID), чтобы фурнитура двери не попадала на соседнее глухое окно
        rid_int = _to_int_safe(rama_id)
        if c_rama and rid_int is not None and rid_int > 0:
            where_parts.append(f"`{c_rama}` = %s")
            params.append(rid_int)

        cur.execute(
            f"SELECT {', '.join(sel)} FROM `{src_db}`.`BASE14` WHERE {' AND '.join(where_parts)}",
            tuple(params),
        )
        rows = cur.fetchall() or []
    except Exception:
        return "", "", False

    lock_s, hinge_s = parse_locks_and_hinges_rows(rows)
    return lock_s, hinge_s, True


def _clean_str(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s in ("None", "\\N", "nan", "NaT") else s


def shorten_text(text) -> str:
    s = _clean_str(text)
    if not s:
        return ""
    for pattern, repl in ABBREV_RULES:
        s = pattern.sub(repl, s)
    return re.sub(r"\s+", " ", s).strip()


def clean_color(v) -> str:
    s = _clean_str(v).lstrip("#")
    return re.sub(r"\s+", " ", re.sub(r"\(.*?\)", "", s)).strip()


def _is_truthy_flag(val) -> bool:
    if val in (True, 1, -1):
        return True
    return _clean_str(val).lower() in ("1", "-1", "true")


def _norm_bc(val) -> str:
    s = _clean_str(val)
    if not s:
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    return s.lstrip("0") or "0"


def _to_int_safe(val) -> Optional[int]:
    s = _clean_str(val)
    if not s:
        return None
    if s.endswith(".0"):
        s = s[:-2]
    try:
        return int(s)
    except (ValueError, TypeError):
        try:
            return int(round(float(s.replace(",", "."))))
        except (ValueError, TypeError):
            return None


def _norm_cd_base(val) -> str:
    s = re.sub(r"\s+", " ", _clean_str(val))
    if not s:
        return ""
    tok = s.split(" ")[0].upper()
    return tok.replace("К", "K")


def _parse_geometry_points(geom_str) -> list[tuple[float, float]]:
    pts = []
    for part in _clean_str(geom_str).split("|"):
        part = part.strip()
        if not part or ";" not in part:
            continue
        p = part.split(";")
        if len(p) >= 2:
            try:
                pts.append((float(p[0].replace(",", ".")), float(p[1].replace(",", "."))))
            except ValueError:
                continue
    return pts


def _parse_db_date(val) -> Optional[date]:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = _clean_str(val)
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%Y-%m-%d %H:%M:%S", "%d.%m.%Y %H:%M:%S", "%d.%m.%y"):
        try:
            return datetime.strptime(s[:19], fmt).date()
        except ValueError:
            continue
    return None


def _format_ship_car_short(ship_val, car_val) -> str:
    dt = _parse_db_date(ship_val)
    d_s = dt.strftime("%d.%m") if dt else ""
    c_s = _clean_str(car_val)
    if c_s.endswith(".0"):
        c_s = c_s[:-2]
    if c_s == "0":
        c_s = ""
    if c_s and re.fullmatch(r"\d+[A-Za-zА-Яа-яЁё]?", c_s):
        c_s = f"М:{c_s}"
    return " ".join(x for x in (d_s, c_s) if x)


def _format_opening_pair(tname, napr) -> str:
    t = _clean_str(tname)
    n = _clean_str(napr)
    if t and n:
        return f"{t} – {n}"
    return t or n


def _b8_row_rank(row: dict) -> tuple[int, int, int]:
    t = _clean_str(row.get("TYPENAME"))
    n = _clean_str(row.get("NAPRNAME"))
    nm = _clean_str(row.get("NAME"))
    score = (2 if t else 0) + (1 if n else 0)
    has_name = 1 if nm else 0
    nid = _to_int_safe(row.get("NAMEID"))
    if nid is None:
        nid = _to_int_safe(row.get("id"))
    neg_nid = -(nid if nid is not None else 10**9)
    return (score, has_name, neg_nid)


def _merge_b8_best(existing: Optional[dict], candidate: dict) -> dict:
    if existing is None:
        return dict(candidate)
    if _b8_row_rank(candidate) > _b8_row_rank(existing):
        merged = dict(candidate)
        if not _clean_str(merged.get("NAME")) and _clean_str(existing.get("NAME")):
            merged["NAME"] = existing.get("NAME")
        return merged
    merged = dict(existing)
    if not _clean_str(merged.get("NAME")) and _clean_str(candidate.get("NAME")):
        merged["NAME"] = candidate.get("NAME")
    return merged


def _infer_opening_from_sash_bars(sash_bars: list[dict]) -> tuple[str, str]:
    handle_orient = ""
    fallback_open_type = None
    for b in sash_bars or ():
        if _is_truthy_flag(b.get("RUCHKA")):
            o = _clean_str(b.get("ORIENT")).upper()
            if o:
                handle_orient = o
        ot_raw = b.get("OPENTYPE")
        if ot_raw not in (None, "", "\\N"):
            ot_i = _to_int_safe(ot_raw)
            if ot_i is not None:
                fallback_open_type = ot_i
    tname, napr = "", ""
    if fallback_open_type == 4:
        tname = "О"
    elif fallback_open_type in (1, 2, 3) or handle_orient:
        tname = "П"
    if fallback_open_type == 2 or handle_orient == "Л":
        napr = "Пр"
    elif fallback_open_type == 1 or handle_orient == "П":
        napr = "Лв"
    return tname, napr


def format_role_label(rec: dict) -> str:
    """Формирует метку конструкции/детали (из CODE_DETAL без дублирования направления; резервно KONNUM/KONID.OBJID)."""
    gri = _clean_str(rec.get("GRI")).lower()
    letter = _clean_str(rec.get("ORIENT2") if gri == "3" else rec.get("ORIENT"))
    cd = re.sub(r"\s+", " ", _clean_str(rec.get("CODE_DETAL")))
    if cd:
        tokens = cd.split(" ")
        last_tok = tokens[-1].upper() if len(tokens) > 1 else ""
        if letter and last_tok not in ("Л", "П", "В", "Н", "L", "R", "T", "B", "H", "V"):
            role = f"{cd} {letter}"
        else:
            role = cd
    else:
        k_val = rec.get("KONNUM") if rec.get("KONNUM") not in (None, "", 0, "0") else rec.get("KONID")
        obj_v = rec.get("OBJID")
        if k_val not in (None, "") and obj_v not in (None, ""):
            role = f"K{k_val}.{obj_v}" + (f" {letter}" if letter else "")
        elif k_val not in (None, ""):
            role = f"K{k_val}" + (f" {letter}" if letter else "")
        else:
            role = _clean_str(rec.get("KONNAME"))
    if _is_truthy_flag(rec.get("RUCHKA")) and "рчк" not in role.lower():
        role += "Рчк"
    return role


def _connect_ccalc(cfg):
    return pymysql.connect(
        host=cfg.ccalc_host,
        port=cfg.ccalc_port,
        user=cfg.ccalc_user,
        password=cfg.ccalc_password,
        database=cfg.ccalc_name,
        charset=cfg.ccalc_charset,
        cursorclass=DictCursor,
        autocommit=True,
        connect_timeout=1.5,
        read_timeout=2.5,
        write_timeout=2.5,
    )


def _resolve_from_ccalc(cfg, detal: Detal) -> dict:
    """
    Читает из CCALC (BASE7, BASE8, BASE4, LIST11/LIST1) данные для одной детали:
      - CODE_DETAL, KONNUM, ANGLE_L/ANGLE_R, ORIENT/ORIENT2, RUCHKA, OBJID, RAMAID, LENGTH;
      - фурнитуру и вид открывания строго по створке / изделию (RAMAID), пусто для глухарей;
      - уплотнитель и штапик (резервно из BASE7);
      - примечание из BASE4;
      - дату отгрузки и номер машины из LIST11 / LIST1.
    """
    out = {
        "has_b7_kon": False,
        "frn_resolved": False,
        "code_detal": "",
        "konnum": None,
        "angle_l": None,
        "angle_r": None,
        "orient": "",
        "orient2": "",
        "ruchka": None,
        "objid": None,
        "ramaid": None,
        "length": None,
        "profiltype": None,
        "matname": "",
        "matcolor": "",
        "frn_name": "",
        "frn_orient": "",
        "seal_color": "",
        "stap_name": "",
        "primproizv": "",
        "ship_car": "",
        "lock_info": "",
        "hinge_info": "",
        "lock_hinge_resolved": False,
    }
    zk = _clean_str(detal.zaknum)
    if not zk or cfg is None:
        return out

    src_db = cfg.ccalc_name.replace("`", "")
    target_bc = _norm_bc(detal.code)
    target_kv = _to_int_safe(detal.konid)
    if target_kv is None:
        m_kn = re.search(r"(\d+)", _clean_str(detal.konname))
        if m_kn:
            target_kv = int(m_kn.group(1))
    target_el = _to_int_safe(detal.elemid)
    target_izd = _to_int_safe(detal.numizdelie)

    conn = None
    try:
        conn = _connect_ccalc(cfg)
        with conn.cursor() as cur:
            # 1. Загружаем профили конструкции (или заказа, если KONID не совпал) из BASE7
            rows = []
            if target_kv is not None:
                cur.execute(
                    f"SELECT KONID, KONNUM, NUMIZDELIE, RAMAID, OBJID, ELEMID, PROFILTYPE, "
                    f"BARCODE, CODE_DETAL, MATNAME, MATCOLOR, LENGTH, ANGLE_L, ANGLE_R, "
                    f"ORIENT, ORIENT2, RUCHKA, OPENTYPE, GEOMETRY, GEOMETRYB "
                    f"FROM `{src_db}`.`BASE7` "
                    f"WHERE ZAKNUM = %s AND (KONID = %s OR KONNUM = %s)",
                    (zk, target_kv, target_kv),
                )
                rows = cur.fetchall()

            has_bc = bool(target_bc) and any(_norm_bc(r.get("BARCODE")) == target_bc for r in rows)
            if not rows or (target_bc and not has_bc):
                cur.execute(
                    f"SELECT KONID, KONNUM, NUMIZDELIE, RAMAID, OBJID, ELEMID, PROFILTYPE, "
                    f"BARCODE, CODE_DETAL, MATNAME, MATCOLOR, LENGTH, ANGLE_L, ANGLE_R, "
                    f"ORIENT, ORIENT2, RUCHKA, OPENTYPE, GEOMETRY, GEOMETRYB "
                    f"FROM `{src_db}`.`BASE7` WHERE ZAKNUM = %s",
                    (zk,),
                )
                all_rows = cur.fetchall()
                if all_rows:
                    rows = all_rows

            # Находим именно нашу деталь в BASE7
            matched_row = None
            if target_bc:
                for r in rows:
                    if _norm_bc(r.get("BARCODE")) == target_bc:
                        matched_row = r
                        break
            if matched_row is None and target_kv is not None and target_el is not None:
                for r in rows:
                    rk_vals = {_to_int_safe(r.get("KONID")), _to_int_safe(r.get("KONNUM"))}
                    if target_kv in rk_vals and _to_int_safe(r.get("ELEMID")) == target_el:
                        if target_izd is None or (_to_int_safe(r.get("NUMIZDELIE")) or 1) == target_izd:
                            matched_row = r
                            break

            resolved_k_vals = set()
            if matched_row is not None:
                out["code_detal"] = _clean_str(matched_row.get("CODE_DETAL"))
                out["konnum"] = _to_int_safe(matched_row.get("KONNUM"))
                out["angle_l"] = matched_row.get("ANGLE_L")
                out["angle_r"] = matched_row.get("ANGLE_R")
                out["orient"] = _clean_str(matched_row.get("ORIENT"))
                out["orient2"] = _clean_str(matched_row.get("ORIENT2"))
                out["ruchka"] = matched_row.get("RUCHKA")
                out["objid"] = matched_row.get("OBJID")
                out["ramaid"] = _to_int_safe(matched_row.get("RAMAID"))
                out["length"] = matched_row.get("LENGTH")
                out["profiltype"] = _to_int_safe(matched_row.get("PROFILTYPE"))
                out["matname"] = _clean_str(matched_row.get("MATNAME"))
                out["matcolor"] = _clean_str(matched_row.get("MATCOLOR"))
                for kv_raw in (matched_row.get("KONID"), matched_row.get("KONNUM")):
                    kv_i = _to_int_safe(kv_raw)
                    if kv_i is not None:
                        resolved_k_vals.add(kv_i)
                if target_izd is None:
                    target_izd = _to_int_safe(matched_row.get("NUMIZDELIE")) or 1

            if target_kv is not None:
                resolved_k_vals.add(target_kv)
            if target_izd is None:
                target_izd = 1

            # Фильтруем строки BASE7, относящиеся к нашей конструкции
            kon_rows = []
            for r in rows:
                rk_vals = {
                    kv for kv in (_to_int_safe(r.get("KONID")), _to_int_safe(r.get("KONNUM")))
                    if kv is not None
                }
                if not resolved_k_vals or (rk_vals & resolved_k_vals):
                    kon_rows.append(r)

            if kon_rows:
                out["has_b7_kon"] = True

            # Уплотнитель и штапик из BASE7 (резерв, если CCALC_TBL пуст)
            for r in kon_rows:
                mn_low = _clean_str(r.get("MATNAME")).lower()
                pt = _to_int_safe(r.get("PROFILTYPE")) or 0
                if not out["seal_color"] and "уплотн" in mn_low:
                    out["seal_color"] = _clean_str(r.get("MATCOLOR"))
                if not out["stap_name"] and (pt == 5 or "штапик" in mn_low):
                    out["stap_name"] = _clean_str(r.get("MATNAME"))

            # 2. Загружаем BASE8 по конструкции для точной фурнитуры по створкам
            b8_rows = []
            try:
                cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`BASE8`")
                b8_cols = {c["Field"].upper(): c["Field"] for c in cur.fetchall()}
                if b8_cols and resolved_k_vals:
                    b8_sel = [
                        f"`{b8_cols['KONID']}` AS KONID" if "KONID" in b8_cols else "NULL AS KONID",
                        f"`{b8_cols['KONNUM']}` AS KONNUM" if "KONNUM" in b8_cols else "NULL AS KONNUM",
                        f"`{b8_cols['CODE_DETAL']}` AS CODE_DETAL" if "CODE_DETAL" in b8_cols else "'' AS CODE_DETAL",
                        f"`{b8_cols['NAME']}` AS NAME" if "NAME" in b8_cols else "'' AS NAME",
                        f"`{b8_cols['TYPENAME']}` AS TYPENAME" if "TYPENAME" in b8_cols else "'' AS TYPENAME",
                        f"`{b8_cols['NAPRNAME']}` AS NAPRNAME" if "NAPRNAME" in b8_cols else "'' AS NAPRNAME",
                        f"`{b8_cols['NAMEID']}` AS NAMEID" if "NAMEID" in b8_cols else "NULL AS NAMEID",
                    ]
                    for opt_c in ("NUMIZDELIE", "RAMAID", "OBJID"):
                        if opt_c in b8_cols:
                            b8_sel.append(f"`{b8_cols[opt_c]}` AS {opt_c}")
                    order_b8 = f" ORDER BY `{b8_cols['NAMEID']}` ASC" if "NAMEID" in b8_cols else ""
                    kv_list = sorted(resolved_k_vals)
                    ph_k = ", ".join(["%s"] * len(kv_list))
                    cur.execute(
                        f"SELECT {', '.join(b8_sel)} FROM `{src_db}`.`BASE8` "
                        f"WHERE ZAKNUM = %s AND (KONID IN ({ph_k}) OR KONNUM IN ({ph_k})){order_b8}",
                        (zk, *kv_list, *kv_list),
                    )
                    b8_rows = cur.fetchall()
            except Exception:
                b8_rows = []

            # 3. Определяем фурнитуру строго по створке / изделию RAMAID (логика nakl_raskroy v7.4)
            if kon_rows or b8_rows:
                b8_by_izd_cd, b8_by_cd, b8_by_obj = {}, {}, {}
                for r8 in b8_rows:
                    cd_b = _norm_cd_base(r8.get("CODE_DETAL"))
                    izd_8 = _to_int_safe(r8.get("NUMIZDELIE"))
                    rama_8 = _to_int_safe(r8.get("RAMAID"))
                    obj_8 = _to_int_safe(r8.get("OBJID"))
                    if cd_b:
                        b8_by_cd[cd_b] = _merge_b8_best(b8_by_cd.get(cd_b), r8)
                        if izd_8 is not None:
                            b8_by_izd_cd[(izd_8, cd_b)] = _merge_b8_best(b8_by_izd_cd.get((izd_8, cd_b)), r8)
                    if obj_8 is not None:
                        rk_o = (rama_8 if rama_8 is not None else 0, obj_8)
                        b8_by_obj[rk_o] = _merge_b8_best(b8_by_obj.get(rk_o), r8)

                sashes = {}
                bc_to_sash = {}
                el_to_sash = {}
                cd_to_sash = {}

                for b7 in kon_rows:
                    pt = _to_int_safe(b7.get("PROFILTYPE")) or 0
                    if pt != 2 or "уплотн" in _clean_str(b7.get("MATNAME")).lower():
                        continue
                    izd = _to_int_safe(b7.get("NUMIZDELIE")) or 1
                    rid = _to_int_safe(b7.get("RAMAID")) or 0
                    oid = _to_int_safe(b7.get("OBJID")) or 0
                    el = _to_int_safe(b7.get("ELEMID"))
                    bc_n = _norm_bc(b7.get("BARCODE"))
                    cd_b = _norm_cd_base(b7.get("CODE_DETAL"))

                    skey = (izd, rid, oid)
                    slot = sashes.setdefault(skey, {
                        "bars": [], "cds": set(), "min_x": None, "bbox": None,
                        "izd": izd, "rama_id": rid, "obj_id": oid,
                    })
                    slot["bars"].append(b7)
                    if cd_b:
                        slot["cds"].add(cd_b)
                        cd_to_sash.setdefault(cd_b, skey)
                    if bc_n:
                        bc_to_sash[bc_n] = skey
                    if el is not None:
                        el_to_sash[(izd, el)] = skey

                    pts = _parse_geometry_points(b7.get("GEOMETRY")) or _parse_geometry_points(b7.get("GEOMETRYB"))
                    if pts:
                        xs_p = [pt_xy[0] for pt_xy in pts]
                        ys_p = [pt_xy[1] for pt_xy in pts]
                        mx, my, Mx, My = min(xs_p), min(ys_p), max(xs_p), max(ys_p)
                        if slot["min_x"] is None or mx < slot["min_x"]:
                            slot["min_x"] = mx
                        if slot["bbox"] is None:
                            slot["bbox"] = [mx, my, Mx, My]
                        else:
                            bb = slot["bbox"]
                            bb[0], bb[1] = min(bb[0], mx), min(bb[1], my)
                            bb[2], bb[3] = max(bb[2], Mx), max(bb[3], My)

                sash_frn = {}
                sashes_by_izd_rama = {}
                sashes_by_ro = {}
                for skey, slot in sashes.items():
                    izd, rid, oid = slot["izd"], slot["rama_id"], slot["obj_id"]
                    best_r8 = None
                    for cd_b in sorted(slot["cds"]):
                        cand = b8_by_izd_cd.get((izd, cd_b))
                        if cand is not None:
                            best_r8 = _merge_b8_best(best_r8, cand)
                    if best_r8 is None:
                        for cd_b in sorted(slot["cds"]):
                            cand = b8_by_cd.get(cd_b)
                            if cand is not None:
                                best_r8 = _merge_b8_best(best_r8, cand)
                    if best_r8 is None:
                        cand = b8_by_obj.get((rid, oid))
                        if cand is not None:
                            best_r8 = _merge_b8_best(best_r8, cand)

                    fnm = _clean_str(best_r8.get("NAME")) if best_r8 else ""
                    tnm = _clean_str(best_r8.get("TYPENAME")) if best_r8 else ""
                    npr = _clean_str(best_r8.get("NAPRNAME")) if best_r8 else ""
                    if (not tnm) or (tnm.upper() in ("П", "ПО") and not npr):
                        inf_t, inf_n = _infer_opening_from_sash_bars(slot["bars"])
                        if not tnm and inf_t:
                            tnm = inf_t
                        if not npr and inf_n and tnm.upper() in ("П", "ПО"):
                            npr = inf_n
                    if fnm or tnm or npr:
                        sash_frn[skey] = (fnm, tnm, npr)
                    sashes_by_izd_rama.setdefault((izd, rid), []).append(skey)
                    sashes_by_ro.setdefault((rid, oid), []).append((izd, skey))

                # Наследование для копий NUMIZDELIE > 1
                for skey, slot in sashes.items():
                    if skey in sash_frn:
                        continue
                    peers = sorted(sashes_by_ro.get((slot["rama_id"], slot["obj_id"]), []), key=lambda x: x[0])
                    for _p_izd, p_sk in peers:
                        if p_sk in sash_frn:
                            sash_frn[skey] = sash_frn[p_sk]
                            break

                # Если в конструкции ровно 1 створка и BASE8 без CODE_DETAL
                if len(sashes) == 1:
                    only_sk = next(iter(sashes.keys()))
                    if only_sk not in sash_frn and b8_rows:
                        best_single = None
                        for r8 in b8_rows:
                            best_single = _merge_b8_best(best_single, r8)
                        if best_single:
                            fnm = _clean_str(best_single.get("NAME"))
                            tnm = _clean_str(best_single.get("TYPENAME"))
                            npr = _clean_str(best_single.get("NAPRNAME"))
                            if fnm or tnm or npr:
                                sash_frn[only_sk] = (fnm, tnm, npr)

                def _summarize(sk_list):
                    ordered = sorted(
                        sk_list,
                        key=lambda sk: (
                            sashes[sk]["min_x"] if sashes[sk]["min_x"] is not None else 1e9,
                            sashes[sk]["rama_id"],
                            sashes[sk]["obj_id"],
                        ),
                    )
                    entries = [sash_frn[sk] for sk in ordered if sk in sash_frn]
                    if not entries:
                        return None
                    if len(entries) == 1:
                        return (entries[0][0], _format_opening_pair(entries[0][1], entries[0][2]))
                    uniq = list(dict.fromkeys(entries))
                    if len(uniq) == 1:
                        return (uniq[0][0], _format_opening_pair(uniq[0][1], uniq[0][2]))
                    sum_name = " / ".join(dict.fromkeys(nm for nm, _t, _n in entries if nm))
                    sum_or = " / ".join(
                        lbl for _nm, t_v, n_v in entries
                        for lbl in (_format_opening_pair(t_v, n_v),) if lbl
                    )
                    return (sum_name, sum_or)

                det_ptype = (
                    _to_int_safe(matched_row.get("PROFILTYPE")) if matched_row is not None
                    else _to_int_safe(detal.profiltype)
                ) or 0
                det_gri = _clean_str(detal.gri).lower()
                is_sash_part = (det_ptype == 2) or (det_gri == "s")
                det_rama = out["ramaid"] if out["ramaid"] is not None else (_to_int_safe(detal.ramaid) or 0)
                det_obj = _to_int_safe(out["objid"] if out["objid"] is not None else detal.objid) or 0
                det_cd_b = _norm_cd_base(out["code_detal"])

                chosen = None
                has_unit_sashes = False
                if is_sash_part:
                    has_unit_sashes = True
                    skey = None
                    if target_bc:
                        skey = bc_to_sash.get(target_bc)
                    if skey is None and target_el is not None:
                        skey = el_to_sash.get((target_izd, target_el))
                    if skey is None and (target_izd, det_rama, det_obj) in sashes:
                        skey = (target_izd, det_rama, det_obj)
                    if skey is None and det_cd_b:
                        skey = cd_to_sash.get(det_cd_b)
                    if skey is None:
                        peers = sorted(sashes_by_ro.get((det_rama, det_obj), []), key=lambda x: x[0])
                        if peers:
                            skey = peers[0][1]
                    if skey is not None and skey in sash_frn:
                        fnm, tnm, npr = sash_frn[skey]
                        chosen = (fnm, _format_opening_pair(tnm, npr))
                else:
                    sk_list = sashes_by_izd_rama.get((target_izd, det_rama), [])
                    if not sk_list:
                        same_r = [
                            (i_v, sl) for (i_v, r_v), sl in sashes_by_izd_rama.items()
                            if r_v == det_rama and sl
                        ]
                        if same_r:
                            same_r.sort(key=lambda x: x[0])
                            sk_list = same_r[0][1]
                    if len(sk_list) > 1 and (det_ptype == 3 or det_gri == "3") and matched_row is not None:
                        mn_low = _clean_str(matched_row.get("MATNAME")).lower()
                        if "штульп" not in mn_low and "порог" not in mn_low and not _is_shpros_name(mn_low):
                            pts_i = _parse_geometry_points(matched_row.get("GEOMETRY")) or _parse_geometry_points(matched_row.get("GEOMETRYB"))
                            if pts_i:
                                mid = (
                                    sum(pt_xy[0] for pt_xy in pts_i) / len(pts_i),
                                    sum(pt_xy[1] for pt_xy in pts_i) / len(pts_i),
                                )
                                for sk in sk_list:
                                    bb = sashes[sk].get("bbox")
                                    if bb and (bb[0] + 10.0) <= mid[0] <= (bb[2] - 10.0) and (bb[1] + 10.0) <= mid[1] <= (bb[3] - 10.0):
                                        sk_list = [sk]
                                        break
                    if sk_list:
                        has_unit_sashes = True
                        chosen = _summarize(sk_list)

                if chosen is not None:
                    out["frn_name"], out["frn_orient"] = chosen
                    out["frn_resolved"] = True
                elif (not has_unit_sashes) and out["has_b7_kon"]:
                    # Глухарь: фурнитуру не печатаем и блокируем fallback из CCALC_FRN
                    out["frn_name"], out["frn_orient"] = "", ""
                    out["frn_resolved"] = True
                elif b8_rows:
                    out["frn_name"], out["frn_orient"] = "", ""
                    out["frn_resolved"] = True

            # 4. Примечание из BASE4 (если пусто в workshop.CCALC)
            if not _clean_str(detal.primproizv) and resolved_k_vals:
                try:
                    kv_list = sorted(resolved_k_vals)
                    ph_k = ", ".join(["%s"] * len(kv_list))
                    cur.execute(
                        f"SELECT MAX(PRIMPROIZV) AS PRIM FROM `{src_db}`.`BASE4` "
                        f"WHERE ZAKNUM = %s AND (KONID IN ({ph_k}) OR KONNUM IN ({ph_k}))",
                        (zk, *kv_list, *kv_list),
                    )
                    r4 = cur.fetchone()
                    if r4:
                        out["primproizv"] = _clean_str(r4.get("PRIM"))
                except Exception:
                    pass

            # 4.5. Замок (артикул и наименование) и Петли (артикул, наименование, цвет) по изделию из BASE14
            item_rama_id = out["ramaid"] if out["ramaid"] is not None else _to_int_safe(detal.ramaid)
            out["lock_info"], out["hinge_info"], out["lock_hinge_resolved"] = _extract_locks_and_hinges_from_base14(
                cur, src_db, zk, resolved_k_vals, item_rama_id
            )

            # 5. Дата отгрузки и номер машины из LIST11 / LIST1
            try:
                ship_val = car_val = None
                for tbl_name in ("LIST11", "LIST1"):
                    cur.execute(f"SHOW TABLES FROM `{src_db}` LIKE %s", (tbl_name,))
                    if not cur.fetchone():
                        continue
                    cur.execute(f"SHOW COLUMNS FROM `{src_db}`.`{tbl_name}`")
                    cols = [r["Field"] for r in cur.fetchall()]
                    cmap = {c.strip().lower(): c for c in cols}
                    c_zak = cmap.get("заказчи") or cmap.get("заказчик") or cmap.get("zaknum") or cols[0]
                    c_ship = cmap.get("дата отгрузки") or next((c for c in cols if "отгруз" in c.lower()), None)
                    c_car = cmap.get("отливы") or next((c for c in cols if "машин" in c.lower()), None)
                    if not (c_ship or c_car):
                        continue
                    s_sh = f"MAX(`{c_ship}`)" if c_ship else "NULL"
                    s_cr = f"MAX(NULLIF(TRIM(CAST(`{c_car}` AS CHAR)), ''))" if c_car else "NULL"
                    cur.execute(
                        f"SELECT {s_sh} AS SH, {s_cr} AS CR "
                        f"FROM `{src_db}`.`{tbl_name}` WHERE `{c_zak}` = %s",
                        (zk,),
                    )
                    r_sc = cur.fetchone()
                    if r_sc:
                        if ship_val is None and r_sc.get("SH") not in (None, ""):
                            ship_val = r_sc.get("SH")
                        if car_val is None and _clean_str(r_sc.get("CR")) not in ("", "0", "0.0"):
                            car_val = r_sc.get("CR")
                out["ship_car"] = _format_ship_car_short(ship_val, car_val)
            except Exception:
                pass
    except Exception:
        pass
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass
    return out


def calc_display_length_mm(raw_len, gri="", profiltype=None, matname="") -> int:
    """Возвращает размер детали для экрана: L - 6 мм для рамы и створки, L без изменений для остальных."""
    length_mm = _to_int_safe(raw_len) or 0
    if length_mm <= 0:
        return 0
    gri_low = _clean_str(gri).lower()
    pt = _to_int_safe(profiltype) or 0
    m_low = _clean_str(matname).lower()
    is_porog = (gri_low == "п") or ("порог" in m_low)
    is_frame_or_sash = (not is_porog) and ((gri_low in ("r", "s")) or (pt in (1, 2)))
    return max(0, length_mm - 6) if is_frame_or_sash else length_mm


def build_label_info(cfg, detal: Detal, ws_extras: Optional[dict] = None) -> LabelInfo:
    """Собирает полную структуру LabelInfo (как в nakl_raskroy.py v7.4, без QR-кода)."""
    ws = ws_extras or {}
    cc = _resolve_from_ccalc(cfg, detal)

    rec_for_role = {
        "GRI": detal.gri,
        "ORIENT": cc["orient"] or detal.orient,
        "ORIENT2": cc["orient2"] or detal.orient2,
        "CODE_DETAL": cc["code_detal"],
        "KONNUM": cc["konnum"],
        "KONID": detal.konid,
        "KONNAME": detal.konname,
        "OBJID": cc["objid"] if cc["objid"] is not None else detal.objid,
        "RUCHKA": cc["ruchka"] if cc["ruchka"] is not None else detal.ruchka,
    }
    role = format_role_label(rec_for_role)

    raw_len = detal.length if detal.length is not None else cc["length"]
    det_pt = detal.profiltype if detal.profiltype is not None else cc["profiltype"]
    raw_matname = detal.matname or cc["matname"]
    length_mm = calc_display_length_mm(raw_len, gri=detal.gri, profiltype=det_pt, matname=raw_matname)

    raw_al = detal.angle_l if detal.angle_l is not None else cc["angle_l"]
    raw_ar = detal.angle_r if detal.angle_r is not None else cc["angle_r"]
    angle_l = _to_int_safe(raw_al)
    angle_r = _to_int_safe(raw_ar)

    if cc["frn_resolved"]:
        frn_name = shorten_text(cc["frn_name"])
        frn_orient = cc["frn_orient"]
    else:
        frn_name = shorten_text(ws.get("frn_name"))
        frn_orient = _format_opening_pair(ws.get("frn_typename"), ws.get("frn_naprname"))

    seal_color = clean_color(ws.get("seal_color") or cc["seal_color"])
    stap_name = shorten_text(ws.get("stap_name") or cc["stap_name"])
    primproizv = shorten_text(detal.primproizv or cc["primproizv"])

    matname = shorten_text(detal.matname or cc["matname"])
    matcolor = shorten_text(clean_color(detal.matcolor or cc["matcolor"]))

    return LabelInfo(
        zaknum=_clean_str(detal.zaknum),
        role=role,
        detal_code=_clean_str(detal.code),
        matname=matname,
        matcolor=matcolor,
        length_mm=length_mm,
        angle_l=angle_l,
        angle_r=angle_r,
        frn_name=frn_name,
        frn_orient=frn_orient,
        seal_color=seal_color,
        stap_name=stap_name,
        primproizv=primproizv,
        ship_car=cc["ship_car"],
        lock_info=cc["lock_info"] if cc["lock_hinge_resolved"] else _clean_str(ws.get("lock_info")),
        hinge_info=cc["hinge_info"] if cc["lock_hinge_resolved"] else _clean_str(ws.get("hinge_info")),
    )
