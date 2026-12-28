#!/usr/bin/env -S python3
# -*- coding: utf-8 -*-
"""
Сервис расчёта таблицы работ по рабочему месту (За ед. / За день / За месяц).

Источники данных:
  • `CCALC`.`ZP_STAGE_CFG` — привязка IP рабочего места к этапу (Цех 1..4 / Погрузка);
  • `workshop`.`DETAL_TIME` (+ `workshop`.`CCALC`) — фактические сканирования на данном ПК за день и за месяц;
  • `CCALC`.`ZP_IZDEL` — рассчитанные объёмы работ по каждому изделию (рама / створка / изделие в сборе).

Выполняется с отдельными короткоживущими соединениями pymysql, поэтому полностью потокобезопасен
для фонового обновления без блокировки интерфейса Tkinter.
"""

import json
from datetime import date, datetime
from typing import Optional

import pymysql
from pymysql.cursors import DictCursor

from models import Workplace, Detal, WorkStatRow, WorksSummary


WORKSHOP_TITLES = {
    "PREP":  "Цех 1: Подготовка",
    "IMP":   "Цех 2: Импост / Резина",
    "FURN":  "Цех 3: Фурнитура",
    "GLAZE": "Цех 4: Штапиковка / ОТК",
    "LOAD":  "Погрузка",
}

UNIT_LEVEL_WORKSHOPS = {"FURN", "GLAZE", "LOAD"}

# (col_key, display_name, fmt, item_scope)
# item_scope: 'ALL' | 'RAMA' | 'STVORKA' | 'UNIT'
WORKS_BY_WORKSHOP = {
    "PREP": [
        ("__COUNT__",        "Изделий (шт.)",           "int", "ALL"),
        ("SAW_RAMA_W",       "Пила рама бел. (шт.)",    "int", "RAMA"),
        ("SAW_RAMA_C",       "Пила рама цв. (шт.)",     "int", "RAMA"),
        ("SAW_STV_W",        "Пила створка бел. (шт.)", "int", "STVORKA"),
        ("SAW_STV_C",        "Пила створка цв. (шт.)",  "int", "STVORKA"),
        ("SAW_IMP_W",        "Пила импост бел. (шт.)",  "int", "RAMA"),
        ("SAW_IMP_C",        "Пила импост цв. (шт.)",   "int", "RAMA"),
        ("ARM_STD_M",        "Армир. оконное (м)",      "f2",  "ALL"),
        ("ARM_DVER_M",       "Армир. дверное (м)",      "f2",  "ALL"),
        ("KOPYTA_VAL",       "Копыта / 8 (компл.)",     "f2",  "STVORKA"),
        ("ZAMKI_CNT",        "Замки (шт.)",             "int", "STVORKA"),
        ("DRENAZH_CNT",      "Дренаж / вент. (отв.)",   "int", "ALL"),
        ("RUCHKA_OKN_CNT",   "Ручка оконная (шт.)",     "int", "STVORKA"),
        ("NAZHIM_CNT",       "Нажимн. гарнитур (шт.)",  "int", "STVORKA"),
        ("OFIS_RUCHKA_CNT",  "Офисная ручка (шт.)",     "int", "STVORKA"),
        ("WELD_CORNERS_CNT", "Сварка углов (угл.)",     "int", "ALL"),
        ("CLEAN_CORNERS_CNT","Зачистка углов (угл.)",   "int", "ALL"),
    ],
    "IMP": [
        ("__COUNT__",            "Изделий (шт.)",         "int", "ALL"),
        ("IMP_JOINTS_CNT",       "Импост (т.с.)",         "int", "ALL"),
        ("IMP_ARM_STD_M",        "Мет. имп. стд. (м)",    "f2",  "ALL"),
        ("IMP_ARM_OTHER_M",      "Мет. имп. ост. (м)",    "f2",  "ALL"),
        ("POROG_POINTS_CNT",     "Пороги ×2 (т.с.)",      "int", "RAMA"),
        ("BRUS_M",               "Подставочник (м)",      "f2",  "RAMA"),
        ("REZINA_M",             "Резина (м)",            "f2",  "ALL"),
        ("PAINT_CORNERS_1S_CNT", "Покраска 1-ст. (угл.)", "int", "ALL"),
        ("PAINT_CORNERS_2S_CNT", "Покраска 2-ст. (угл.)", "int", "ALL"),
    ],
    "FURN": [
        ("__COUNT__",         "Изделий в сборе (шт.)",   "int", "UNIT"),
        ("FURN_KOMPL_CNT",    "Комплект фурн. (компл.)", "int", "UNIT"),
        ("PETLI_DVER_CNT",    "Петли дверные (шт.)",     "int", "UNIT"),
        ("OTVETKA_ZAMOK_CNT", "Ответка замка (шт.)",     "int", "UNIT"),
        ("SHTULP_POINTS_CNT", "Штульп ×2 (т.с.)",        "int", "UNIT"),
    ],
    "GLAZE": [
        ("__COUNT__",        "Изделий в сборе (шт.)", "int", "UNIT"),
        ("SP_LE25_CNT",      "СП ≤ 25 кг (шт.)",      "int", "UNIT"),
        ("SP_GT25_CNT",      "СП > 25 кг (шт.)",      "int", "UNIT"),
        ("SENDVICH_PERIM_M", "Сэндвич перим. (м)",    "f2",  "UNIT"),
        ("OTK_GLUHAR_CNT",   "ОТК глухарь (изд.)",    "int", "UNIT"),
        ("OTK_STV_CNT",      "ОТК со створкой (изд.)","int", "UNIT"),
    ],
    "LOAD": [
        ("__COUNT__",      "Изделий в сборе (шт.)", "int", "UNIT"),
        ("UNIT_VES_KG",    "Вес изделий (кг)",      "f2",  "UNIT"),
        ("LOAD_LE100_CNT", "До 100 кг (изд.)",      "int", "UNIT"),
        ("LOAD_GT100_CNT", "Свыше 100 кг (изд.)",   "int", "UNIT"),
    ],
}

ZP_IZDEL_SELECT_COLS = (
    "id, ZAKNUM, KONNUM, KONID, NUMIZDELIE, RAMAID, OBJID, "
    "ITEM_TYPE, IS_UNIT_ANCHOR, IS_COLORED, DETALS_JSON, UNIT_DETALS_JSON, "
    "SAW_RAMA_CNT, SAW_STV_CNT, SAW_IMP_CNT, "
    "ARM_STD_M, ARM_DVER_M, KOPYTA_VAL, ZAMKI_CNT, "
    "DRENAZH_CNT, RUCHKA_OKN_CNT, NAZHIM_CNT, OFIS_RUCHKA_CNT, "
    "WELD_CORNERS_CNT, CLEAN_CORNERS_CNT, "
    "IMP_JOINTS_CNT, IMP_ARM_STD_M, IMP_ARM_OTHER_M, POROG_POINTS_CNT, "
    "BRUS_M, REZINA_M, PAINT_CORNERS_1S_CNT, PAINT_CORNERS_2S_CNT, "
    "FURN_KOMPL_CNT, PETLI_DVER_CNT, OTVETKA_ZAMOK_CNT, SHTULP_POINTS_CNT, "
    "SP_LE25_CNT, SP_GT25_CNT, SENDVICH_PERIM_M, OTK_GLUHAR_CNT, OTK_STV_CNT, "
    "UNIT_VES_KG, LOAD_LE100_CNT, LOAD_GT100_CNT"
)


def _clean_str(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s in ("None", "\\N", "nan", "NaT") else s


def _norm_bc(val) -> str:
    s = _clean_str(val)
    if not s:
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    return s.lstrip("0") or "0"


def _to_int(val, default: int = 0) -> int:
    s = _clean_str(val)
    if not s:
        return default
    try:
        return int(round(float(s.replace(",", "."))))
    except (ValueError, TypeError):
        return default


def _to_float(val, default: float = 0.0) -> float:
    if val is None:
        return default
    try:
        return float(str(val).replace(",", ".").strip())
    except (ValueError, TypeError):
        return default


def _parse_json_barcodes(raw_json) -> list[str]:
    if not raw_json:
        return []
    try:
        arr = json.loads(raw_json)
        if isinstance(arr, list):
            return [_norm_bc(x) for x in arr if _norm_bc(x)]
    except Exception:
        pass
    return []


def _connect_workshop(cfg):
    return pymysql.connect(
        host=cfg.db_host,
        port=cfg.db_port,
        user=cfg.db_user,
        password=cfg.db_password,
        database=cfg.db_name,
        charset=cfg.db_charset,
        cursorclass=DictCursor,
        autocommit=True,
        connect_timeout=1.5,
        read_timeout=3.5,
        write_timeout=2.5,
    )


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
        read_timeout=3.5,
        write_timeout=2.5,
    )


def _infer_stage_from_workplace(workplace: Workplace) -> tuple[str, Optional[str], str]:
    """
    Резервное определение (workshop_code, scope_filter, title) по имени и группе GR рабочего места,
    если IP ещё не назначен в CCALC.ZP_STAGE_CFG.
    """
    nlow = _clean_str(workplace.name).lower()
    gr = int(workplace.gr or 0)
    scope_by_gr = "RAMA" if gr in (1, 2) else ("STVORKA" if gr in (3, 4) else None)

    if any(t in nlow for t in ("штап", "shtap", "отк", "стекл", "glaze")):
        return "GLAZE", None, WORKSHOP_TITLES["GLAZE"]
    if any(t in nlow for t in ("фурн", "furn")):
        return "FURN", None, WORKSHOP_TITLES["FURN"]
    if any(t in nlow for t in ("погруз", "отгруз", "load")):
        return "LOAD", None, WORKSHOP_TITLES["LOAD"]
    if any(t in nlow for t in ("имп", "резин", "imp", "рез")):
        suffix = " (Рамы)" if scope_by_gr == "RAMA" else (" (Створки)" if scope_by_gr == "STVORKA" else "")
        return "IMP", scope_by_gr, f"{WORKSHOP_TITLES['IMP']}{suffix}"
    if any(t in nlow for t in ("рам", "створ", "пил", "свар", "зачист", "арм", "подгот", "prep")):
        suffix = " (Рамы)" if scope_by_gr == "RAMA" else (" (Створки)" if scope_by_gr == "STVORKA" else "")
        return "PREP", scope_by_gr, f"{WORKSHOP_TITLES['PREP']}{suffix}"

    if gr in (1, 2):
        return "PREP", "RAMA", f"{WORKSHOP_TITLES['PREP']} (Рамы)"
    if gr in (3, 4):
        return "PREP", "STVORKA", f"{WORKSHOP_TITLES['PREP']} (Створки)"
    return "GLAZE", None, WORKSHOP_TITLES["GLAZE"]


def _resolve_stage_from_cfg_rows(cfg_rows: list[dict], workplace: Workplace) -> tuple[str, Optional[str], str]:
    if not cfg_rows:
        return _infer_stage_from_workplace(workplace)

    ws_codes = [_clean_str(r.get("workshop_code")).upper() for r in cfg_rows if _clean_str(r.get("workshop_code"))]
    st_codes = [_clean_str(r.get("stage_code")).upper() for r in cfg_rows if _clean_str(r.get("stage_code"))]
    wcode = ws_codes[0] if ws_codes and ws_codes[0] in WORKS_BY_WORKSHOP else ""
    if not wcode:
        return _infer_stage_from_workplace(workplace)

    has_rama = any(sc.endswith("_RAMA") for sc in st_codes)
    has_stv = any(sc.endswith("_STVORKA") for sc in st_codes)
    if has_rama and not has_stv:
        scope = "RAMA"
        suffix = " (Рамы)"
    elif has_stv and not has_rama:
        scope = "STVORKA"
        suffix = " (Створки)"
    elif wcode == "PREP" and int(workplace.ip or 0) == 201:
        scope = "RAMA"
        suffix = " (Рамы)"
    elif wcode == "PREP" and int(workplace.ip or 0) == 203:
        scope = "STVORKA"
        suffix = " (Створки)"
    else:
        scope = None
        suffix = ""

    base_title = WORKSHOP_TITLES.get(wcode, wcode)
    return wcode, scope, f"{base_title}{suffix}"


def _work_defs_for_stage(workshop_code: str, scope_filter: Optional[str]) -> list[tuple[str, str, str]]:
    defs = WORKS_BY_WORKSHOP.get(workshop_code, WORKS_BY_WORKSHOP["GLAZE"])
    out = []
    for col_key, title, fmt, item_scope in defs:
        if scope_filter == "RAMA" and item_scope == "STVORKA":
            continue
        if scope_filter == "STVORKA" and item_scope == "RAMA":
            continue
        out.append((col_key, title, fmt))
    return out


class WorksService:
    """Читает сменные и месячные объёмы работ по рабочему месту из workshop.DETAL_TIME + CCALC.ZP_IZDEL."""

    def __init__(self, cfg):
        self.cfg = cfg

    def _fetch_month_scans(self, ip: int, today: date) -> list[dict]:
        month_start = today.replace(day=1).strftime("%Y-%m-%d 00:00:00")
        conn = None
        try:
            conn = _connect_workshop(self.cfg)
            with conn.cursor() as cur:
                try:
                    cur.execute(
                        "SELECT dt.DETAL, dt.TIME_START_D, dt.BCI, dt.GRI, "
                        "       cc.ZAKNUM, cc.KONID, cc.RAMAID, cc.OBJID, cc.NUMIZDELIE "
                        "FROM DETAL_TIME dt "
                        "LEFT JOIN CCALC cc ON dt.DETAL = cc.DETAL "
                        "WHERE dt.IP = %s AND dt.TIME_START_D >= %s",
                        (ip, month_start),
                    )
                    return list(cur.fetchall())
                except Exception:
                    cur.execute(
                        "SELECT dt.DETAL, dt.TIME_START_D, dt.BCI, dt.GRI, "
                        "       cc.ZAKNUM, cc.KONID "
                        "FROM DETAL_TIME dt "
                        "LEFT JOIN CCALC cc ON dt.DETAL = cc.DETAL "
                        "WHERE dt.IP = %s AND dt.TIME_START_D >= %s",
                        (ip, month_start),
                    )
                    return list(cur.fetchall())
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

    def _fetch_ccalc_stage_and_izdels(
        self, workplace: Workplace, zaknums: list[str]
    ) -> tuple[tuple[str, Optional[str], str], list[dict], bool]:
        """Возвращает ((workshop_code, scope, title), zp_izdel_rows, ccalc_ok)."""
        src_db = self.cfg.ccalc_name.replace("`", "")
        conn = None
        try:
            conn = _connect_ccalc(self.cfg)
            with conn.cursor() as cur:
                cfg_rows = []
                try:
                    cur.execute(f"SHOW TABLES FROM `{src_db}` LIKE 'ZP_STAGE_CFG'")
                    if cur.fetchone():
                        cur.execute(
                            f"SELECT stage_code, workshop_code, title "
                            f"FROM `{src_db}`.`ZP_STAGE_CFG` WHERE workplace_ip = %s",
                            (workplace.ip,),
                        )
                        cfg_rows = list(cur.fetchall())
                except Exception:
                    cfg_rows = []

                stage_info = _resolve_stage_from_cfg_rows(cfg_rows, workplace)

                izdel_rows = []
                if zaknums:
                    cur.execute(f"SHOW TABLES FROM `{src_db}` LIKE 'ZP_IZDEL'")
                    if cur.fetchone():
                        for i in range(0, len(zaknums), 250):
                            batch = zaknums[i:i + 250]
                            ph = ", ".join(["%s"] * len(batch))
                            cur.execute(
                                f"SELECT {ZP_IZDEL_SELECT_COLS} "
                                f"FROM `{src_db}`.`ZP_IZDEL` WHERE ZAKNUM IN ({ph})",
                                tuple(batch),
                            )
                            izdel_rows.extend(cur.fetchall())
                return stage_info, izdel_rows, True
        except Exception:
            return _infer_stage_from_workplace(workplace), [], False
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

    def get_works_summary(
        self,
        workplace: Workplace,
        current_detal: Optional[Detal] = None,
        today: Optional[date] = None,
    ) -> WorksSummary:
        if today is None:
            today = date.today()

        scans = self._fetch_month_scans(workplace.ip, today)

        zak_set = {_clean_str(s.get("ZAKNUM")) for s in scans if _clean_str(s.get("ZAKNUM"))}
        if current_detal is not None and _clean_str(current_detal.zaknum):
            zak_set.add(_clean_str(current_detal.zaknum))

        (wcode, scope_filter, stage_title), izdel_rows, ccalc_ok = self._fetch_ccalc_stage_and_izdels(
            workplace, sorted(zak_set)
        )
        work_defs = _work_defs_for_stage(wcode, scope_filter)
        is_unit_stage = wcode in UNIT_LEVEL_WORKSHOPS

        rows_by_id: dict[int, dict] = {}
        bc_to_row: dict[str, dict] = {}
        fallback_unit_by_kid: dict[tuple, dict] = {}
        fallback_unit_by_knum: dict[tuple, dict] = {}
        fallback_item_by_kid: dict[tuple, dict] = {}
        fallback_item_by_knum: dict[tuple, dict] = {}
        stvs_by_unit_knum: dict[tuple, list[dict]] = {}
        stvs_by_unit_kid: dict[tuple, list[dict]] = {}

        for r in izdel_rows:
            rid_pk = _to_int(r.get("id"))
            if rid_pk <= 0:
                continue
            rows_by_id[rid_pk] = r

            zk = _clean_str(r.get("ZAKNUM"))
            kid = _to_int(r.get("KONID"))
            knum = _to_int(r.get("KONNUM"))
            izd = _to_int(r.get("NUMIZDELIE"), 1)
            rama = _to_int(r.get("RAMAID"))
            obj = _to_int(r.get("OBJID"))
            itype = _clean_str(r.get("ITEM_TYPE")).upper()
            is_anc = bool(_to_int(r.get("IS_UNIT_ANCHOR")))

            if itype == "STVORKA" and zk:
                if knum > 0:
                    stvs_by_unit_knum.setdefault((zk, knum, izd, rama), []).append(r)
                if kid > 0:
                    stvs_by_unit_kid.setdefault((zk, kid, izd, rama), []).append(r)

            if is_unit_stage:
                if not is_anc:
                    continue
                bcs = _parse_json_barcodes(r.get("UNIT_DETALS_JSON")) or _parse_json_barcodes(r.get("DETALS_JSON"))
                for bc in bcs:
                    bc_to_row[bc] = r
                if zk:
                    if kid > 0:
                        fallback_unit_by_kid[(zk, kid, izd, rama)] = r
                    if knum > 0:
                        fallback_unit_by_knum[(zk, knum, izd, rama)] = r
            else:
                bcs = _parse_json_barcodes(r.get("DETALS_JSON"))
                for bc in bcs:
                    bc_to_row[bc] = r
                if zk:
                    if kid > 0:
                        fallback_item_by_kid[(zk, kid, izd, rama, obj if itype == "STVORKA" else 0, itype)] = r
                    if knum > 0:
                        fallback_item_by_knum[(zk, knum, izd, rama, obj if itype == "STVORKA" else 0, itype)] = r

        def _match_scan(detal_code, zaknum, konid, numizd, ramaid, objid, gri) -> Optional[dict]:
            bc_n = _norm_bc(detal_code)
            if bc_n and bc_n in bc_to_row:
                return bc_to_row[bc_n]
            zk = _clean_str(zaknum)
            if not zk:
                return None
            kid = _to_int(konid)
            izd = _to_int(numizd, 1)
            rama = _to_int(ramaid)
            if is_unit_stage:
                return (
                    fallback_unit_by_kid.get((zk, kid, izd, rama))
                    or fallback_unit_by_knum.get((zk, kid, izd, rama))
                )
            itype = "STVORKA" if _clean_str(gri).lower() == "s" else "RAMA"
            obj = _to_int(objid) if itype == "STVORKA" else 0
            return (
                fallback_item_by_kid.get((zk, kid, izd, rama, obj, itype))
                or fallback_item_by_knum.get((zk, kid, izd, rama, obj, itype))
            )

        cur_row: Optional[dict] = None
        if current_detal is not None:
            cur_row = _match_scan(
                current_detal.code,
                current_detal.zaknum,
                current_detal.konid,
                current_detal.numizdelie,
                current_detal.ramaid,
                current_detal.objid,
                current_detal.gri,
            )

        day_ids: set[int] = set()
        month_ids: set[int] = set()
        day_unmatched_keys: set[tuple] = set()
        month_unmatched_keys: set[tuple] = set()

        for sc in scans:
            ts = sc.get("TIME_START_D")
            if isinstance(ts, datetime):
                sc_date = ts.date()
            elif isinstance(ts, date):
                sc_date = ts
            else:
                sc_date = None

            is_today = (sc_date == today)
            matched = _match_scan(
                sc.get("DETAL"),
                sc.get("ZAKNUM"),
                sc.get("KONID"),
                sc.get("NUMIZDELIE"),
                sc.get("RAMAID"),
                sc.get("OBJID"),
                sc.get("GRI"),
            )
            if matched is not None:
                pk = _to_int(matched.get("id"))
                month_ids.add(pk)
                if is_today:
                    day_ids.add(pk)
            else:
                bci = _clean_str(sc.get("BCI")) or _norm_bc(sc.get("DETAL"))
                gri_k = "" if is_unit_stage else _clean_str(sc.get("GRI")).lower()
                if bci:
                    month_unmatched_keys.add((bci, gri_k))
                    if is_today:
                        day_unmatched_keys.add((bci, gri_k))

        # На рабочем месте 201 (PREP_RAMA) пиление створочных импостов также учитывается на раме
        include_sash_imposts_on_rama = (wcode == "PREP" and scope_filter == "RAMA")

        def _is_colored(row: dict) -> bool:
            return bool(_to_int(row.get("IS_COLORED"), 0))

        def _sibling_sashes(row: dict) -> list[dict]:
            if _clean_str(row.get("ITEM_TYPE")).upper() != "RAMA":
                return []
            zk_u = _clean_str(row.get("ZAKNUM"))
            kn_u = _to_int(row.get("KONNUM"))
            ki_u = _to_int(row.get("KONID"))
            iz_u = _to_int(row.get("NUMIZDELIE"), 1)
            rm_u = _to_int(row.get("RAMAID"))
            res = stvs_by_unit_knum.get((zk_u, kn_u, iz_u, rm_u)) if kn_u > 0 else None
            if not res and ki_u > 0:
                res = stvs_by_unit_kid.get((zk_u, ki_u, iz_u, rm_u))
            return res or []

        def _metric_val_for_row(row: dict, col_key: str) -> float:
            if col_key == "SAW_RAMA_W":
                return 0.0 if _is_colored(row) else _to_float(row.get("SAW_RAMA_CNT"), 0.0)
            if col_key == "SAW_RAMA_C":
                return _to_float(row.get("SAW_RAMA_CNT"), 0.0) if _is_colored(row) else 0.0
            if col_key == "SAW_STV_W":
                return 0.0 if _is_colored(row) else _to_float(row.get("SAW_STV_CNT"), 0.0)
            if col_key == "SAW_STV_C":
                return _to_float(row.get("SAW_STV_CNT"), 0.0) if _is_colored(row) else 0.0
            if col_key in ("SAW_IMP_W", "SAW_IMP_C"):
                want_col = (col_key == "SAW_IMP_C")
                val = _to_float(row.get("SAW_IMP_CNT"), 0.0) if (_is_colored(row) == want_col) else 0.0
                if include_sash_imposts_on_rama:
                    for sib in _sibling_sashes(row):
                        if _is_colored(sib) == want_col:
                            val += _to_float(sib.get("SAW_IMP_CNT"), 0.0)
                return val
            return _to_float(row.get(col_key), 0.0)

        def _sum_metric_over_ids(id_set: set[int], col_key: str) -> float:
            if col_key in ("SAW_IMP_W", "SAW_IMP_C") and include_sash_imposts_on_rama:
                want_col = (col_key == "SAW_IMP_C")
                seen_pks: set[int] = set()
                total = 0.0
                for pk in id_set:
                    r_main = rows_by_id[pk]
                    if pk not in seen_pks:
                        seen_pks.add(pk)
                        if _is_colored(r_main) == want_col:
                            total += _to_float(r_main.get("SAW_IMP_CNT"), 0.0)
                    for sib in _sibling_sashes(r_main):
                        spk = _to_int(sib.get("id"))
                        if spk > 0 and spk not in seen_pks:
                            seen_pks.add(spk)
                            if _is_colored(sib) == want_col:
                                total += _to_float(sib.get("SAW_IMP_CNT"), 0.0)
                return total
            return sum(_metric_val_for_row(rows_by_id[pk], col_key) for pk in id_set)

        out_rows: list[WorkStatRow] = []
        for col_key, title, fmt in work_defs:
            if col_key == "__COUNT__":
                cur_v = 1.0 if current_detal is not None else None
                day_v = float(len(day_ids) + len(day_unmatched_keys))
                mon_v = float(len(month_ids) + len(month_unmatched_keys))
            else:
                cur_v = _metric_val_for_row(cur_row, col_key) if cur_row is not None else None
                day_v = _sum_metric_over_ids(day_ids, col_key)
                mon_v = _sum_metric_over_ids(month_ids, col_key)
            out_rows.append(
                WorkStatRow(
                    code=col_key,
                    name=title,
                    fmt=fmt,
                    current_val=cur_v,
                    day_val=day_v,
                    month_val=mon_v,
                )
            )

        note = ""
        if not ccalc_ok:
            note = "нет связи с CCALC"
        elif current_detal is not None and cur_row is None:
            note = "нет расчёта в ZP_IZDEL"

        return WorksSummary(
            workshop_code=wcode,
            stage_title=stage_title,
            rows=tuple(out_rows),
            current_matched=(cur_row is not None),
            note=note,
        )
