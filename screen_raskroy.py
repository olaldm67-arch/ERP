# -*- coding: utf-8 -*-
"""
Модуль 3: screen_raskroy.py (v6.1 — исключены шпросы/раскладки из раскроя ПВХ)
Экран «Раскрой» (RaskroyFrame):
  - Автоматический сбор профилей из CCALC.BASE7 в CCALC.PROFILE_PARAMS.
  - Оптимизирована работа с MySQL:
      * Убрана лавина повторных подключений в register_profile_mapping (save_db=False).
      * Коррелированный подзапрос к BASE4 заменен на быструю выборку по индексированному ZAKNUM.
      * Проверка статуса, чтение PROFILE_PARAMS, BASE7 и BASE4 выполняются через одно подключение.
      * Кэшируются DDL-проверки таблиц в рамках сеанса.
  - По умолчанию параллельный раскрой включается только для белого профиля (Цвет = "# белый").
  - В окне просмотра высота отрисовки хлыстов уменьшена на 30% (35 px).
"""

import os
import re
import json
try:
    from sync_bus import bump_sync_state, acquire_named_lock, release_named_lock
except Exception:
    bump_sync_state = None
    acquire_named_lock = None
    release_named_lock = None
import tkinter as tk
from tkinter import ttk, messagebox

from config_db import (
    SRC_DB,
    DEFAULT_BAR_LENGTH,
    DEFAULT_TRIM_LOSS,
    DEFAULT_SAW_KERF,
    connect_db,
    parse_angle_2digits,
    clean_str
)
from cutting_engine import (
    is_shpros_profile,
    CUTTING_METHODS,
    enrich_parts_with_works,
    get_scrap_threshold,
    run_cutting_with_mode
)
from cnc_engine import (
    TEMPLATE_PROFILES,
    TEMP_PROFILE_TABLE,
    BR_TO_PROFILE,
    load_temp_profile_table,
    save_temp_profile_table,
    register_profile_mapping,
    suggest_template_for_article
)

PROFILE_SETTINGS_FILE = "profile_settings.json"

_PROFILE_PARAMS_ENSURED = False
_RASKROI_TABLE_ENSURED = False


# ================== ТАБЛИЦА MYSQL CCALC.PROFILE_PARAMS И АВТОСБОР ИЗ BASE7 ==================
def ensure_profile_params_table(cur, force=False):
    """Создает таблицу CCALC.PROFILE_PARAMS в MySQL для хранения настроек профилей, если её еще нет."""
    global _PROFILE_PARAMS_ENSURED
    if _PROFILE_PARAMS_ENSURED and not force:
        return

    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`PROFILE_PARAMS` (
            `MATART` VARCHAR(100) NOT NULL PRIMARY KEY,
            `MATNAME` VARCHAR(255) DEFAULT '',
            `PROFILTYPE` INT DEFAULT 1,
            `KERF_MM` DOUBLE DEFAULT 5.0,
            `TRIM_MM` DOUBLE DEFAULT 40.0,
            `BAR_LENGTH_MM` DOUBLE DEFAULT 6000.0,
            `WASTE_MM` DOUBLE DEFAULT 0.0,
            `ILLIQUID_MM` DOUBLE DEFAULT 200.0,
            `REF_PROFILE_CODE` VARCHAR(32) DEFAULT '',
            `REF_PROFILE_DISPLAY` VARCHAR(255) DEFAULT '',
            `UPDATED_AT` TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
    """)
    cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`PROFILE_PARAMS` LIKE 'PROFILTYPE'")
    if not cur.fetchone():
        try:
            cur.execute(
                f"ALTER TABLE `{SRC_DB}`.`PROFILE_PARAMS` ADD COLUMN `PROFILTYPE` INT DEFAULT 1 AFTER `MATNAME`"
            )
        except Exception:
            pass

    _PROFILE_PARAMS_ENSURED = True


def get_default_profile_cfg(matart, matname="", ptype=1):
    """Формирует настройки по умолчанию для нового артикула профиля."""
    art_str = str(matart or "").strip()
    name_str = str(matname or "").strip()
    try:
        pt_int = int(ptype or 1)
    except (ValueError, TypeError):
        pt_int = 1

    is_r_series = art_str.upper().startswith("R-") or "*R" in name_str.upper()
    default_bar_len = 6500 if is_r_series else int(DEFAULT_BAR_LENGTH)

    if is_r_series:
        default_illiquid = 0
        default_waste = 0
    elif pt_int in (1, 2):
        default_illiquid = 200
        default_waste = 150
    else:
        is_special = any(w in name_str.lower() for w in ("порог", "штульп", "добор"))
        default_illiquid = 800 if is_special else 0
        default_waste = 30 if is_special else 0

    ref_code = (
        TEMP_PROFILE_TABLE.get(art_str, {}).get("template_code")
        or BR_TO_PROFILE.get(art_str)
        or suggest_template_for_article(art_str, name_str, pt_int)
    )
    tpl_info = TEMPLATE_PROFILES.get(ref_code, {})
    ref_display = f"{ref_code} | {tpl_info.get('name', '')}" if tpl_info else ref_code

    return {
        "artikul": art_str,
        "name": name_str,
        "ptype": pt_int,
        "kerf": DEFAULT_SAW_KERF,
        "trim": DEFAULT_TRIM_LOSS,
        "bar_length": default_bar_len,
        "waste": default_waste,
        "illiquid": default_illiquid,
        "ref_profile": ref_display,
    }


def sync_all_base7_profiles_to_params(cur):
    """
    Собирает все уникальные профили из CCALC.BASE7
    и добавляет отсутствующие артикулы в таблицу CCALC.PROFILE_PARAMS.
    """
    ensure_profile_params_table(cur)

    cur.execute(f"SELECT `MATART`, `MATNAME` FROM `{SRC_DB}`.`PROFILE_PARAMS`")
    existing_map = {clean_str(r.get("MATART")): clean_str(r.get("MATNAME")) for r in cur.fetchall()}

    cur.execute(f"""
        SELECT
            TRIM(`MATART`) AS matart,
            MAX(TRIM(`MATNAME`)) AS matname,
            MIN(CAST(`PROFILTYPE` AS UNSIGNED)) AS ptype
        FROM `{SRC_DB}`.`BASE7`
        WHERE `PROFILTYPE` IN (1, 2, 3)
          AND `MATART` IS NOT NULL
          AND TRIM(`MATART`) != ''
        GROUP BY TRIM(`MATART`)
        ORDER BY ptype, matart
    """)
    b7_profiles = cur.fetchall()

    insert_sql = f"""
        INSERT IGNORE INTO `{SRC_DB}`.`PROFILE_PARAMS` (
            `MATART`, `MATNAME`, `PROFILTYPE`, `KERF_MM`, `TRIM_MM`,
            `BAR_LENGTH_MM`, `WASTE_MM`, `ILLIQUID_MM`,
            `REF_PROFILE_CODE`, `REF_PROFILE_DISPLAY`
        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
    """

    new_rows = []
    update_name_rows = []

    for row in b7_profiles:
        art = clean_str(row.get("matart"))
        if not art:
            continue
        name = clean_str(row.get("matname"))
        ptype = int(row.get("ptype") or 1)

        if art not in existing_map:
            cfg = get_default_profile_cfg(art, name, ptype)
            ref_disp = cfg["ref_profile"]
            ref_code = ref_disp.split("|")[0].strip()
            new_rows.append((
                art,
                name,
                ptype,
                float(cfg["kerf"]),
                float(cfg["trim"]),
                float(cfg["bar_length"]),
                float(cfg["waste"]),
                float(cfg["illiquid"]),
                ref_code,
                ref_disp
            ))
        elif not existing_map[art] and name:
            update_name_rows.append((name, ptype, art))

    if new_rows:
        cur.executemany(insert_sql, new_rows)

    if update_name_rows:
        cur.executemany(
            f"UPDATE `{SRC_DB}`.`PROFILE_PARAMS` SET `MATNAME` = %s, `PROFILTYPE` = %s WHERE `MATART` = %s",
            update_name_rows
        )


def _fmt_num(val, default_val=0):
    try:
        f = float(val)
        return int(f) if f.is_integer() else round(f, 1)
    except (ValueError, TypeError):
        return default_val


def load_profile_settings(auto_sync_base7=True, conn=None):
    """
    Загружает настройки профилей из MySQL `CCALC`.`PROFILE_PARAMS`.
    Использует переданное подключение `conn`, не создает лишних обратных записей в БД.
    """
    load_temp_profile_table(load_db=False)
    settings = {}

    if os.path.isfile(PROFILE_SETTINGS_FILE):
        try:
            with open(PROFILE_SETTINGS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    settings.update(data)
        except Exception:
            pass

    own_conn = conn is None
    try:
        if own_conn:
            conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True) as cur:
            ensure_profile_params_table(cur)

            if auto_sync_base7:
                cur.execute(f"SELECT COUNT(*) AS cnt FROM `{SRC_DB}`.`PROFILE_PARAMS`")
                cnt_row = cur.fetchone()
                if (not cnt_row or int(cnt_row.get("cnt") or 0) == 0) and settings:
                    save_profile_settings(settings)

                sync_all_base7_profiles_to_params(cur)
                conn.commit()

            cur.execute(f"SELECT * FROM `{SRC_DB}`.`PROFILE_PARAMS` ORDER BY `MATART`")
            db_rows = cur.fetchall()

            for r in db_rows:
                art = clean_str(r.get("MATART"))
                if not art:
                    continue
                ref_code = clean_str(r.get("REF_PROFILE_CODE"))
                ref_disp = clean_str(r.get("REF_PROFILE_DISPLAY"))
                if not ref_disp and ref_code:
                    tpl = TEMPLATE_PROFILES.get(ref_code, {})
                    ref_disp = f"{ref_code} | {tpl.get('name', '')}" if tpl else ref_code

                matname_clean = clean_str(r.get("MATNAME"))
                settings[art] = {
                    "artikul": art,
                    "name": matname_clean,
                    "ptype": int(r.get("PROFILTYPE") or 1),
                    "kerf": _fmt_num(r.get("KERF_MM"), DEFAULT_SAW_KERF),
                    "trim": _fmt_num(r.get("TRIM_MM"), DEFAULT_TRIM_LOSS),
                    "bar_length": _fmt_num(r.get("BAR_LENGTH_MM"), int(DEFAULT_BAR_LENGTH)),
                    "waste": _fmt_num(r.get("WASTE_MM"), 0),
                    "illiquid": _fmt_num(r.get("ILLIQUID_MM"), 200),
                    "ref_profile": ref_disp,
                }
                if ref_code and ref_code in TEMPLATE_PROFILES:
                    # Только обновляем память (данные только что прочитаны из БД)
                    register_profile_mapping(
                        art, ref_code, desc=matname_clean, save_disk=False, save_db=False
                    )

        if own_conn and conn:
            conn.close()
    except Exception:
        if own_conn and conn:
            try:
                conn.close()
            except Exception:
                pass

    return settings


def save_profile_settings(settings_dict, deleted_arts=None):
    """
    Сохраняет настройки профилей в MySQL `CCALC`.`PROFILE_PARAMS` одним пакетным запросом,
    синхронизирует кэш JSON и таблицу ЧПУ в памяти без повторных запросов к БД.
    """
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor() as cur:
            ensure_profile_params_table(cur)

            if deleted_arts:
                ph = ", ".join(["%s"] * len(deleted_arts))
                cur.execute(
                    f"DELETE FROM `{SRC_DB}`.`PROFILE_PARAMS` WHERE `MATART` IN ({ph})",
                    tuple(deleted_arts)
                )

            upsert_sql = f"""
                INSERT INTO `{SRC_DB}`.`PROFILE_PARAMS` (
                    `MATART`, `MATNAME`, `PROFILTYPE`, `KERF_MM`, `TRIM_MM`,
                    `BAR_LENGTH_MM`, `WASTE_MM`, `ILLIQUID_MM`,
                    `REF_PROFILE_CODE`, `REF_PROFILE_DISPLAY`
                ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                ON DUPLICATE KEY UPDATE
                    `MATNAME` = VALUES(`MATNAME`),
                    `PROFILTYPE` = VALUES(`PROFILTYPE`),
                    `KERF_MM` = VALUES(`KERF_MM`),
                    `TRIM_MM` = VALUES(`TRIM_MM`),
                    `BAR_LENGTH_MM` = VALUES(`BAR_LENGTH_MM`),
                    `WASTE_MM` = VALUES(`WASTE_MM`),
                    `ILLIQUID_MM` = VALUES(`ILLIQUID_MM`),
                    `REF_PROFILE_CODE` = VALUES(`REF_PROFILE_CODE`),
                    `REF_PROFILE_DISPLAY` = VALUES(`REF_PROFILE_DISPLAY`)
            """
            rows_to_upsert = []
            for art, cfg in settings_dict.items():
                art_clean = str(art).strip()
                if not art_clean:
                    continue
                ref_disp = str(cfg.get("ref_profile") or "").strip()
                ref_code = ref_disp.split("|")[0].strip()
                rows_to_upsert.append((
                    art_clean,
                    str(cfg.get("name") or "").strip(),
                    int(cfg.get("ptype") or 1),
                    float(cfg.get("kerf") or DEFAULT_SAW_KERF),
                    float(cfg.get("trim") or DEFAULT_TRIM_LOSS),
                    float(cfg.get("bar_length") or DEFAULT_BAR_LENGTH),
                    float(cfg.get("waste") or 0.0),
                    float(cfg.get("illiquid") or 0.0),
                    ref_code,
                    ref_disp
                ))
            if rows_to_upsert:
                cur.executemany(upsert_sql, rows_to_upsert)

            conn.commit()
        conn.close()
    except Exception as e:
        messagebox.showwarning(
            "Предупреждение БД",
            f"Не удалось записать параметры профилей в таблицу {SRC_DB}.PROFILE_PARAMS:\n{e}\n"
            f"Настройки сохранены в локальный кэш."
        )

    try:
        with open(PROFILE_SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(settings_dict, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    for art, cfg in settings_dict.items():
        ref_code = str(cfg.get("ref_profile") or "").split("|")[0].strip()
        if ref_code and ref_code in TEMPLATE_PROFILES:
            # В БД уже записано выше через executemany -> save_db=False
            register_profile_mapping(
                art, ref_code, desc=cfg.get("name", ""), save_disk=False, save_db=False
            )
    save_temp_profile_table()


def ensure_raskroi_table(cur, force=False):
    global _RASKROI_TABLE_ENSURED
    if _RASKROI_TABLE_ENSURED and not force:
        return

    cur.execute(f"""
        CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`RASKROI` (
            `id` INT AUTO_INCREMENT PRIMARY KEY,
            `RASKROI_NUM` INT NOT NULL,
            `CREATED_AT` DATETIME DEFAULT CURRENT_TIMESTAMP,
            `METHOD_ID` INT DEFAULT 1,
            `METHOD_NAME` VARCHAR(100) DEFAULT NULL,
            `ZAKNUM` VARCHAR(100) DEFAULT NULL,
            `KONNUM` INT DEFAULT NULL,
            `KONID` INT DEFAULT NULL,
            `PROFILTYPE` INT DEFAULT NULL,
            `MATART` VARCHAR(100) DEFAULT NULL,
            `MATNAME` VARCHAR(255) DEFAULT NULL,
            `MATCOLOR` VARCHAR(100) DEFAULT NULL,
            `PAIRED_MODE` TINYINT(1) DEFAULT 0,
            `BAR_INDEX` INT DEFAULT NULL,
            `BAR_MULTIPLIER` INT DEFAULT 1,
            `BAR_LENGTH` DOUBLE DEFAULT 6000,
            `REM_MM` DOUBLE DEFAULT 0,
            `IS_SCRAP` TINYINT(1) DEFAULT 0,
            `SAW_WASTE_MM` DOUBLE DEFAULT 0,
            `CODE_DETAL` VARCHAR(100) DEFAULT NULL,
            `PART_LENGTH` DOUBLE DEFAULT 0,
            `ANGLE_L` INT DEFAULT 45,
            `ANGLE_R` INT DEFAULT 45,
            `ELEMID` INT DEFAULT NULL,
            `OBJID` INT DEFAULT NULL,
            `RAMAID` INT DEFAULT NULL,
            `BARCODE` VARCHAR(100) DEFAULT NULL,
            `WORKS_JSON` TEXT DEFAULT NULL,
            INDEX `idx_raskroi_num` (`RASKROI_NUM`),
            INDEX `idx_raskroi_zaknum` (`ZAKNUM`)
        ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
    """)
    _RASKROI_TABLE_ENSURED = True


# ================== ОКНО «ПАРАМЕТРЫ» (ТАБЛИЦА НАСТРОЕК ПРОФИЛЕЙ В MYSQL) ==================
class ProfileParamsDialog(tk.Toplevel):
    COLUMNS = [
        ("artikul",     "Артикул",                                         130, tk.W),
        ("name",        "Наименование",                                    240, tk.W),
        ("kerf",        "Пропил",                                           75, tk.CENTER),
        ("trim",        "Торцевание",                                       90, tk.CENTER),
        ("bar_length",  "Длина хлыста",                                    105, tk.CENTER),
        ("waste",       "Мусор",                                            75, tk.CENTER),
        ("illiquid",    "Неликвид",                                         85, tk.CENTER),
        ("ref_profile", "Соответствие эталонному профилю (временный)",     290, tk.W),
    ]

    def __init__(self, parent, profile_settings, catalog_items, on_save_callback):
        super().__init__(parent)
        self.title(f"Параметры — Настройки профилей раскроя (БД {SRC_DB}.PROFILE_PARAMS)")
        self.geometry("1160x560")
        self.minsize(980, 420)
        self.transient(parent)
        self.grab_set()

        fresh_db_settings = load_profile_settings(auto_sync_base7=False)
        self.profile_settings = {k: dict(v) for k, v in (fresh_db_settings or profile_settings).items()}
        self.deleted_arts = set()
        self.catalog_items = list(catalog_items)
        self.on_save_callback = on_save_callback
        self._inline_widget = None

        self.template_choices = [
            f"{code} | {info['name']}"
            for code, info in TEMPLATE_PROFILES.items()
        ]

        for it in self.catalog_items:
            art = it["matart"]
            if art not in self.profile_settings:
                self.profile_settings[art] = get_default_profile_cfg(art, it["matname"], it["ptype"])
            elif not self.profile_settings[art].get("name") and it.get("matname"):
                self.profile_settings[art]["name"] = it["matname"]

        for art, tinfo in TEMP_PROFILE_TABLE.items():
            if art not in self.profile_settings:
                self.profile_settings[art] = get_default_profile_cfg(art, tinfo.get("desc", ""), 1)

        self._build_ui()
        self._populate_tree()

    def _build_ui(self):
        top_bar = ttk.Frame(self, padding=(10, 8))
        top_bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(top_bar, text="Поиск профиля:").pack(side=tk.LEFT)
        self.var_search = tk.StringVar()
        self.var_search.trace_add("write", lambda *args: self._populate_tree())
        ttk.Entry(top_bar, textvariable=self.var_search, width=24).pack(side=tk.LEFT, padx=(6, 12))

        ttk.Button(top_bar, text="➕ Добавить профиль", command=self.add_new_profile_row).pack(side=tk.LEFT, padx=4)
        ttk.Button(top_bar, text="🗑 Удалить выбранный", command=self.delete_selected_row).pack(side=tk.LEFT, padx=4)
        ttk.Button(top_bar, text="🔄 Синхронизировать с BASE7", command=self.reload_from_db).pack(side=tk.LEFT, padx=4)

        ttk.Label(
            top_bar,
            text="💡 Двойной клик по любой ячейке открывает редактирование значения",
            foreground="#475569",
            font=("Segoe UI", 9, "italic")
        ).pack(side=tk.RIGHT, padx=6)

        table_frame = ttk.Frame(self, padding=(10, 4))
        table_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        col_ids = [c[0] for c in self.COLUMNS]
        self.tree = ttk.Treeview(table_frame, columns=col_ids, show="headings", selectmode="browse")

        for c_id, c_title, c_w, c_anchor in self.COLUMNS:
            self.tree.heading(c_id, text=c_title)
            self.tree.column(c_id, width=c_w, anchor=c_anchor)

        sb_y = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        sb_x = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)

        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.bind("<Double-1>", self.on_double_click_cell)

        bottom_bar = ttk.Frame(self, padding=(10, 8))
        bottom_bar.pack(side=tk.BOTTOM, fill=tk.X)

        self.lbl_db_info = ttk.Label(
            bottom_bar,
            text=f"Хранилище: MySQL {SRC_DB}.PROFILE_PARAMS (профилей: {len(self.profile_settings)})",
            foreground="#334155",
            font=("Segoe UI", 9, "bold")
        )
        self.lbl_db_info.pack(side=tk.LEFT)

        ttk.Button(bottom_bar, text="Отмена", width=12, command=self.destroy).pack(side=tk.RIGHT, padx=4)
        tk.Button(
            bottom_bar,
            text="💾 Сохранить в БД",
            bg="#16a34a", fg="#ffffff",
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT, padx=14, pady=5,
            command=self.save_and_close
        ).pack(side=tk.RIGHT, padx=6)

    def reload_from_db(self):
        self.profile_settings = load_profile_settings(auto_sync_base7=True)
        self.deleted_arts.clear()
        self._populate_tree()

    def _populate_tree(self):
        q = self.var_search.get().strip().lower()
        self.tree.delete(*self.tree.get_children())

        for art in sorted(self.profile_settings.keys()):
            cfg = self.profile_settings[art]
            name_str = str(cfg.get("name") or "")
            if q and q not in art.lower() and q not in name_str.lower():
                continue
            self.tree.insert(
                "", tk.END, iid=art,
                values=(
                    art,
                    name_str,
                    cfg.get("kerf", DEFAULT_SAW_KERF),
                    cfg.get("trim", DEFAULT_TRIM_LOSS),
                    cfg.get("bar_length", int(DEFAULT_BAR_LENGTH)),
                    cfg.get("waste", 0),
                    cfg.get("illiquid", 200),
                    cfg.get("ref_profile", self.template_choices[0]),
                )
            )
        if hasattr(self, "lbl_db_info"):
            self.lbl_db_info.configure(
                text=f"Хранилище: MySQL {SRC_DB}.PROFILE_PARAMS (профилей: {len(self.profile_settings)})"
            )

    def add_new_profile_row(self):
        new_art = f"NEW-{len(self.profile_settings) + 1:03d}"
        self.profile_settings[new_art] = get_default_profile_cfg(new_art, "Новый профиль", 1)
        self.deleted_arts.discard(new_art)
        self._populate_tree()
        if self.tree.exists(new_art):
            self.tree.selection_set(new_art)
            self.tree.see(new_art)

    def delete_selected_row(self):
        sel = self.tree.selection()
        if not sel:
            return
        art = sel[0]
        self.profile_settings.pop(art, None)
        self.deleted_arts.add(art)
        self._populate_tree()

    def on_double_click_cell(self, event):
        if self._inline_widget:
            self._inline_widget.destroy()
            self._inline_widget = None

        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        iid = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if not iid or not col:
            return

        col_idx = int(col.replace("#", "")) - 1
        if col_idx < 0 or col_idx >= len(self.COLUMNS):
            return
        col_key = self.COLUMNS[col_idx][0]

        bbox = self.tree.bbox(iid, col)
        if not bbox:
            return
        x, y, width, height = bbox
        vals = list(self.tree.item(iid, "values"))
        cur_val = str(vals[col_idx])

        if col_key == "ref_profile":
            cb = ttk.Combobox(self.tree, values=self.template_choices, state="readonly", font=("Segoe UI", 9))
            cb.place(x=x, y=y, width=max(width, 240), height=height)
            cb.set(cur_val if cur_val in self.template_choices else self.template_choices[0])
            cb.focus_set()
            self._inline_widget = cb

            def _commit_cb(_e=None):
                if not self._inline_widget:
                    return
                new_v = cb.get().strip()
                cb.destroy()
                self._inline_widget = None
                self.profile_settings[iid]["ref_profile"] = new_v
                vals[col_idx] = new_v
                if self.tree.exists(iid):
                    self.tree.item(iid, values=vals)

            cb.bind("<<ComboboxSelected>>", _commit_cb)
            cb.bind("<FocusOut>", _commit_cb)
            cb.bind("<Escape>", lambda _e: (cb.destroy(), setattr(self, "_inline_widget", None)))
        else:
            ent = ttk.Entry(self.tree, font=("Segoe UI", 9))
            ent.place(x=x, y=y, width=max(width, 70), height=height)
            ent.insert(0, cur_val)
            ent.select_range(0, tk.END)
            ent.focus_set()
            self._inline_widget = ent

            def _commit_ent(_e=None):
                if not self._inline_widget:
                    return
                raw_v = ent.get().strip()
                ent.destroy()
                self._inline_widget = None

                cfg = self.profile_settings.get(iid)
                if not cfg:
                    return

                if col_key == "artikul":
                    if raw_v and raw_v != iid:
                        self.profile_settings.pop(iid, None)
                        self.deleted_arts.add(iid)
                        self.deleted_arts.discard(raw_v)
                        cfg["artikul"] = raw_v
                        self.profile_settings[raw_v] = cfg
                        self._populate_tree()
                    return
                elif col_key == "name":
                    cfg["name"] = raw_v
                    vals[col_idx] = raw_v
                else:
                    try:
                        num_v = float(raw_v.replace(",", "."))
                        num_disp = int(num_v) if num_v.is_integer() else round(num_v, 1)
                    except ValueError:
                        num_disp = cfg.get(col_key, 0)
                    cfg[col_key] = num_disp
                    vals[col_idx] = num_disp

                if self.tree.exists(iid):
                    self.tree.item(iid, values=vals)

            ent.bind("<Return>", _commit_ent)
            ent.bind("<FocusOut>", _commit_ent)
            ent.bind("<Escape>", lambda _e: (ent.destroy(), setattr(self, "_inline_widget", None)))

    def save_and_close(self):
        if self._inline_widget:
            self._inline_widget.destroy()
            self._inline_widget = None
        save_profile_settings(self.profile_settings, deleted_arts=self.deleted_arts)
        if self.on_save_callback:
            self.on_save_callback(self.profile_settings)
        self.destroy()


# ================== ОКНО «ПРОСМОТР» (ГРАФИЧЕСКАЯ СХЕМА РАСКРОЯ) ==================
class RaskroyPreviewWindow(tk.Toplevel):
    TYPE_NAMES = {1: 'Рама (1)', 2: 'Створка (2)', 3: 'Импост (3)'}
    TYPE_COLORS = {1: '#2563eb', 2: '#059669', 3: '#d97706'}

    def __init__(self, parent, solution, method_title, zaknums, saved_raskroi_num=None):
        super().__init__(parent)
        state_title = f"Раскрой № {saved_raskroi_num}" if saved_raskroi_num else "Предварительный расчет"
        self.title(f"Просмотр раскроя — {state_title} | {method_title}")
        self.geometry("1380x780")
        self.minsize(1000, 560)
        self.transient(parent)

        self.solution = solution
        self.method_title = method_title
        self.zaknums = zaknums
        self.saved_raskroi_num = saved_raskroi_num

        self._build_ui()

    def _build_ui(self):
        top_bar = ttk.Frame(self, padding=(10, 6))
        top_bar.pack(side=tk.TOP, fill=tk.X)

        st = self.solution.get("stats", {})
        info_txt = (
            f"{self.method_title}   |   Заказов: {len(self.zaknums)}   |   "
            f"Целых палок: {st.get('total_bars', 0)} шт. ({st.get('total_len_bars', 0)/1000.0:.1f} м)   |   "
            f"Деталей: {st.get('total_parts', 0)} шт. ({st.get('total_len_parts', 0)/1000.0:.1f} м, КИМ {st.get('kim_pct', 0):.1f}%)   |   "
            f"Отход: {st.get('total_scrap_rem', 0):.0f} мм   |   "
            f"Деловые обрезки: {st.get('total_usable_rem', 0):.0f} мм"
        )
        ttk.Label(top_bar, text=info_txt, font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        ttk.Button(top_bar, text="Закрыть", command=self.destroy).pack(side=tk.RIGHT)

        canvas_container = ttk.Frame(self, padding=(8, 4))
        canvas_container.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(canvas_container, bg="#f8fafc", highlightthickness=1, highlightbackground="#cbd5e1")
        v_scroll = ttk.Scrollbar(canvas_container, orient=tk.VERTICAL, command=self.canvas.yview)
        h_scroll = ttk.Scrollbar(canvas_container, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        h_scroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.canvas.bind("<Configure>", lambda e: self.draw_cutting_chart())
        self.canvas.bind("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))

    def draw_cutting_chart(self):
        self.canvas.delete("all")
        if not self.solution or not self.solution.get("groups"):
            return

        cutting_groups = self.solution["groups"]
        c_width = max(self.canvas.winfo_width(), 960)
        left_margin = 185
        right_margin = 30
        usable_width = c_width - left_margin - right_margin

        y = 18
        bar_height = 35
        phys_bar_counter = 0

        dir_arrows = {
            'UP': '▲ВВЕРХ', 'DOWN': '▼ВНИЗ', 'LEFT': '◄ВЛЕВО', 'RIGHT': '►ВПРАВО',
            'DOWN+UP': '▲▼КРЕСТ', 'LEFT+RIGHT': '◄►КРЕСТ'
        }

        for group in cutting_groups:
            if not group.get("do_cut", True):
                continue
            ptype = group['ptype']
            matart = group['matart']
            matcolor = group['matcolor']
            matname = group['matname']
            is_paired_grp = group.get('paired_mode', False)
            bars = group['bars']
            if not bars:
                continue

            base_color = self.TYPE_COLORS.get(ptype, '#2563eb')
            type_label = self.TYPE_NAMES.get(ptype, f"Тип {ptype}")
            scrap_limit = bars[0].get('scrap_limit', get_scrap_threshold(ptype))

            grp_phys_bars = sum(b['bar_multiplier'] for b in bars)
            grp_parts_cnt = sum(b['physical_parts_count'] for b in bars)
            grp_scrap = sum(b['scrap_rem_mm'] for b in bars)
            grp_usable = sum(b['usable_rem_mm'] for b in bars)

            mode_badge = "🔗 ПАРАЛЛЕЛЬНЫЙ (×2 ПАЛКИ)" if is_paired_grp else "ОДИНАРНЫЙ (×1)"
            header_text = (
                f"■ [{type_label} | {mode_badge} | Порог отхода < {scrap_limit:.0f} мм]   "
                f"Артикул: {matart} ({matname})   Цвет: {matcolor or '—'}   |   "
                f"Палок: {grp_phys_bars} шт.   Деталей: {grp_parts_cnt} шт.   "
                f"Отход: {grp_scrap:.0f} мм   Обрезки: {grp_usable:.0f} мм"
            )
            header_bg = "#312e81" if is_paired_grp else "#1e293b"
            self.canvas.create_rectangle(12, y, c_width - 12, y + 28, fill=header_bg, outline="#0f172a", width=1)
            self.canvas.create_text(20, y + 14, text=header_text, anchor=tk.W, fill="#f8fafc", font=("Segoe UI", 9, "bold"))
            y += 36

            for bar in bars:
                mult = bar['bar_multiplier']
                bar_len = bar['bar_length']
                scale = usable_width / bar_len
                is_scrap = bar['is_scrap']
                rem_mm = bar['rem_mm']

                if mult == 2:
                    b_num1 = phys_bar_counter + 1
                    b_num2 = phys_bar_counter + 2
                    phys_bar_counter += 2
                    bar_title = f"🔗 ПАРА ПАЛОК #{b_num1}+#{b_num2}"
                    bar_sub = f"[2×{int(bar_len)}] Ост: 2×{rem_mm:.0f} мм"
                    title_color = "#4338ca"
                else:
                    phys_bar_counter += 1
                    bar_title = f"Хлыст #{phys_bar_counter} (1 палка)"
                    bar_sub = f"[L={int(bar_len)}] Ост: {rem_mm:.0f} мм"
                    title_color = "#0f172a"

                self.canvas.create_text(16, y + bar_height / 2 - 8, text=bar_title, anchor=tk.W, fill=title_color, font=("Segoe UI", 9, "bold"))
                rem_status_color = "#dc2626" if is_scrap else "#15803d"
                rem_status_tag = "ОТХОД" if is_scrap else "Деловой обрезок"
                self.canvas.create_text(16, y + bar_height / 2 + 8, text=f"{bar_sub} ({rem_status_tag})", anchor=tk.W, fill=rem_status_color, font=("Segoe UI", 8, "bold"))

                rem_bg_fill = "#fee2e2" if is_scrap else "#dcfce7"
                rem_outline = "#ef4444" if is_scrap else ("#6366f1" if mult == 2 else "#22c55e")

                x_cur = left_margin
                self.canvas.create_rectangle(left_margin, y, left_margin + usable_width, y + bar_height, fill=rem_bg_fill, outline=rem_outline, width=2 if mult == 2 else 1)
                if mult == 2:
                    self.canvas.create_line(left_margin, y + bar_height / 2, left_margin + usable_width, y + bar_height / 2, fill="#cbd5e1", dash=(4, 2))

                for part in bar['parts']:
                    plen = float(part.get('LENGTH') or 0.0)
                    pw = max(plen * scale, 22)
                    x1, x2 = x_cur, x_cur + pw
                    y1, y2 = y, y + bar_height

                    ang_l_int = part.get('_ang_l_int')
                    ang_r_int = part.get('_ang_r_int')
                    ang_l_str = part.get('_ang_l_str')
                    ang_r_str = part.get('_ang_r_str')
                    if ang_l_int is None or ang_r_int is None:
                        ang_l_int, ang_l_str = parse_angle_2digits(part.get('ANGLE_L'), ptype)
                        ang_r_int, ang_r_str = parse_angle_2digits(part.get('ANGLE_R'), ptype)

                    max_bevel = min(8.0, pw * 0.22)
                    bevel_l = 0.0 if abs(ang_l_int - 90) <= 1 else max_bevel
                    bevel_r = 0.0 if abs(ang_r_int - 90) <= 1 else max_bevel

                    poly_pts = [x1 + bevel_l, y1 + 1, x2 - bevel_r, y1 + 1, x2, y2 - 1, x1, y2 - 1]
                    self.canvas.create_polygon(poly_pts, fill=base_color, outline="#0f172a", width=1)

                    code_str = str(part.get('CODE_DETAL') or '').strip()
                    zak_short = str(part.get('ZAKNUM') or '').strip()[-5:]
                    cx = (x1 + x2) / 2.0

                    if pw >= 55:
                        prefix_2x = "2× " if part.get('_is_pair') else ""
                        self.canvas.create_text(cx, y1 + 11, text=f"{prefix_2x}{code_str} ({plen:.0f})", fill="#ffffff", font=("Segoe UI", 8, "bold"))
                        if pw >= 110:
                            self.canvas.create_text(cx, y1 + 23, text=f"#{zak_short}", fill="#e2e8f0", font=("Segoe UI", 7))
                    else:
                        self.canvas.create_text(cx, y1 + 11, text=f"{plen:.0f}", fill="#ffffff", font=("Segoe UI", 7, "bold"))

                    if pw >= 36:
                        self.canvas.create_text(x1 + 4, y2 - 8, text=ang_l_str, anchor=tk.W, fill="#e0f2fe", font=("Segoe UI", 7, "bold"))
                        self.canvas.create_text(x2 - 4, y2 - 8, text=ang_r_str, anchor=tk.E, fill="#e0f2fe", font=("Segoe UI", 7, "bold"))

                    for w in part.get('w0301_list', []):
                        w_pos = w['pos_mm']
                        wx = x1 + (w_pos / plen) * pw if plen > 0 else cx
                        self.canvas.create_line(wx, y1 + 2, wx, y2 - 2, fill="#fef08a", width=2, dash=(3, 2))
                        d_label = dir_arrows.get(w['direction'], w['direction'])
                        b_tag = f"{w['bar_tag']}:" if w.get('bar_tag') else ""
                        self.canvas.create_text(wx, y2 - 8, text=f"{b_tag}{w_pos:.0f}{d_label[:1]}", fill="#fef08a", font=("Segoe UI", 7, "bold"))

                    w1901_items = part.get('work_1901_list')
                    if w1901_items is None:
                        w1901_items = [part['work_1901']] if part.get('work_1901') else []

                    for h_work in w1901_items:
                        h_pos = h_work['pos_mm']
                        hx = x1 + (h_pos / plen) * pw if plen > 0 else cx
                        self.canvas.create_line(hx, y1 + 2, hx, y2 - 2, fill="#38bdf8", width=2, dash=(2, 2))
                        self.canvas.create_oval(hx - 3, (y1 + y2) / 2 - 3, hx + 3, (y1 + y2) / 2 + 3, fill="#38bdf8", outline="#0f172a")
                        b_tag = f"{h_work['bar_tag']}:" if h_work.get('bar_tag') else ""
                        self.canvas.create_text(hx, y2 - 18, text=f"{b_tag}1901:{h_pos:g}", fill="#bae6fd", font=("Segoe UI", 7, "bold"))

                    x_cur += pw
                    kw = max(bar['kerf'] * scale, 2.5)
                    self.canvas.create_rectangle(x_cur, y1, x_cur + kw, y2, fill="#dc2626", outline="")
                    x_cur += kw

                trim_w = max(bar['trim_loss'] * scale, 5)
                self.canvas.create_rectangle(x_cur, y, x_cur + trim_w, y + bar_height, fill="#94a3b8", outline="#475569")
                x_cur += trim_w

                rem_x1 = x_cur
                rem_x2 = left_margin + usable_width
                if rem_x2 - rem_x1 > 45:
                    mult_prefix = "2× " if mult == 2 else ""
                    label_rem = f"ОТХОД: {mult_prefix}{rem_mm:.0f} мм" if is_scrap else f"ОБРЕЗОК: {mult_prefix}{rem_mm:.0f} мм"
                    text_color = "#991b1b" if is_scrap else "#166534"
                    self.canvas.create_text((rem_x1 + rem_x2) / 2, y + bar_height / 2, text=label_rem, fill=text_color, font=("Segoe UI", 8, "bold"))

                y += bar_height + 12

            y += 14

        self.canvas.configure(scrollregion=(0, 0, c_width, y + 30))


# ================== ОСНОВНОЙ ЭКРАН «РАСКРОЙ» ==================
class RaskroyFrame(ttk.Frame):
    TYPE_NAMES = {1: 'Рама (1)', 2: 'Створка (2)', 3: 'Импост (3)'}

    TABLE_COLUMNS = [
        ("num",              "№",                           42,  tk.CENTER),
        ("do_cut",           "Раскрой",                     68,  tk.CENTER),
        ("artikul",          "Артикул",                     105, tk.W),
        ("name",             "Наименование",                185, tk.W),
        ("color",            "Цвет",                        90,  tk.W),
        ("bar_len",          "Длина прутка",                95,  tk.W),
        ("illiquid",         "Неликвид, мм.",               95,  tk.W),
        ("waste",            "Мусор, мм.",                  85,  tk.W),
        ("parallel",         "Параллельный раскрой",        140, tk.CENTER),
        ("stock_remnants",   "Всего обрезков на складе",    150, tk.W),
        ("parts_info",       "Деталей",                     105, tk.W),
        ("bars_info",        "Целых палок",                 105, tk.W),
        ("used_remnants",    "Использовано обрезков",       145, tk.W),
        ("created_remnants", "Создано обрезков",            120, tk.W),
        ("scrap_mm",         "Отход, мм.",                  85,  tk.W),
        ("new_remnants",     "Образовавшиеся обрезки, мм.", 220, tk.W),
    ]

    def __init__(self, parent, on_back_to_vybor=None, on_raskroi_saved=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.on_raskroi_saved = on_raskroi_saved

        self.profile_settings = load_profile_settings(auto_sync_base7=True)
        self.current_zaknums = []
        self.loaded_parts = []
        self.matart_catalog = []

        self.unchecked_matart_keys = set()
        self.paired_matart_keys = set()

        self.solutions_by_method = {}
        self.saved_raskroi_num = None
        self.forced_raskroi_num = None
        self.existing_raskroi_info = []
        self.iid_to_gkey = {}

        self.zayavki_meta = []
        self.zayavka_label_to_num = {"Нет": None}
        self._zayavki_loaded_once = False

        self._build_ui()

    def _build_ui(self):
        # Верхняя панель выбора источника: Заявка № (по умолчанию «Нет») и отдельный заказ
        src_bar = ttk.Frame(self, padding=(8, 6, 8, 2))
        src_bar.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            ttk.Button(src_bar, text="← К Заказам", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(src_bar, text="Заявка №:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT)
        self.var_zayavka = tk.StringVar(value="Нет")
        self.cmb_zayavka = ttk.Combobox(
            src_bar, textvariable=self.var_zayavka, state="readonly", width=36, font=("Segoe UI", 9)
        )
        self.cmb_zayavka.pack(side=tk.LEFT, padx=(4, 2))
        self.cmb_zayavka.bind("<<ComboboxSelected>>", self.on_zayavka_combo_selected)

        ttk.Button(
            src_bar, text="🔄", width=3,
            command=lambda: self.reload_zayavki_list(select_zay_num=self.saved_raskroi_num or self.forced_raskroi_num)
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Separator(src_bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=4)

        ttk.Label(src_bar, text="Заказ(ы):", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(4, 2))
        self.var_order_input = tk.StringVar(value="")
        self.ent_order_input = ttk.Entry(src_bar, textvariable=self.var_order_input, width=22, font=("Segoe UI", 9, "bold"))
        self.ent_order_input.pack(side=tk.LEFT, padx=2)
        self.ent_order_input.bind("<Return>", lambda _e: self.load_from_order_entry())
        self.ent_order_input.bind("<Control-KeyPress>", self._on_order_entry_ctrl)

        ttk.Button(src_bar, text="🔍", width=3, command=self.load_from_order_entry).pack(side=tk.LEFT, padx=1)
        ttk.Button(src_bar, text="📋 Вставить", command=self._paste_order_from_clipboard).pack(side=tk.LEFT, padx=2)
        ttk.Button(src_bar, text="📂 Заказы БД", command=self._open_order_picker).pack(side=tk.LEFT, padx=2)

        top_bar = ttk.Frame(self, padding=(8, 4, 8, 6))
        top_bar.pack(side=tk.TOP, fill=tk.X)

        ttk.Label(top_bar, text="Способ:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.var_method = tk.IntVar(value=1)
        self.method_titles = [CUTTING_METHODS[m_id][0] for m_id in sorted(CUTTING_METHODS.keys())]
        self.cmb_method = ttk.Combobox(
            top_bar,
            values=self.method_titles,
            state="readonly",
            width=44,
            font=("Segoe UI", 9)
        )
        self.cmb_method.current(0)
        self.cmb_method.pack(side=tk.LEFT, padx=(0, 8))
        self.cmb_method.bind("<<ComboboxSelected>>", self.on_method_combo_selected)

        self.btn_remnants_stock = ttk.Button(
            top_bar,
            text="Склад обрезков",
            state="disabled"
        )
        self.btn_remnants_stock.pack(side=tk.LEFT, padx=4)

        self.btn_preview = ttk.Button(
            top_bar,
            text="Просмотр",
            command=self.open_preview_window
        )
        self.btn_preview.pack(side=tk.LEFT, padx=4)

        self.btn_params = ttk.Button(
            top_bar,
            text="Параметры",
            command=self.open_params_dialog
        )
        self.btn_params.pack(side=tk.LEFT, padx=4)

        self.btn_save = tk.Button(
            top_bar,
            text="Сохранить",
            bg="#16a34a",
            fg="#ffffff",
            activebackground="#15803d",
            activeforeground="#ffffff",
            font=("Segoe UI", 9, "bold"),
            relief=tk.FLAT,
            padx=14,
            pady=4,
            cursor="hand2",
            command=self.save_current_raskroi_to_db
        )
        self.btn_save.pack(side=tk.LEFT, padx=(6, 10))

        self.lbl_raskroi_state = tk.Label(
            top_bar,
            text="Заказы не выбраны",
            bg="#f1f5f9",
            fg="#475569",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=4
        )
        self.lbl_raskroi_state.pack(side=tk.RIGHT, padx=4)

        table_container = ttk.Frame(self, padding=(8, 2))
        table_container.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        col_ids = [c[0] for c in self.TABLE_COLUMNS]
        self.tree = ttk.Treeview(
            table_container,
            columns=col_ids,
            show="headings",
            selectmode="browse"
        )

        for c_id, c_title, c_width, c_anchor in self.TABLE_COLUMNS:
            self.tree.heading(c_id, text=c_title)
            self.tree.column(c_id, width=c_width, minwidth=38, anchor=c_anchor)

        sb_y = ttk.Scrollbar(table_container, orient=tk.VERTICAL, command=self.tree.yview)
        sb_x = ttk.Scrollbar(table_container, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)

        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.tag_configure("disabled_row", background="#f1f5f9", foreground="#94a3b8")

        self.tree.bind("<ButtonRelease-1>", self.on_table_click)
        self.tree.bind("<Double-1>", self.on_table_double_click)

        self.lbl_summary = ttk.Label(
            self,
            text="Выберите Заявку № или введите номер заказа для расчёта раскроя.",
            font=("Segoe UI", 9, "bold"),
            padding=(8, 4)
        )
        self.lbl_summary.pack(side=tk.BOTTOM, fill=tk.X)

    def on_activate(self, selected_zaknums=None, open_saved_raskroi_num=None, forced_raskroi_num=None):
        """Единая точка активации раздела «Раскрой» из main_erp.py."""
        target_znum = open_saved_raskroi_num if open_saved_raskroi_num is not None else forced_raskroi_num
        self.reload_zayavki_list(select_zay_num=target_znum, trigger_load=False)

        if open_saved_raskroi_num is not None:
            self.load_saved_raskroi_by_num(open_saved_raskroi_num)
            return

        if selected_zaknums:
            clean_z = [str(z).strip() for z in selected_zaknums if str(z).strip()]
            if clean_z:
                self.load_and_calculate_for_orders(clean_z, forced_raskroi_num=forced_raskroi_num)
                return

        if forced_raskroi_num is not None:
            meta = next((r for r in self.zayavki_meta if int(r["zayavka_num"]) == int(forced_raskroi_num)), None)
            if meta and meta.get("zaknums"):
                self.load_and_calculate_for_orders(meta["zaknums"], forced_raskroi_num=int(forced_raskroi_num))
                return

        # По умолчанию: Заявка № = Нет, очищенный экран готов к выбору заявки или заказа
        self.var_zayavka.set("Нет")
        self._clear_raskroy_view()

    def _clear_raskroy_view(self):
        self.current_zaknums = []
        self.loaded_parts = []
        self.saved_raskroi_num = None
        self.forced_raskroi_num = None
        self.existing_raskroi_info = []
        self.solutions_by_method.clear()
        self.var_order_input.set("")
        self.tree.delete(*self.tree.get_children())
        self._update_order_status_label()
        self.lbl_summary.configure(text="Заявка №: Нет — выберите Заявку № в списке или введите номер заказа.")

    def reload_zayavki_list(self, select_zay_num=None, trigger_load=False):
        import nakl_raskroy as nr
        self.zayavki_meta = []
        self.zayavka_label_to_num = {"Нет": None}
        try:
            self.zayavki_meta = nr.fetch_zayavki_summary()
            self._zayavki_loaded_once = True
        except Exception as e:
            self.lbl_summary.configure(text=f"Ошибка чтения списка заявок: {e}")
            return

        labels = ["Нет"]
        target_label = "Нет"
        sel_str = str(select_zay_num).strip() if select_zay_num is not None else ""
        for r in self.zayavki_meta:
            znum = int(r["zayavka_num"])
            zaks = str(r.get("zaks") or "")
            if len(zaks) > 22:
                zaks = zaks[:21] + "…"
            mark = "✓ " if r.get("has_raskroi") else ""
            lbl = f"№ {znum} | {mark}{r.get('orders_cnt', 0)} зак. | {zaks}"
            labels.append(lbl)
            self.zayavka_label_to_num[lbl] = znum
            if sel_str and sel_str == str(znum):
                target_label = lbl

        self.cmb_zayavka.configure(values=labels)
        self.var_zayavka.set(target_label)
        if trigger_load:
            self.on_zayavka_combo_selected()

    def _sync_zayavka_combo_value(self, znum):
        if znum is None:
            self.var_zayavka.set("Нет")
            return
        z_int = int(znum)
        for lbl, num in self.zayavka_label_to_num.items():
            if num == z_int:
                self.var_zayavka.set(lbl)
                return
        self.var_zayavka.set("Нет")

    def on_zayavka_combo_selected(self, _event=None):
        znum = self.zayavka_label_to_num.get(self.var_zayavka.get())
        if znum is None:
            self._clear_raskroy_view()
            return
        meta = next((r for r in self.zayavki_meta if int(r["zayavka_num"]) == int(znum)), None)
        if meta and meta.get("has_raskroi"):
            self.load_saved_raskroi_by_num(znum)
        elif meta and meta.get("zaknums"):
            self.load_and_calculate_for_orders(meta["zaknums"], forced_raskroi_num=znum)
        else:
            messagebox.showinfo("Заявка пуста", f"По Заявке № {znum} не найдено заказов.", parent=self)

    def _on_order_entry_ctrl(self, event):
        ks, kc = event.keysym.lower(), event.keycode
        if ks in ("v", "cyrillic_em") or (ks == "??" and kc == 86):
            self._paste_order_from_clipboard()
            return "break"

    def _paste_order_from_clipboard(self):
        try:
            text = self.clipboard_get().strip()
        except tk.TclError:
            return
        if text:
            first_line = text.splitlines()[0].strip()
            self.var_order_input.set(first_line)
            self.load_from_order_entry()

    def _open_order_picker(self):
        import nakl_raskroy as nr

        def _on_pick(zak):
            self.var_order_input.set(zak)
            self.load_from_order_entry()

        nr.OrderPickerWindow(self, _on_pick)

    def load_from_order_entry(self):
        raw = self.var_order_input.get().strip()
        if not raw:
            return
        z_list = [z.strip() for z in re.split(r"[,;\s]+", raw) if z.strip()]
        if not z_list:
            return
        self.var_zayavka.set("Нет")
        self.load_and_calculate_for_orders(z_list, forced_raskroi_num=None)

    @staticmethod
    def _fmt_meters(mm_val):
        m = round(float(mm_val or 0.0) / 1000.0, 1)
        if abs(m) < 0.05:
            return "0м."
        s = f"{m:.1f}".replace(".", ",")
        if s.endswith(",0"):
            s = s[:-2]
        return f"{s}м."

    def _check_orders_cut_status_in_db(self, zaknums, cur=None):
        """Проверяет в БД (RASKROI), выполнен ли уже раскрой по выбранным заказам."""
        self.existing_raskroi_info = []
        clean_zaks = [str(z).strip() for z in zaknums if str(z).strip()]
        if not clean_zaks:
            return

        ph = ", ".join(["%s"] * len(clean_zaks))
        sql = (
            f"SELECT DISTINCT `ZAKNUM`, `RASKROI_NUM` FROM `{SRC_DB}`.`RASKROI` "
            f"WHERE `ZAKNUM` IN ({ph}) AND `RASKROI_NUM` IS NOT NULL"
        )

        if cur is not None:
            try:
                ensure_raskroi_table(cur)
                cur.execute(sql, tuple(clean_zaks))
                self.existing_raskroi_info = cur.fetchall()
            except Exception:
                self.existing_raskroi_info = []
            return

        try:
            conn = connect_db(SRC_DB)
            with conn.cursor(dictionary=True) as local_cur:
                ensure_raskroi_table(local_cur)
                local_cur.execute(sql, tuple(clean_zaks))
                self.existing_raskroi_info = local_cur.fetchall()
            conn.close()
        except Exception:
            self.existing_raskroi_info = []

    def _update_order_status_label(self):
        if not self.current_zaknums:
            self.lbl_raskroi_state.configure(
                text="Заказы не выбраны",
                bg="#f1f5f9", fg="#475569"
            )
            return

        zaks_short = ", ".join(self.current_zaknums[:4])
        if len(self.current_zaknums) > 4:
            zaks_short += f" (+{len(self.current_zaknums) - 4})"

        if self.saved_raskroi_num is not None:
            self.lbl_raskroi_state.configure(
                text=f"✅ По заказу ({zaks_short}) раскрой ВЫПОЛНЕН (Заявка № {self.saved_raskroi_num})",
                bg="#dcfce7", fg="#15803d"
            )
            return

        if self.existing_raskroi_info:
            rnums = sorted({str(r["RASKROI_NUM"]) for r in self.existing_raskroi_info if r.get("RASKROI_NUM")})
            cut_zaks = {str(r["ZAKNUM"]).strip() for r in self.existing_raskroi_info if r.get("ZAKNUM")}
            if len(cut_zaks) == len(set(self.current_zaknums)):
                self.lbl_raskroi_state.configure(
                    text=f"✅ По заказу ({zaks_short}) раскрой УЖЕ ВЫПОЛНЕН (№ {', '.join(rnums)})",
                    bg="#dcfce7", fg="#15803d"
                )
            else:
                self.lbl_raskroi_state.configure(
                    text=f"⚠ Раскрой выполнен частично ({len(cut_zaks)} из {len(self.current_zaknums)} зак., № {', '.join(rnums)})",
                    bg="#fef3c7", fg="#b45309"
                )
        else:
            self.lbl_raskroi_state.configure(
                text=f"❌ По заказу ({zaks_short}) раскрой НЕ выполнен",
                bg="#fee2e2", fg="#b91c1c"
            )

    def on_method_combo_selected(self, _event=None):
        idx = self.cmb_method.current()
        if idx >= 0:
            m_id = sorted(CUTTING_METHODS.keys())[idx]
            self.var_method.set(m_id)
            self.on_method_switched()

    def open_preview_window(self):
        m_id = self.var_method.get()
        sol = self.solutions_by_method.get(m_id)
        if not sol or not sol.get("groups"):
            messagebox.showinfo("Просмотр раскроя", "Нет данных раскроя для просмотра. Сначала выберите заказ(ы).")
            return
        m_title = CUTTING_METHODS[m_id][0]
        RaskroyPreviewWindow(
            self,
            solution=sol,
            method_title=m_title,
            zaknums=self.current_zaknums,
            saved_raskroi_num=self.saved_raskroi_num
        )

    def open_params_dialog(self):
        ProfileParamsDialog(
            self,
            profile_settings=self.profile_settings,
            catalog_items=self.matart_catalog,
            on_save_callback=self.on_profile_params_saved
        )

    def on_profile_params_saved(self, new_settings):
        self.profile_settings = {k: dict(v) for k, v in new_settings.items()}
        if self.loaded_parts:
            self.recalculate_all_methods()

    def on_table_click(self, event):
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        iid = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if not iid or iid not in self.iid_to_gkey:
            return

        ptype, matart, matcolor, _ = self.iid_to_gkey[iid]
        key = (matart, matcolor)

        if col == "#2":
            if key in self.unchecked_matart_keys:
                self.unchecked_matart_keys.remove(key)
            else:
                self.unchecked_matart_keys.add(key)
            self.saved_raskroi_num = None
            self.recalculate_all_methods()
        elif col == "#9":
            if ptype not in (1, 2):
                return
            if key in self.paired_matart_keys:
                self.paired_matart_keys.remove(key)
            else:
                self.paired_matart_keys.add(key)
            self.saved_raskroi_num = None
            self.recalculate_all_methods()

    def on_table_double_click(self, event):
        col = self.tree.identify_column(event.x)
        if col in ("#2", "#9"):
            return
        self.open_preview_window()

    # ================== ЗАГРУЗКА СОХРАНЕННОГО РАСКРОЯ ПО НОМЕРУ ==================
    def load_saved_raskroi_by_num(self, raskroi_num):
        try:
            r_num = int(str(raskroi_num).strip())
        except ValueError:
            return

        try:
            conn = connect_db(SRC_DB)
            try:
                self.profile_settings = load_profile_settings(auto_sync_base7=False, conn=conn)
                with conn.cursor(dictionary=True) as cur:
                    ensure_raskroi_table(cur)
                    cur.execute(
                        f"SELECT * FROM `{SRC_DB}`.`RASKROI` WHERE `RASKROI_NUM` = %s ORDER BY `BAR_INDEX`, `id`",
                        (r_num,)
                    )
                    rows = cur.fetchall()
            finally:
                conn.close()
        except Exception as e:
            messagebox.showerror("Ошибка чтения RASKROI", f"Не удалось загрузить раскрой № {r_num}:\n{e}")
            return

        if not rows:
            messagebox.showwarning("Раскрой не найден", f"В базе {SRC_DB}.RASKROI нет записей для раскроя № {r_num}.")
            return

        zaks = []
        for r in rows:
            zk = str(r.get('ZAKNUM') or '').strip()
            if zk and zk not in zaks:
                zaks.append(zk)
        self.current_zaknums = zaks

        saved_method_id = int(rows[0].get('METHOD_ID') or 1)
        if saved_method_id not in CUTTING_METHODS:
            saved_method_id = 1

        groups_map = {}
        bars_by_group = {}

        for r in rows:
            ptype = int(r.get('PROFILTYPE') or 1)
            matart = str(r.get('MATART') or '').strip()
            matcolor = str(r.get('MATCOLOR') or '').strip()
            matname = str(r.get('MATNAME') or '').strip()
            paired_mode = bool(r.get('PAIRED_MODE'))
            gkey = (ptype, matart, matcolor, matname, paired_mode)

            if gkey not in groups_map:
                groups_map[gkey] = {
                    'ptype': ptype,
                    'matart': matart,
                    'matcolor': matcolor,
                    'matname': matname,
                    'paired_mode': paired_mode,
                    'do_cut': True,
                    'bars': []
                }
                bars_by_group[gkey] = {}

            b_idx = int(r.get('BAR_INDEX') or 1)
            if b_idx not in bars_by_group[gkey]:
                bars_by_group[gkey][b_idx] = {
                    'bar_length': float(r.get('BAR_LENGTH') or 6000.0),
                    'bar_multiplier': int(r.get('BAR_MULTIPLIER') or 1),
                    'trim_loss': DEFAULT_TRIM_LOSS,
                    'kerf': DEFAULT_SAW_KERF,
                    'rem_mm': float(r.get('REM_MM') or 0.0),
                    'is_scrap': bool(r.get('IS_SCRAP')),
                    'one_bar_saw_waste_mm': float(r.get('SAW_WASTE_MM') or 40.0),
                    'raw_parts': []
                }

            works_data = {}
            if r.get('WORKS_JSON'):
                try:
                    works_data = json.loads(r['WORKS_JSON'])
                except Exception:
                    works_data = {}

            ang_l = int(r.get('ANGLE_L') or 45)
            ang_r = int(r.get('ANGLE_R') or 45)
            part_dict = {
                'ZAKNUM': str(r.get('ZAKNUM') or '').strip(),
                'KONNUM': r.get('KONNUM'),
                'KONID': r.get('KONID'),
                'PROFILTYPE': ptype,
                'MATART': matart,
                'MATNAME': matname,
                'MATCOLOR': matcolor,
                'CODE_DETAL': str(r.get('CODE_DETAL') or '').strip(),
                'LENGTH': float(r.get('PART_LENGTH') or 0.0),
                'ANGLE_L': ang_l,
                'ANGLE_R': ang_r,
                '_ang_l_int': ang_l,
                '_ang_r_int': ang_r,
                '_ang_l_str': f"{ang_l:02d}",
                '_ang_r_str': f"{ang_r:02d}",
                'ELEMID': r.get('ELEMID'),
                'OBJID': r.get('OBJID'),
                'RAMAID': r.get('RAMAID'),
                'BARCODE': str(r.get('BARCODE') or '').strip(),
                'w0301_list': works_data.get('W0301', []),
                'work_1901': works_data.get('1901'),
                '_is_pair': False
            }
            bars_by_group[gkey][b_idx]['raw_parts'].append(part_dict)

        method_groups = []
        total_phys_bars = 0
        total_paired_sets = 0
        total_parts = 0
        total_len_parts = 0.0
        total_len_bars = 0.0
        total_saw_waste = 0.0
        total_scrap_rem = 0.0
        total_usable_rem = 0.0
        scrap_bars_count = 0

        for gkey, grp_obj in groups_map.items():
            ptype = grp_obj['ptype']
            for b_idx in sorted(bars_by_group[gkey].keys()):
                b_raw = bars_by_group[gkey][b_idx]
                mult = b_raw['bar_multiplier']
                raw_p = b_raw['raw_parts']

                if mult == 2 and len(raw_p) % 2 == 0:
                    display_parts = []
                    for i in range(0, len(raw_p), 2):
                        p1, p2 = raw_p[i], raw_p[i + 1]
                        pair_obj = dict(p1)
                        pair_obj['_is_pair'] = True
                        pair_obj['_pair_items'] = (p1, p2)
                        pair_obj['CODE_DETAL'] = f"{p1['CODE_DETAL']} + {p2['CODE_DETAL']}"
                        w0301_comb = []
                        for w in p1.get('w0301_list', []):
                            wc = dict(w); wc['bar_tag'] = 'П1'; w0301_comb.append(wc)
                        for w in p2.get('w0301_list', []):
                            wc = dict(w); wc['bar_tag'] = 'П2'; w0301_comb.append(wc)
                        pair_obj['w0301_list'] = w0301_comb

                        w1901_comb = []
                        if p1.get('work_1901'):
                            w1 = dict(p1['work_1901']); w1['bar_tag'] = 'П1'; w1901_comb.append(w1)
                        if p2.get('work_1901'):
                            w2 = dict(p2['work_1901']); w2['bar_tag'] = 'П2'; w1901_comb.append(w2)
                        pair_obj['work_1901_list'] = w1901_comb
                        display_parts.append(pair_obj)
                else:
                    display_parts = raw_p

                one_bar_parts_mm = round(sum(float(p['LENGTH']) for p in display_parts), 1)
                one_bar_saw = b_raw['one_bar_saw_waste_mm']
                rem_mm = b_raw['rem_mm']
                is_scrap = b_raw['is_scrap']
                bar_len = b_raw['bar_length']

                bar_info = {
                    'bar_length': bar_len,
                    'bar_multiplier': mult,
                    'trim_loss': b_raw['trim_loss'],
                    'kerf': b_raw['kerf'],
                    'parts': display_parts,
                    'one_bar_parts_mm': one_bar_parts_mm,
                    'one_bar_saw_waste_mm': one_bar_saw,
                    'used_mm': round(one_bar_parts_mm + one_bar_saw, 1),
                    'rem_mm': rem_mm,
                    'scrap_limit': get_scrap_threshold(ptype),
                    'is_scrap': is_scrap,
                    'physical_bars_count': mult,
                    'physical_parts_count': len(display_parts) * mult,
                    'sum_parts_mm': round(one_bar_parts_mm * mult, 1),
                    'total_bar_len_mm': round(bar_len * mult, 1),
                    'saw_waste_mm': round(one_bar_saw * mult, 1),
                    'scrap_rem_mm': round((rem_mm if is_scrap else 0.0) * mult, 1),
                    'usable_rem_mm': round((0.0 if is_scrap else rem_mm) * mult, 1),
                    'irrev_waste_mm': round((one_bar_saw + (rem_mm if is_scrap else 0.0)) * mult, 1)
                }
                grp_obj['bars'].append(bar_info)

                total_phys_bars += mult
                if mult == 2:
                    total_paired_sets += 1
                total_parts += bar_info['physical_parts_count']
                total_len_parts += bar_info['sum_parts_mm']
                total_len_bars += bar_info['total_bar_len_mm']
                total_saw_waste += bar_info['saw_waste_mm']
                total_scrap_rem += bar_info['scrap_rem_mm']
                total_usable_rem += bar_info['usable_rem_mm']
                if is_scrap:
                    scrap_bars_count += mult

            method_groups.append(grp_obj)

        irrev_waste_mm = total_saw_waste + total_scrap_rem
        irrev_waste_pct = (irrev_waste_mm / total_len_bars * 100.0) if total_len_bars > 0 else 0.0
        total_offcut_pct = ((total_len_bars - total_len_parts) / total_len_bars * 100.0) if total_len_bars > 0 else 0.0
        kim_pct = (total_len_parts / total_len_bars * 100.0) if total_len_bars > 0 else 0.0

        self.solutions_by_method.clear()
        self.solutions_by_method[saved_method_id] = {
            'groups': method_groups,
            'stats': {
                'total_bars': total_phys_bars,
                'total_paired_sets': total_paired_sets,
                'total_parts': total_parts,
                'total_len_parts': total_len_parts,
                'total_len_bars': total_len_bars,
                'total_saw_waste': total_saw_waste,
                'total_scrap_rem': total_scrap_rem,
                'total_usable_rem': total_usable_rem,
                'scrap_bars_count': scrap_bars_count,
                'irrev_waste_mm': irrev_waste_mm,
                'irrev_waste_pct': irrev_waste_pct,
                'total_offcut_pct': total_offcut_pct,
                'kim_pct': kim_pct
            }
        }
        self.var_method.set(saved_method_id)
        self.saved_raskroi_num = r_num
        self.forced_raskroi_num = r_num
        self.var_order_input.set(", ".join(self.current_zaknums))
        self._sync_zayavka_combo_value(r_num)
        self.existing_raskroi_info = [{'ZAKNUM': z, 'RASKROI_NUM': r_num} for z in self.current_zaknums]
        self._update_order_status_label()
        self.on_method_switched()

    # ================== ЗАГРУЗКА И РАСЧЕТ РАСКРОЯ ДЛЯ ВЫБРАННЫХ ЗАКАЗОВ ==================
    def load_and_calculate_for_orders(self, zaknums, forced_raskroi_num=None):
        self.current_zaknums = list(zaknums or [])
        self.saved_raskroi_num = None
        self.forced_raskroi_num = int(forced_raskroi_num) if forced_raskroi_num is not None else None
        self.existing_raskroi_info = []

        if not self.current_zaknums:
            self._clear_raskroy_view()
            return

        self.var_order_input.set(", ".join(self.current_zaknums))
        if self.forced_raskroi_num is not None:
            self._sync_zayavka_combo_value(self.forced_raskroi_num)

        # Одно общее подключение к MySQL на все 4 выборки (PROFILE_PARAMS, RASKROI, BASE7, BASE4)
        try:
            conn = connect_db(SRC_DB)
            try:
                self.profile_settings = load_profile_settings(auto_sync_base7=False, conn=conn)

                with conn.cursor(dictionary=True) as cur:
                    # 1. Статус существующих раскроев по выбранным заказам
                    self._check_orders_cut_status_in_db(self.current_zaknums, cur=cur)

                    placeholders = ", ".join(["%s"] * len(self.current_zaknums))
                    zaks_tuple = tuple(self.current_zaknums)

                    # 2. Быстрый запрос только по BASE7 (использует idx_base7_zaknum);
                    #    шпросы (RAZDEL='остекление' / MATNAME / MATART) исключаются из раскроя ПВХ
                    cur.execute(f"""
                        SELECT
                            ZAKNUM, ZAKID, KONNUM, KONID, KONNAME, NUMIZDELIE,
                            MATART, MATNAME, MATCOLOR, RAZDEL,
                            PROFILTYPE, CODE_DETAL, LENGTH,
                            ANGLE_L, ANGLE_R, STAR,
                            ORIENT, ORIENT2, IMPOST,
                            RUCHKA, RUCHKAPOS,
                            ELEMID, OBJID, RAMAID,
                            BARCODE, GEOMETRYB
                        FROM `{SRC_DB}`.`BASE7`
                        WHERE ZAKNUM IN ({placeholders})
                          AND PROFILTYPE IN (1, 2, 3)
                          AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%уплотн%'
                          AND LOWER(COALESCE(RAZDEL, '')) != 'остекление'
                          AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%шпрос%'
                          AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%раскладк%'
                          AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%фальш%'
                          AND LOWER(COALESCE(MATART, '')) NOT LIKE '%шпр%'
                        ORDER BY ZAKNUM, KONNUM, ELEMID
                    """, zaks_tuple)
                    self.loaded_parts = [
                        p for p in cur.fetchall()
                        if not is_shpros_profile(p)
                    ]

                    # 3. Быстрый запрос по BASE4 (использует idx_base4_zak_kon по ZAKNUM)
                    prim_map = {}
                    if self.loaded_parts:
                        try:
                            cur.execute(f"""
                                SELECT ZAKID, KONID, MAX(PRIMPROIZV) AS PRIMPROIZV
                                FROM `{SRC_DB}`.`BASE4`
                                WHERE ZAKNUM IN ({placeholders})
                                GROUP BY ZAKID, KONID
                            """, zaks_tuple)
                            for b4 in cur.fetchall():
                                prim_map[(b4.get('ZAKID'), b4.get('KONID'))] = b4.get('PRIMPROIZV')
                        except Exception:
                            prim_map = {}

                    for p in self.loaded_parts:
                        p['PRIMPROIZV'] = prim_map.get((p.get('ZAKID'), p.get('KONID')))
            finally:
                conn.close()
        except Exception as e:
            messagebox.showerror("Ошибка чтения BASE7", f"Ошибка запроса к {SRC_DB}.BASE7:\n{e}")
            return

        self._update_order_status_label()

        if not self.loaded_parts:
            self.solutions_by_method.clear()
            self.matart_catalog.clear()
            self.tree.delete(*self.tree.get_children())
            self.lbl_summary.configure(
                text=f"По выбранным заказам ({', '.join(self.current_zaknums[:5])}) профили (1, 2, 3) в BASE7 не найдены."
            )
            return

        enrich_parts_with_works(self.loaded_parts)

        cat_map = {}
        new_profiles_added = False
        for p in self.loaded_parts:
            art = str(p.get('MATART') or '').strip()
            name = str(p.get('MATNAME') or '').strip()
            color = str(p.get('MATCOLOR') or '').strip()
            try:
                pt = int(p.get('PROFILTYPE'))
            except (ValueError, TypeError):
                pt = 0
            key = (art, color)
            if key not in cat_map:
                cat_map[key] = {
                    'key': key,
                    'matart': art,
                    'matname': name,
                    'matcolor': color or '—',
                    'ptype': pt,
                    'ptype_str': self.TYPE_NAMES.get(pt, str(pt)),
                    'count': 0
                }
            cat_map[key]['count'] += 1

            if art and art not in self.profile_settings:
                self.profile_settings[art] = get_default_profile_cfg(art, name, pt)
                new_profiles_added = True

        if new_profiles_added:
            save_profile_settings(self.profile_settings)

        self.matart_catalog = sorted(cat_map.values(), key=lambda x: (x['ptype'], x['matart'], x['matcolor']))

        self.unchecked_matart_keys.clear()
        self.paired_matart_keys.clear()

        # По умолчанию параллельный раскрой включается только для белого цвета ("# белый" / "белый")
        for it in self.matart_catalog:
            nm_low = it['matname'].lower()
            col_low = str(it.get('matcolor', '')).strip().lower()
            if (it['ptype'] in (1, 2)
                and "порог" not in nm_low
                and "штульп" not in nm_low
                and col_low in ("# белый", "белый")):
                self.paired_matart_keys.add(it['key'])

        self.recalculate_all_methods()

    def recalculate_all_methods(self):
        if not self.loaded_parts:
            self.tree.delete(*self.tree.get_children())
            return

        groups = {}
        for p in self.loaded_parts:
            try:
                ptype = int(p.get('PROFILTYPE'))
            except (ValueError, TypeError):
                continue
            matart = str(p.get('MATART') or '').strip()
            matcolor = str(p.get('MATCOLOR') or '').strip()
            matname = str(p.get('MATNAME') or '').strip()
            gkey = (ptype, matart, matcolor, matname)
            groups.setdefault(gkey, []).append(p)

        order_priority = {2: 0, 1: 1, 3: 2}
        sorted_group_keys = sorted(groups.keys(), key=lambda k: (order_priority.get(k[0], 9), k[1], k[2]))

        self.solutions_by_method.clear()
        combo_labels = []

        for m_id in sorted(CUTTING_METHODS.keys()):
            m_title, pack_fn = CUTTING_METHODS[m_id]
            method_groups = []
            total_phys_bars = 0
            total_paired_sets = 0
            total_parts = 0
            total_len_parts = 0.0
            total_len_bars = 0.0
            total_saw_waste = 0.0
            total_scrap_rem = 0.0
            total_usable_rem = 0.0
            scrap_bars_count = 0

            for gkey in sorted_group_keys:
                ptype, matart, matcolor, matname = gkey
                group_parts = groups[gkey]
                key = (matart, matcolor)
                do_cut = key not in self.unchecked_matart_keys
                is_paired = (ptype in (1, 2)) and (key in self.paired_matart_keys)

                cfg = self.profile_settings.get(matart) or get_default_profile_cfg(matart, matname, ptype)
                bar_len = float(cfg.get("bar_length") or DEFAULT_BAR_LENGTH)
                trim_loss = float(cfg.get("trim") or DEFAULT_TRIM_LOSS)
                kerf = float(cfg.get("kerf") or DEFAULT_SAW_KERF)
                illiquid_mm = float(cfg.get("illiquid") or 0.0)
                waste_mm = float(cfg.get("waste") or 0.0)

                if do_cut:
                    bars = run_cutting_with_mode(
                        group_parts,
                        ptype=ptype,
                        pack_fn=pack_fn,
                        bar_length=bar_len,
                        trim_loss=trim_loss,
                        kerf=kerf,
                        paired_mode=is_paired,
                        scrap_limit=illiquid_mm,
                        waste_limit=waste_mm
                    )
                else:
                    bars = []

                method_groups.append({
                    'ptype': ptype,
                    'matart': matart,
                    'matcolor': matcolor,
                    'matname': matname,
                    'paired_mode': is_paired,
                    'do_cut': do_cut,
                    'bar_len_cfg': int(bar_len),
                    'illiquid_cfg': int(illiquid_mm),
                    'waste_cfg': int(waste_mm),
                    'raw_parts_count': len(group_parts),
                    'raw_parts_mm': sum(float(x.get('LENGTH') or 0.0) for x in group_parts),
                    'bars': bars
                })

                for b in bars:
                    mult = b['bar_multiplier']
                    total_phys_bars += mult
                    if mult == 2:
                        total_paired_sets += 1
                    total_parts += b['physical_parts_count']
                    total_len_parts += b['sum_parts_mm']
                    total_len_bars += b['total_bar_len_mm']
                    total_saw_waste += b['saw_waste_mm']
                    total_scrap_rem += b['scrap_rem_mm']
                    total_usable_rem += b['usable_rem_mm']
                    if b['is_scrap']:
                        scrap_bars_count += mult

            irrev_waste_mm = total_saw_waste + total_scrap_rem
            irrev_waste_pct = (irrev_waste_mm / total_len_bars * 100.0) if total_len_bars > 0 else 0.0
            total_offcut_pct = ((total_len_bars - total_len_parts) / total_len_bars * 100.0) if total_len_bars > 0 else 0.0
            kim_pct = (total_len_parts / total_len_bars * 100.0) if total_len_bars > 0 else 0.0

            self.solutions_by_method[m_id] = {
                'groups': method_groups,
                'stats': {
                    'total_bars': total_phys_bars,
                    'total_paired_sets': total_paired_sets,
                    'total_parts': total_parts,
                    'total_len_parts': total_len_parts,
                    'total_len_bars': total_len_bars,
                    'total_saw_waste': total_saw_waste,
                    'total_scrap_rem': total_scrap_rem,
                    'total_usable_rem': total_usable_rem,
                    'scrap_bars_count': scrap_bars_count,
                    'irrev_waste_mm': irrev_waste_mm,
                    'irrev_waste_pct': irrev_waste_pct,
                    'total_offcut_pct': total_offcut_pct,
                    'kim_pct': kim_pct
                }
            }
            combo_labels.append(f"{m_title}  [Палок: {total_phys_bars} | Отход: {irrev_waste_pct:.1f}%]")

        cur_m_id = self.var_method.get()
        sorted_ids = sorted(CUTTING_METHODS.keys())
        cur_idx = sorted_ids.index(cur_m_id) if cur_m_id in sorted_ids else 0
        self.cmb_method.configure(values=combo_labels)
        self.cmb_method.current(cur_idx)

        self.on_method_switched()

    def on_method_switched(self):
        m_id = self.var_method.get()
        sol = self.solutions_by_method.get(m_id)
        if not sol:
            self.tree.delete(*self.tree.get_children())
            return

        self._populate_summary_table(sol['groups'])

        st = sol['stats']
        m_title = CUTTING_METHODS[m_id][0]
        self.lbl_summary.configure(
            text=(
                f"[{m_title}]   Заказов: {len(self.current_zaknums)}   |   "
                f"Целых палок: {st['total_bars']} ({self._fmt_meters(st['total_len_bars'])})   |   "
                f"Деталей: {st['total_parts']} ({self._fmt_meters(st['total_len_parts'])}, КИМ {st['kim_pct']:.1f}%)   |   "
                f"Создано деловых обрезков: {self._fmt_meters(st['total_usable_rem'])}   |   "
                f"Отход: {st['total_scrap_rem']:.0f} мм"
            )
        )
        self._update_order_status_label()

    def _populate_summary_table(self, method_groups):
        self.tree.delete(*self.tree.get_children())
        self.iid_to_gkey.clear()

        for idx, grp in enumerate(method_groups, start=1):
            ptype = grp['ptype']
            matart = grp['matart']
            matname = grp['matname']
            matcolor = grp['matcolor']
            do_cut = grp.get('do_cut', True)
            is_paired = grp.get('paired_mode', False)
            bars = grp.get('bars', [])

            cfg = self.profile_settings.get(matart) or get_default_profile_cfg(matart, matname, ptype)
            bar_len_disp = grp.get('bar_len_cfg') or int(bars[0]['bar_length'] if bars else cfg.get('bar_length', 6000))
            illiquid_disp = grp.get('illiquid_cfg', int(cfg.get('illiquid', 0)))
            waste_disp = grp.get('waste_cfg', int(cfg.get('waste', 0)))

            parts_cnt = sum(b['physical_parts_count'] for b in bars) if bars else grp.get('raw_parts_count', 0)
            parts_mm = sum(b['sum_parts_mm'] for b in bars) if bars else grp.get('raw_parts_mm', 0.0)

            bars_cnt = sum(b['bar_multiplier'] for b in bars)
            bars_mm = sum(b['total_bar_len_mm'] for b in bars)

            created_rem_cnt = 0
            created_rem_mm = 0.0
            scrap_total_mm = 0.0
            remnants_list_strs = []

            for b in bars:
                mult = int(b['bar_multiplier'])
                rem = round(float(b['rem_mm']))
                if rem <= 0:
                    continue
                if b['is_scrap']:
                    scrap_total_mm += rem * mult
                else:
                    created_rem_cnt += mult
                    created_rem_mm += rem * mult
                    for _ in range(mult):
                        remnants_list_strs.append(str(int(rem)))

            chk_cut = "☑" if do_cut else "☐"
            if ptype in (1, 2):
                chk_parallel = "☑" if is_paired else "☐"
            else:
                chk_parallel = ""

            color_disp = matcolor if matcolor.startswith("#") else (f"# {matcolor}" if matcolor else "")

            iid = f"grp_{idx}"
            self.iid_to_gkey[iid] = (ptype, matart, matcolor, matname)
            row_tag = "disabled_row" if not do_cut else ("even" if idx % 2 == 0 else "odd")

            self.tree.insert(
                "", tk.END, iid=iid,
                tags=(row_tag,),
                values=(
                    idx,
                    chk_cut,
                    matart,
                    matname,
                    color_disp,
                    bar_len_disp,
                    illiquid_disp,
                    waste_disp,
                    chk_parallel,
                    "0 (0м.)",
                    f"{parts_cnt} ({self._fmt_meters(parts_mm)})",
                    f"{bars_cnt} ({self._fmt_meters(bars_mm)})",
                    "0 (0м.)",
                    f"{created_rem_cnt} ({self._fmt_meters(created_rem_mm)})",
                    int(round(scrap_total_mm)),
                    ", ".join(remnants_list_strs)
                )
            )

    def save_current_raskroi_to_db(self):
        if not self.current_zaknums:
            messagebox.showwarning("Сохранение раскроя", "Нет выбранных заказов для сохранения раскроя.")
            return

        m_id = self.var_method.get()
        sol = self.solutions_by_method.get(m_id)
        active_groups = [g for g in (sol.get('groups', []) if sol else []) if g.get('do_cut', True) and g.get('bars')]
        if not active_groups:
            messagebox.showwarning("Сохранение раскроя", "Карта раскроя пуста. Отметьте профили галочкой «Раскрой».")
            return

        m_title = CUTTING_METHODS[m_id][0]
        current_zaks_set = {str(z).strip() for z in self.current_zaknums if str(z).strip()}

        try:
            conn = connect_db(SRC_DB)
            with conn.cursor(dictionary=True) as cur:
                ensure_raskroi_table(cur)

                ph_zaks = ", ".join(["%s"] * len(current_zaks_set))
                cur.execute(
                    f"SELECT DISTINCT `RASKROI_NUM`, `ZAKNUM` FROM `{SRC_DB}`.`RASKROI` "
                    f"WHERE `ZAKNUM` IN ({ph_zaks}) AND `RASKROI_NUM` IS NOT NULL",
                    tuple(current_zaks_set)
                )
                existing_raskroi_rows = cur.fetchall()

                old_raskroi_nums = sorted({int(r['RASKROI_NUM']) for r in existing_raskroi_rows if r.get('RASKROI_NUM')})
                already_cut_zaks = sorted({str(r['ZAKNUM']).strip() for r in existing_raskroi_rows if r.get('ZAKNUM')})

                orphaned_by_raskroi = {}
                all_orphaned_zaks = set()

                if old_raskroi_nums:
                    ph_rnums = ", ".join(["%s"] * len(old_raskroi_nums))
                    cur.execute(
                        f"SELECT DISTINCT `RASKROI_NUM`, `ZAKNUM` FROM `{SRC_DB}`.`RASKROI` "
                        f"WHERE `RASKROI_NUM` IN ({ph_rnums})",
                        tuple(old_raskroi_nums)
                    )
                    for r in cur.fetchall():
                        rnum = int(r['RASKROI_NUM'])
                        zk = str(r.get('ZAKNUM') or '').strip()
                        if zk and zk not in current_zaks_set:
                            orphaned_by_raskroi.setdefault(rnum, []).append(zk)
                            all_orphaned_zaks.add(zk)

                if old_raskroi_nums:
                    if orphaned_by_raskroi:
                        details_lines = []
                        for rnum, ozaks in sorted(orphaned_by_raskroi.items()):
                            details_lines.append(
                                f"  • Раскрой № {rnum} — нужно будет раскроить заново заказы: {', '.join(sorted(ozaks))}"
                            )
                        warn_msg = (
                            f"⚠ ВНИМАНИЕ! Заказ(ы) {', '.join(already_cut_zaks)} уже участвуют в групповом раскрое!\n\n"
                            f"Старый раскрой № {', '.join(map(str, old_raskroi_nums))} будет УДАЛЕН и записан новый.\n\n"
                            f"Следующие заказы из удаляемого группового раскроя нужно будет раскроить заново "
                            f"(их статус раскроя вернется в КРАСНЫЙ):\n"
                            + "\n".join(details_lines)
                            + "\n\nУдалить старый раскрой, сбросить статус указанных заказов и сохранить новый раскрой?"
                        )
                    else:
                        warn_msg = (
                            f"⚠ ВНИМАНИЕ! Заказ(ы) {', '.join(already_cut_zaks)} уже были раскроены "
                            f"(Раскрой № {', '.join(map(str, old_raskroi_nums))}).\n\n"
                            f"Старый раскрой № {', '.join(map(str, old_raskroi_nums))} будет УДАЛЕН из базы RASKROI "
                            f"и вместо него будет записан новый раскрой.\n\n"
                            f"Продолжить сохранение?"
                        )

                    confirm = messagebox.askyesno("Подтверждение перезаписи раскроя", warn_msg, parent=self)
                    if not confirm:
                        conn.close()
                        return

                    ph_rnums = ", ".join(["%s"] * len(old_raskroi_nums))
                    cur.execute(
                        f"DELETE FROM `{SRC_DB}`.`RASKROI` WHERE `RASKROI_NUM` IN ({ph_rnums})",
                        tuple(old_raskroi_nums)
                    )
                else:
                    cur.execute(
                        f"DELETE FROM `{SRC_DB}`.`RASKROI` WHERE `ZAKNUM` IN ({ph_zaks})",
                        tuple(current_zaks_set)
                    )

                # Привязываем номер раскроя к Заявке № (если указана явно или едина в LIST1)
                raskroi_num = None
                if self.forced_raskroi_num is not None and int(self.forced_raskroi_num) not in (0, 999):
                    raskroi_num = int(self.forced_raskroi_num)
                else:
                    try:
                        cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                        l1_cols = [r['Field'] for r in cur.fetchall()]
                        l1_map = {c.strip().lower(): c for c in l1_cols}
                        c_zak = l1_map.get('заказчи') or l1_map.get('заказчик')
                        c_zay = l1_map.get('заявка')
                        if c_zak and c_zay:
                            cur.execute(
                                f"SELECT DISTINCT `{c_zay}` AS ZAY FROM `{SRC_DB}`.`LIST1` "
                                f"WHERE `{c_zak}` IN ({ph_zaks}) AND `{c_zay}` IS NOT NULL",
                                tuple(current_zaks_set),
                            )
                            z_nums = []
                            for r_z in cur.fetchall():
                                zs = clean_str(r_z.get('ZAY'))
                                if zs.endswith('.0'):
                                    zs = zs[:-2]
                                if zs.isdigit() and int(zs) not in (0, 999):
                                    z_nums.append(int(zs))
                            z_nums = sorted(set(z_nums))
                            if len(z_nums) == 1:
                                raskroi_num = z_nums[0]
                    except Exception:
                        pass

                if raskroi_num is None:
                    cur.execute(f"SELECT COALESCE(MAX(`RASKROI_NUM`), 0) + 1 AS next_num FROM `{SRC_DB}`.`RASKROI`")
                    raskroi_num = int(cur.fetchone()['next_num'])
                else:
                    cur.execute(f"DELETE FROM `{SRC_DB}`.`RASKROI` WHERE `RASKROI_NUM` = %s", (raskroi_num,))

                insert_sql = f"""
                    INSERT INTO `{SRC_DB}`.`RASKROI` (
                        `RASKROI_NUM`, `METHOD_ID`, `METHOD_NAME`,
                        `ZAKNUM`, `KONNUM`, `KONID`,
                        `PROFILTYPE`, `MATART`, `MATNAME`, `MATCOLOR`, `PAIRED_MODE`,
                        `BAR_INDEX`, `BAR_MULTIPLIER`, `BAR_LENGTH`, `REM_MM`, `IS_SCRAP`, `SAW_WASTE_MM`,
                        `CODE_DETAL`, `PART_LENGTH`, `ANGLE_L`, `ANGLE_R`,
                        `ELEMID`, `OBJID`, `RAMAID`, `BARCODE`, `WORKS_JSON`
                    ) VALUES (
                        %s, %s, %s,
                        %s, %s, %s,
                        %s, %s, %s, %s, %s,
                        %s, %s, %s, %s, %s, %s,
                        %s, %s, %s, %s,
                        %s, %s, %s, %s, %s
                    )
                """

                rows_to_insert = []
                global_bar_idx = 0

                for grp in active_groups:
                    ptype = grp['ptype']
                    matart = grp['matart']
                    matname = grp['matname']
                    matcolor = grp['matcolor']
                    is_paired = 1 if grp.get('paired_mode') else 0

                    for bar in grp['bars']:
                        global_bar_idx += 1
                        mult = int(bar['bar_multiplier'])
                        bar_len = float(bar['bar_length'])
                        rem_mm = float(bar['rem_mm'])
                        is_scrap = 1 if bar['is_scrap'] else 0
                        saw_waste = float(bar['one_bar_saw_waste_mm'])

                        for part in bar['parts']:
                            if part.get('_is_pair') and part.get('_pair_items'):
                                phys_parts = list(part['_pair_items'])
                            else:
                                phys_parts = [part]

                            for pp in phys_parts:
                                works_payload = {
                                    'W0301': pp.get('w0301_list', []),
                                    '1901': pp.get('work_1901')
                                }
                                works_json = json.dumps(works_payload, ensure_ascii=False)

                                rows_to_insert.append((
                                    raskroi_num,
                                    m_id,
                                    m_title,
                                    str(pp.get('ZAKNUM') or '').strip(),
                                    pp.get('KONNUM'),
                                    pp.get('KONID'),
                                    ptype,
                                    matart,
                                    matname,
                                    matcolor,
                                    is_paired,
                                    global_bar_idx,
                                    mult,
                                    bar_len,
                                    rem_mm,
                                    is_scrap,
                                    saw_waste,
                                    str(pp.get('CODE_DETAL') or '').strip(),
                                    float(pp.get('LENGTH') or 0.0),
                                    int(pp.get('_ang_l_int', 45)),
                                    int(pp.get('_ang_r_int', 45)),
                                    pp.get('ELEMID'),
                                    pp.get('OBJID'),
                                    pp.get('RAMAID'),
                                    str(pp.get('BARCODE') or '').strip(),
                                    works_json
                                ))

                if rows_to_insert:
                    cur.executemany(insert_sql, rows_to_insert)

                if bump_sync_state is not None:
                    bump_sync_state(["RASKROI", "ORDERS", "SVOD"], note=f"Сохранён раскрой по Заявке № {raskroi_num}", conn=conn)

                conn.commit()
            conn.close()

            self.saved_raskroi_num = raskroi_num
            self.forced_raskroi_num = raskroi_num
            self.reload_zayavki_list(select_zay_num=raskroi_num, trigger_load=False)
            self._check_orders_cut_status_in_db(self.current_zaknums)
            self._update_order_status_label()

            if self.on_raskroi_saved:
                self.on_raskroi_saved(self.current_zaknums, raskroi_num, sorted(all_orphaned_zaks))

            orphan_info = (
                f"\n⚠ Сброшен статус раскроя (требуется перераскрой) для заказов: {', '.join(sorted(all_orphaned_zaks))}"
                if all_orphaned_zaks else ""
            )
            messagebox.showinfo(
                "Раскрой сохранен",
                f"✅ Раскрой успешно сохранен в базу {SRC_DB}.RASKROI!\n\n"
                f"Присвоен единый номер раскроя: № {raskroi_num}\n"
                f"Заказов в раскрое: {len(self.current_zaknums)} шт. ({', '.join(self.current_zaknums[:6])})\n"
                f"Записано деталей в RASKROI: {len(rows_to_insert)} шт.\n"
                f"Статус «Создан раскрой» переведен в ЗЕЛЕНЫЙ.{orphan_info}"
            )
        except Exception as e:
            messagebox.showerror("Ошибка сохранения раскроя", f"Не удалось сохранить раскрой в {SRC_DB}.RASKROI:\n{e}")