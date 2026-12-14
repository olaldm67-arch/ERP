# -*- coding: utf-8 -*-
"""
Модуль 20: auth_users.py (Версия 7.0 — раздел «ЗП» после «ЦЕХ», актуализация прав и миграция ERP_USERS)
Разграничение прав пользователей ERP:
  - Таблица MySQL CCALC.ERP_USERS (7 базовых ролей из 'роли.xlsx', пароль по умолчанию пустой)
  - Хеширование паролей (SHA-256 с солью; пустой пароль хранится как '')
  - Окно авторизации при входе (LoginDialog)
  - Окно управления пользователями (UsersAdminDialog — доступно только Администратору)
  - Универсальное применение режима «Только просмотр» (apply_readonly_mode) к экранам ERP
"""

import hashlib
import hmac
import json
import secrets
from dataclasses import dataclass, field
import tkinter as tk
from tkinter import ttk, messagebox

from config_db import SRC_DB, clean_str, connect_db

ALL_SECTIONS = [
    "Заказы",
    "Добавление данных",
    "Сводная",
    "Учет",
    "Раскрой",
    "Раскрой стекла",
    "Задания в цех",
    "ЧПУ",
    "ЦЕХ",
    "ЗП",
    "О программе",
]

# Начальные 7 пользователей из файла 'роли.xlsx' (пароль по умолчанию пустой "")
DEFAULT_USERS: list[tuple[str, bool, bool, dict[str, bool]]] = [
    ("Админ", True, False, {
        "Заказы": True, "Добавление данных": True, "Сводная": True, "Учет": True,
        "Раскрой": True, "Раскрой стекла": True, "Задания в цех": True,
        "ЧПУ": True, "ЦЕХ": True, "ЗП": True, "О программе": True,
    }),
    ("Подготовка производства", False, False, {
        "Заказы": True, "Добавление данных": True, "Сводная": True, "Учет": False,
        "Раскрой": True, "Раскрой стекла": True, "Задания в цех": True,
        "ЧПУ": True, "ЦЕХ": True, "ЗП": False, "О программе": False,
    }),
    ("Учет", False, False, {
        "Заказы": True, "Добавление данных": False, "Сводная": True, "Учет": True,
        "Раскрой": True, "Раскрой стекла": False, "Задания в цех": False,
        "ЧПУ": False, "ЦЕХ": False, "ЗП": True, "О программе": False,
    }),
    ("Логистика", False, False, {
        "Заказы": True, "Добавление данных": False, "Сводная": True, "Учет": True,
        "Раскрой": True, "Раскрой стекла": True, "Задания в цех": True,
        "ЧПУ": False, "ЦЕХ": True, "ЗП": False, "О программе": False,
    }),
    ("Отгрузка", False, True, {
        "Заказы": False, "Добавление данных": False, "Сводная": False, "Учет": False,
        "Раскрой": False, "Раскрой стекла": False, "Задания в цех": False,
        "ЧПУ": False, "ЦЕХ": True, "ЗП": False, "О программе": False,
    }),
    ("Начальник Производства", False, False, {
        "Заказы": True, "Добавление данных": True, "Сводная": True, "Учет": True,
        "Раскрой": True, "Раскрой стекла": True, "Задания в цех": True,
        "ЧПУ": True, "ЦЕХ": True, "ЗП": True, "О программе": False,
    }),
    ("Руководство", False, True, {
        "Заказы": True, "Добавление данных": False, "Сводная": True, "Учет": True,
        "Раскрой": True, "Раскрой стекла": True, "Задания в цех": True,
        "ЧПУ": True, "ЦЕХ": True, "ЗП": True, "О программе": True,
    }),
]


@dataclass
class UserAccount:
    id: int
    username: str
    password_hash: str
    is_admin: bool
    read_only: bool
    is_active: bool = True
    permissions: dict[str, bool] = field(default_factory=dict)

    def can_access(self, section_name: str) -> bool:
        if self.is_admin:
            return True
        if section_name in ("Заказы", "Выбор"):
            return bool(self.permissions.get("Заказы", False) or self.permissions.get("Выбор", False))
        if section_name in ("Учет", "Наличие из 1С", "Выгрузка в 1С"):
            return bool(
                self.permissions.get("Учет", False)
                or self.permissions.get("Наличие из 1С", False)
                or self.permissions.get("Выгрузка в 1С", False)
            )
        return bool(self.permissions.get(section_name, False))

    def has_password(self) -> bool:
        return bool(self.password_hash)


def hash_password(plain: str) -> str:
    """Пустой пароль хранится как '', непустой — sha256$<salt>$<hex>."""
    p = str(plain or "")
    if p == "":
        return ""
    salt = secrets.token_hex(8)
    digest = hashlib.sha256((salt + p).encode("utf-8")).hexdigest()
    return f"sha256${salt}${digest}"


def verify_password(plain: str, stored_hash: str) -> bool:
    p = str(plain or "")
    h = str(stored_hash or "")
    if h == "":
        return p == ""
    if h.startswith("sha256$"):
        parts = h.split("$", 2)
        if len(parts) == 3:
            salt, expected = parts[1], parts[2]
            actual = hashlib.sha256((salt + p).encode("utf-8")).hexdigest()
            return hmac.compare_digest(actual, expected)
    return hmac.compare_digest(p, h)


# ==============================================================================
# РАБОТА С ТАБЛИЦЕЙ CCALC.ERP_USERS
# ==============================================================================
def ensure_users_table() -> None:
    """Создает таблицу CCALC.ERP_USERS и наполняет ее 7 ролями по умолчанию (если пусто/отсутствуют)."""
    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        cur.execute(
            f"""
            CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`ERP_USERS` (
                `id`               INT AUTO_INCREMENT PRIMARY KEY,
                `username`         VARCHAR(100) NOT NULL UNIQUE,
                `password_hash`    VARCHAR(128) NOT NULL DEFAULT '',
                `is_admin`         TINYINT(1)   NOT NULL DEFAULT 0,
                `read_only`        TINYINT(1)   NOT NULL DEFAULT 0,
                `permissions_json` TEXT         NOT NULL,
                `is_active`        TINYINT(1)   NOT NULL DEFAULT 1,
                `created_at`       DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """
        )

        # Заполняем стартовыми пользователями только если таблица пустая
        # (чтобы удаленный администратором пользователь не возвращался при перезапуске)
        cur.execute(f"SELECT COUNT(*) FROM `{SRC_DB}`.`ERP_USERS`")
        cnt = int(cur.fetchone()[0] or 0)
        if cnt == 0:
            rows = [
                (uname, "", int(is_adm), int(ro), json.dumps(perms, ensure_ascii=False), 1)
                for uname, is_adm, ro, perms in DEFAULT_USERS
            ]
            cur.executemany(
                f"""
                INSERT IGNORE INTO `{SRC_DB}`.`ERP_USERS`
                (`username`, `password_hash`, `is_admin`, `read_only`, `permissions_json`, `is_active`)
                VALUES (%s, %s, %s, %s, %s, %s)
                """,
                rows,
            )
        else:
            # Актуализация прав у существующих пользователей при добавлении новых разделов («Учет», «ЗП»):
            # переносим устаревшие ключи («Выбор», «Наличие из 1С», «Выгрузка в 1С») и однократно
            # проставляем «ЗП» для базовых ролей, не затирая ручные настройки Администратора.
            default_zp_by_role = {
                uname.lower(): bool(perms.get("ЗП", False))
                for uname, _adm, _ro, perms in DEFAULT_USERS
            }
            cur.execute(f"SELECT `id`, `username`, `is_admin`, `permissions_json` FROM `{SRC_DB}`.`ERP_USERS`")
            for uid, uname_raw, is_adm_raw, raw_json in cur.fetchall():
                is_adm = bool(is_adm_raw)
                try:
                    raw_dict = json.loads(raw_json or "{}")
                    if not isinstance(raw_dict, dict):
                        raw_dict = {}
                except Exception:
                    raw_dict = {}

                has_legacy = any(k in raw_dict for k in ("Выбор", "Наличие из 1С", "Выгрузка в 1С"))
                missing_zp = ("ЗП" not in raw_dict)
                if not has_legacy and not missing_zp:
                    continue

                norm_perms = _parse_permissions_json(raw_json, is_adm)
                if missing_zp:
                    norm_perms["ЗП"] = True if is_adm else default_zp_by_role.get(clean_str(uname_raw).lower(), False)

                cur.execute(
                    f"UPDATE `{SRC_DB}`.`ERP_USERS` SET `permissions_json` = %s WHERE `id` = %s",
                    (json.dumps(norm_perms, ensure_ascii=False), int(uid)),
                )
        conn.commit()
    finally:
        cur.close()
        conn.close()


def _parse_permissions_json(raw_json: str, is_admin: bool) -> dict[str, bool]:
    if is_admin:
        return {s: True for s in ALL_SECTIONS}
    try:
        data = json.loads(raw_json or "{}")
        if not isinstance(data, dict):
            data = {}
    except Exception:
        data = {}
    res: dict[str, bool] = {}
    for s in ALL_SECTIONS:
        if s == "Заказы":
            res[s] = bool(data.get("Заказы", False) or data.get("Выбор", False))
        elif s == "Учет":
            res[s] = bool(
                data.get("Учет", False)
                or data.get("Наличие из 1С", False)
                or data.get("Выгрузка в 1С", False)
            )
        else:
            res[s] = bool(data.get(s, False))
    return res


def load_users(only_active: bool = False) -> list[UserAccount]:
    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        where_sql = "WHERE `is_active` = 1" if only_active else ""
        cur.execute(
            f"""
            SELECT `id`, `username`, `password_hash`, `is_admin`, `read_only`, `permissions_json`, `is_active`
            FROM `{SRC_DB}`.`ERP_USERS`
            {where_sql}
            ORDER BY `id` ASC
            """
        )
        users: list[UserAccount] = []
        for r in cur.fetchall():
            is_adm = bool(r[3])
            users.append(
                UserAccount(
                    id=int(r[0]),
                    username=clean_str(r[1]),
                    password_hash=str(r[2] or ""),
                    is_admin=is_adm,
                    read_only=False if is_adm else bool(r[4]),
                    is_active=bool(r[6]),
                    permissions=_parse_permissions_json(str(r[5] or "{}"), is_adm),
                )
            )
        return users
    finally:
        cur.close()
        conn.close()


def create_user(
    username: str,
    plain_password: str,
    is_admin: bool,
    read_only: bool,
    permissions: dict[str, bool],
    is_active: bool = True,
) -> int:
    uname = username.strip()
    if not uname:
        raise ValueError("Имя пользователя не может быть пустым.")
    perms_clean = {s: (True if is_admin else bool(permissions.get(s, False))) for s in ALL_SECTIONS}
    pw_hash = hash_password(plain_password)

    conn = connect_db(SRC_DB)
    cur = conn.cursor()
    try:
        cur.execute(
            f"""
            INSERT INTO `{SRC_DB}`.`ERP_USERS`
            (`username`, `password_hash`, `is_admin`, `read_only`, `permissions_json`, `is_active`)
            VALUES (%s, %s, %s, %s, %s, %s)
            """,
            (
                uname,
                pw_hash,
                int(is_admin),
                0 if is_admin else int(read_only),
                json.dumps(perms_clean, ensure_ascii=False),
                int(is_active),
            ),
        )
        new_id = int(cur.lastrowid)
        conn.commit()
        return new_id
    finally:
        cur.close()
        conn.close()


def update_user(
    user_id: int,
    username: str,
    is_admin: bool,
    read_only: bool,
    permissions: dict[str, bool],
    is_active: bool,
    new_password: str | None = None,
    clear_password: bool = False,
) -> None:
    """
    Обновляет пользователя.
    Пароль меняется только если clear_password=True (сброс в пустой)
    либо new_password is not None и не пуст.
    """
    uname = username.strip()
    if not uname:
        raise ValueError("Имя пользователя не может быть пустым.")
    perms_clean = {s: (True if is_admin else bool(permissions.get(s, False))) for s in ALL_SECTIONS}

    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        # Защита от снятия последнего активного администратора
        if not (is_admin and is_active):
            cur.execute(
                f"SELECT COUNT(*) FROM `{SRC_DB}`.`ERP_USERS` WHERE `is_admin` = 1 AND `is_active` = 1 AND `id` <> %s",
                (int(user_id),),
            )
            if int(cur.fetchone()[0] or 0) == 0:
                raise ValueError("Нельзя отключить или лишить прав последнего активного Администратора.")

        if clear_password:
            pw_sql = ", `password_hash` = ''"
            pw_params: list = []
        elif new_password:
            pw_sql = ", `password_hash` = %s"
            pw_params = [hash_password(new_password)]
        else:
            pw_sql = ""
            pw_params = []

        cur.execute(
            f"""
            UPDATE `{SRC_DB}`.`ERP_USERS`
            SET `username` = %s,
                `is_admin` = %s,
                `read_only` = %s,
                `permissions_json` = %s,
                `is_active` = %s
                {pw_sql}
            WHERE `id` = %s
            """,
            tuple(
                [
                    uname,
                    int(is_admin),
                    0 if is_admin else int(read_only),
                    json.dumps(perms_clean, ensure_ascii=False),
                    int(is_active),
                ]
                + pw_params
                + [int(user_id)]
            ),
        )
        conn.commit()
    finally:
        cur.close()
        conn.close()


def delete_user(user_id: int, current_user_id: int | None = None) -> None:
    if current_user_id is not None and int(user_id) == int(current_user_id):
        raise ValueError("Нельзя удалить текущего авторизованного пользователя.")

    conn = connect_db(SRC_DB)
    cur = conn.cursor(buffered=True)
    try:
        cur.execute(
            f"SELECT `is_admin` FROM `{SRC_DB}`.`ERP_USERS` WHERE `id` = %s",
            (int(user_id),),
        )
        row = cur.fetchone()
        if not row:
            return
        if bool(row[0]):
            cur.execute(
                f"SELECT COUNT(*) FROM `{SRC_DB}`.`ERP_USERS` WHERE `is_admin` = 1 AND `is_active` = 1 AND `id` <> %s",
                (int(user_id),),
            )
            if int(cur.fetchone()[0] or 0) == 0:
                raise ValueError("Нельзя удалить последнего активного Администратора.")

        cur.execute(f"DELETE FROM `{SRC_DB}`.`ERP_USERS` WHERE `id` = %s", (int(user_id),))
        conn.commit()
    finally:
        cur.close()
        conn.close()


# ==============================================================================
# УНИВЕРСАЛЬНЫЙ РЕЖИМ «ТОЛЬКО ПРОСМОТР» ДЛЯ ЭКРАНОВ ERP
# ==============================================================================
_MUTATING_BUTTON_KEYWORDS = (
    "сохранить",
    "исправить",
    "добавить",
    "редактировать",
    "редактирование формул",
    "удалить",
    "параметры",
    "макет",
    "на стол чпу",
    "выгрузить",
    "экспорт чпу",
    "сформировать чпу",
    "импорт",
    "запустить",
    "синхрониз",
    "присвоить",
    "снять зп",
    "пересчитать",
    "сбросить к умолчаниям",
)

_SAFE_BUTTON_KEYWORDS = (
    "сохранить pdf",
    "💾 pdf",
    "экспорт в csv",
    "печать",
    "обновить",
    "выбор",
    "открыть",
)


def _is_mutating_button_text(text: str) -> bool:
    low = str(text or "").strip().lower()
    if not low:
        return False
    if any(safe in low for safe in _SAFE_BUTTON_KEYWORDS):
        return False
    return any(kw in low for kw in _MUTATING_BUTTON_KEYWORDS)


def apply_readonly_mode(container: tk.Misc, read_only: bool) -> None:
    """
    Рекурсивно отключает кнопки записи/модификации данных внутри экрана при read_only=True
    и восстанавливает их исходное состояние при read_only=False (например, при смене пользователя).
    """
    if hasattr(container, "set_readonly") and callable(getattr(container, "set_readonly")):
        try:
            container.set_readonly(bool(read_only))
        except Exception:
            pass
    for child in container.winfo_children():
        if isinstance(child, (tk.Button, ttk.Button)):
            try:
                txt = str(child.cget("text") or "")
            except tk.TclError:
                txt = ""
            if _is_mutating_button_text(txt):
                if read_only:
                    if not hasattr(child, "_erp_ro_saved_state"):
                        try:
                            st = str(child.cget("state"))
                        except tk.TclError:
                            st = "normal"
                        child._erp_ro_saved_state = st
                    try:
                        child.configure(state=tk.DISABLED)
                    except tk.TclError:
                        pass
                else:
                    if hasattr(child, "_erp_ro_saved_state"):
                        try:
                            child.configure(state=child._erp_ro_saved_state)
                        except tk.TclError:
                            pass
                        delattr(child, "_erp_ro_saved_state")
        else:
            apply_readonly_mode(child, read_only)


# ==============================================================================
# ОКНО ВХОДА (ВЫБОР ПОЛЬЗОВАТЕЛЯ + ПАРОЛЬ)
# ==============================================================================
class LoginDialog(tk.Toplevel):
    """Модальное окно авторизации при запуске и смене пользователя."""

    def __init__(self, parent: tk.Misc, preselect_username: str | None = None, allow_cancel: bool = True) -> None:
        super().__init__(parent)
        self.title("Вход в систему — Управление производством ERP")
        self.geometry("430x230")
        self.resizable(False, False)
        self.result_user: UserAccount | None = None
        self.users: list[UserAccount] = []
        self._user_by_name: dict[str, UserAccount] = {}

        # Центрирование окна на экране
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        x = max(0, (sw - 430) // 2)
        y = max(0, (sh - 230) // 2)
        self.geometry(f"430x230+{x}+{y}")

        self.protocol("WM_DELETE_WINDOW", self._on_cancel)
        self.grab_set()
        self.attributes("-topmost", True)
        self.after(200, lambda: self.attributes("-topmost", False))

        self._load_users()
        self._build_ui(preselect_username, allow_cancel)

    def _load_users(self) -> None:
        ensure_users_table()
        self.users = load_users(only_active=True)
        self._user_by_name = {u.username: u for u in self.users}

    def _build_ui(self, preselect_username: str | None, allow_cancel: bool) -> None:
        hdr = tk.Frame(self, bg="#0f172a", padx=14, pady=10)
        hdr.pack(fill=tk.X)
        tk.Label(
            hdr, text="Авторизация пользователя",
            bg="#0f172a", fg="#ffffff", font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w")

        frm = ttk.Frame(self, padding=16)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(frm, text="Пользователь:", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=6, padx=(0, 10))
        names = [u.username for u in self.users]
        default_name = preselect_username if preselect_username in self._user_by_name else (names[0] if names else "")
        self.v_user = tk.StringVar(value=default_name)
        self.cb_user = ttk.Combobox(frm, textvariable=self.v_user, values=names, state="readonly", font=("Segoe UI", 10))
        self.cb_user.grid(row=0, column=1, sticky="ew", pady=6)

        ttk.Label(frm, text="Пароль:", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=6, padx=(0, 10))
        self.v_pass = tk.StringVar(value="")
        self.ent_pass = ttk.Entry(frm, textvariable=self.v_pass, show="•", font=("Segoe UI", 10))
        self.ent_pass.grid(row=1, column=1, sticky="ew", pady=6)
        self.ent_pass.bind("<Return>", lambda _e: self._on_login())
        self.cb_user.bind("<Return>", lambda _e: self._on_login())

        self.lbl_err = ttk.Label(frm, text="", foreground="#b91c1c", font=("Segoe UI", 8, "bold"))
        self.lbl_err.grid(row=2, column=0, columnspan=2, sticky="w", pady=(2, 6))

        btns = ttk.Frame(frm)
        btns.grid(row=3, column=0, columnspan=2, sticky="e", pady=(6, 0))
        if allow_cancel:
            ttk.Button(btns, text="Отмена", command=self._on_cancel).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Войти", command=self._on_login).pack(side=tk.RIGHT)

        self.ent_pass.focus_set()

    def _on_login(self) -> None:
        uname = self.v_user.get().strip()
        user = self._user_by_name.get(uname)
        if not user:
            self.lbl_err.config(text="Выберите пользователя из списка.")
            return
        pwd = self.v_pass.get()
        if not verify_password(pwd, user.password_hash):
            self.lbl_err.config(text="Неверный пароль. Попробуйте еще раз.")
            self.v_pass.set("")
            self.ent_pass.focus_set()
            return
        self.result_user = user
        self.destroy()

    def _on_cancel(self) -> None:
        self.result_user = None
        self.destroy()


# ==============================================================================
# ОКНО УПРАВЛЕНИЯ ПОЛЬЗОВАТЕЛЯМИ (ТОЛЬКО ДЛЯ АДМИНИСТРАТОРА)
# ==============================================================================
class UsersAdminDialog(tk.Toplevel):
    """Редактор таблицы CCALC.ERP_USERS (добавление, права, пароли, удаление — только Админ)."""

    def __init__(self, parent: tk.Misc, current_user: UserAccount, on_users_changed=None) -> None:
        super().__init__(parent)
        if not current_user.is_admin:
            messagebox.showerror("Доступ запрещен", "Редактирование пользователей доступно только Администратору.", parent=parent)
            self.destroy()
            return

        self.title("Управление пользователями и правами доступа (CCALC.ERP_USERS)")
        self.geometry("1120x680")
        self.minsize(960, 560)
        self.transient(parent.winfo_toplevel())
        self.grab_set()

        self.current_user = current_user
        self.on_users_changed = on_users_changed
        self.users_by_id: dict[int, UserAccount] = {}
        self._editing_user_id: int | None = None

        self._build_ui()
        self._reload_table()

    def _build_ui(self) -> None:
        # 1. Верхняя таблица пользователей
        tbl_box = ttk.LabelFrame(self, text="Список пользователей", padding=6)
        tbl_box.pack(fill=tk.BOTH, expand=True, padx=8, pady=(8, 4))

        cols = ("id", "username", "admin", "ro", "pwd", "active", "sections")
        self.tv = ttk.Treeview(tbl_box, columns=cols, show="headings", selectmode="browse", height=10)
        for cid, title, w, anc in (
            ("id",       "ID",             40, "center"),
            ("username", "Пользователь",  190, "w"),
            ("admin",    "Админ",          60, "center"),
            ("ro",       "Только просм.",  95, "center"),
            ("pwd",      "Пароль",         85, "center"),
            ("active",   "Активен",        68, "center"),
            ("sections", "Доступные разделы", 520, "w"),
        ):
            self.tv.heading(cid, text=title)
            self.tv.column(cid, width=w, anchor=anc, stretch=(cid == "sections"))

        self.tv.tag_configure("inactive", foreground="#94a3b8")
        self.tv.tag_configure("admin", foreground="#1d4ed8")
        sb_y = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb_y.set)
        self.tv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tv.bind("<<TreeviewSelect>>", self._on_select)

        # 2. Форма редактирования / создания пользователя
        edit_box = ttk.LabelFrame(self, text="Параметры выбранного / нового пользователя", padding=10)
        edit_box.pack(fill=tk.X, padx=8, pady=(4, 8))

        r1 = ttk.Frame(edit_box)
        r1.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(r1, text="Имя пользователя:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.v_uname = tk.StringVar()
        self.ent_uname = ttk.Entry(r1, textvariable=self.v_uname, width=28)
        self.ent_uname.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Label(r1, text="Новый пароль:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        self.v_new_pwd = tk.StringVar()
        self.ent_pwd = ttk.Entry(r1, textvariable=self.v_new_pwd, show="•", width=18)
        self.ent_pwd.pack(side=tk.LEFT, padx=(0, 3))

        self._pwd_visible = False
        ttk.Button(r1, text="👁", width=3, command=self._toggle_pwd_eye).pack(side=tk.LEFT, padx=(0, 8))

        self.v_clear_pwd = tk.BooleanVar(value=False)
        ttk.Checkbutton(r1, text="Сбросить пароль (пустой)", variable=self.v_clear_pwd).pack(side=tk.LEFT, padx=(0, 8))

        r2 = ttk.Frame(edit_box)
        r2.pack(fill=tk.X, pady=(0, 8))

        self.v_is_admin = tk.BooleanVar(value=False)
        self.v_read_only = tk.BooleanVar(value=False)
        self.v_is_active = tk.BooleanVar(value=True)

        ttk.Checkbutton(
            r2, text="Администратор (все разделы + управление пользователями)",
            variable=self.v_is_admin, command=self._on_admin_toggled,
        ).pack(side=tk.LEFT, padx=(0, 14))
        self.chk_ro = ttk.Checkbutton(r2, text="ФЛАГ только просмотр", variable=self.v_read_only)
        self.chk_ro.pack(side=tk.LEFT, padx=(0, 14))
        ttk.Checkbutton(r2, text="Активен", variable=self.v_is_active).pack(side=tk.LEFT)

        # Сетка чекбоксов прав по всем 11 разделам
        perms_box = ttk.LabelFrame(edit_box, text="Доступ к разделам программы", padding=8)
        perms_box.pack(fill=tk.X, pady=(0, 8))

        self.perm_vars: dict[str, tk.BooleanVar] = {}
        self.perm_checks: dict[str, ttk.Checkbutton] = {}
        cols_per_row = 4
        for idx, sec in enumerate(ALL_SECTIONS):
            var = tk.BooleanVar(value=False)
            chk = ttk.Checkbutton(perms_box, text=sec, variable=var)
            chk.grid(row=idx // cols_per_row, column=idx % cols_per_row, sticky="w", padx=10, pady=3)
            self.perm_vars[sec] = var
            self.perm_checks[sec] = chk

        p_btns = ttk.Frame(perms_box)
        p_btns.grid(row=(len(ALL_SECTIONS) + cols_per_row - 1) // cols_per_row, column=0, columnspan=cols_per_row, sticky="w", pady=(6, 0))
        ttk.Button(p_btns, text="Выбрать все разделы", command=lambda: self._set_all_perms(True)).pack(side=tk.LEFT, padx=(8, 4))
        ttk.Button(p_btns, text="Снять все разделы", command=lambda: self._set_all_perms(False)).pack(side=tk.LEFT, padx=4)

        # Нижняя панель действий
        act = ttk.Frame(edit_box)
        act.pack(fill=tk.X)
        ttk.Label(
            act,
            text="💡 Если поле «Новый пароль» оставить пустым при редактировании — текущий пароль сохранится.",
            foreground="#475569", font=("Segoe UI", 8, "italic"),
        ).pack(side=tk.LEFT)

        ttk.Button(act, text="Закрыть", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(act, text="💾 Сохранить", command=self._on_save).pack(side=tk.RIGHT, padx=4)
        ttk.Button(act, text="🗑 Удалить", command=self._on_delete).pack(side=tk.RIGHT, padx=4)
        ttk.Button(act, text="➕ Новый пользователь", command=self._on_new).pack(side=tk.RIGHT, padx=4)

    def _toggle_pwd_eye(self) -> None:
        self._pwd_visible = not self._pwd_visible
        self.ent_pwd.configure(show="" if self._pwd_visible else "•")

    def _set_all_perms(self, val: bool) -> None:
        for v in self.perm_vars.values():
            v.set(val)

    def _on_admin_toggled(self) -> None:
        is_adm = self.v_is_admin.get()
        if is_adm:
            self.v_read_only.set(False)
            self._set_all_perms(True)
        state = tk.DISABLED if is_adm else tk.NORMAL
        self.chk_ro.configure(state=state)
        for chk in self.perm_checks.values():
            chk.configure(state=state)

    def _reload_table(self, select_id: int | None = None) -> None:
        users = load_users(only_active=False)
        self.users_by_id = {u.id: u for u in users}
        self.tv.delete(*self.tv.get_children())

        for u in users:
            allowed = [s for s in ALL_SECTIONS if u.can_access(s)]
            sec_str = "ВСЕ РАЗДЕЛЫ" if len(allowed) == len(ALL_SECTIONS) else (", ".join(allowed) or "—")
            tags = []
            if not u.is_active:
                tags.append("inactive")
            elif u.is_admin:
                tags.append("admin")
            self.tv.insert(
                "", tk.END, iid=str(u.id), tags=tuple(tags),
                values=(
                    u.id,
                    u.username,
                    "Да" if u.is_admin else "Нет",
                    "Да" if u.read_only else "Нет",
                    "Задан" if u.has_password() else "Пустой",
                    "Да" if u.is_active else "Нет",
                    sec_str,
                ),
            )

        if select_id is not None and self.tv.exists(str(select_id)):
            self.tv.selection_set(str(select_id))
            self.tv.see(str(select_id))
            self._on_select()
        else:
            children = self.tv.get_children()
            if children:
                self.tv.selection_set(children[0])
                self._on_select()

    def _on_select(self, _evt=None) -> None:
        sel = self.tv.selection()
        if not sel:
            return
        u = self.users_by_id.get(int(sel[0]))
        if not u:
            return
        self._editing_user_id = u.id
        self.v_uname.set(u.username)
        self.v_new_pwd.set("")
        self.v_clear_pwd.set(False)
        self.v_is_admin.set(u.is_admin)
        self.v_read_only.set(u.read_only)
        self.v_is_active.set(u.is_active)
        for sec, var in self.perm_vars.items():
            var.set(u.can_access(sec))
        self._on_admin_toggled()

    def _on_new(self) -> None:
        self._editing_user_id = None
        self.tv.selection_remove(self.tv.selection())
        self.v_uname.set("")
        self.v_new_pwd.set("")
        self.v_clear_pwd.set(False)
        self.v_is_admin.set(False)
        self.v_read_only.set(False)
        self.v_is_active.set(True)
        self._set_all_perms(False)
        self.perm_vars["Заказы"].set(True)
        self._on_admin_toggled()
        self.ent_uname.focus_set()

    def _on_save(self) -> None:
        uname = self.v_uname.get().strip()
        if not uname:
            messagebox.showwarning("Имя пользователя", "Введите имя пользователя.", parent=self)
            self.ent_uname.focus_set()
            return

        is_adm = self.v_is_admin.get()
        ro = self.v_read_only.get()
        is_act = self.v_is_active.get()
        perms = {s: v.get() for s, v in self.perm_vars.items()}
        new_pwd = self.v_new_pwd.get()
        clr_pwd = self.v_clear_pwd.get()

        try:
            if self._editing_user_id is None:
                uid = create_user(
                    username=uname,
                    plain_password="" if clr_pwd else new_pwd,
                    is_admin=is_adm,
                    read_only=ro,
                    permissions=perms,
                    is_active=is_act,
                )
                self._editing_user_id = uid
            else:
                update_user(
                    user_id=self._editing_user_id,
                    username=uname,
                    is_admin=is_adm,
                    read_only=ro,
                    permissions=perms,
                    is_active=is_act,
                    new_password=new_pwd if new_pwd else None,
                    clear_password=clr_pwd,
                )
        except Exception as exc:
            messagebox.showerror("Ошибка сохранения", str(exc), parent=self)
            return

        self._reload_table(select_id=self._editing_user_id)
        if self.on_users_changed:
            self.on_users_changed()

    def _on_delete(self) -> None:
        if self._editing_user_id is None:
            messagebox.showinfo("Удаление", "Выберите пользователя в таблице.", parent=self)
            return
        u = self.users_by_id.get(self._editing_user_id)
        if not u:
            return
        if not messagebox.askyesno("Подтверждение", f"Удалить пользователя «{u.username}»?", parent=self):
            return
        try:
            delete_user(u.id, current_user_id=self.current_user.id)
        except Exception as exc:
            messagebox.showerror("Ошибка удаления", str(exc), parent=self)
            return

        self._editing_user_id = None
        self._reload_table()
        if self.on_users_changed:
            self.on_users_changed()