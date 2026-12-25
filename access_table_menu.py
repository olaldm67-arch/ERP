# -*- coding: utf-8 -*-
"""
Модуль 29: access_table_menu.py (Версия 1.3 — накопительная фильтрация merge_column_filter и составные условия И/ИЛИ)
Универсальное контекстное меню фильтрации, сортировки и показа эскизов в стиле MS Access
для таблиц ERP (Заказы, ЗП, ЦЕХ и др.).

Возможности:
  • Пункт показа эскизов / чертежа конструкции (верхний пункт меню по выбору пользователя).
  • Копирование значения ячейки (и при необходимости номера заказа) в буфер обмена.
  • Сортировка по выбранному столбцу в стиле Access:
      - Даты:  «Сортировка от старых к новым» / «Сортировка от новых к старым»
      - Числа: «Сортировка от наименьшего к наибольшему» / «Сортировка от наибольшего к наименьшему»
      - Текст: «Сортировка от А до Я» / «Сортировка от Я до А»
  • «Снять фильтр с <Столбец>» и «Снять все фильтры».
  • Подменю «Фильтры дат» / «Текстовые фильтры» / «Числовые фильтры» (включая Сегодня, Вчера,
    Завтра, Эта/Прошлая/Следующая неделя, Этот/Прошлый/Следующий месяц, Между, Начинается с,
    Содержит, Не содержит и т. д.) + вызов диалога выбора из списка с галочками.
  • Быстрые фильтры по значению ячейки под курсором (1-в-1 как в MS Access):
      - Дата:  Равно / Не равно / Не позднее (≤) / Не ранее (≥)
      - Текст: Равно / Не равно / Содержит / Не содержит
      - Число: Равно / Не равно / Меньше или равно (≤) / Больше или равно (≥)
      - Пустая ячейка: Пустые / Не пустые
  • Пункт «Показать материал заказа / конструкции» сразу после «Показать эскизы / чертёж»
    с окном списка материалов из CCALC.BASE3 (сортировка по наименованию MATNAME).
  • Единый вычислитель условий `eval_column_filter(...)` для всех экранов ERP.
"""

from datetime import date, datetime, timedelta
import tkinter as tk
import re
from tkinter import ttk, messagebox, filedialog

from config_db import parse_db_date, format_date_obj, clean_str

EMPTY_LBL = "(Пустые)"


def _to_float_safe(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace("\u00a0", "").replace(" ", "").replace(",", ".").strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _short_label(text, max_len=28):
    s = clean_str(text)
    if len(s) > max_len:
        return s[:max_len - 1] + "…"
    return s


def _month_bounds(year, month):
    first_d = date(year, month, 1)
    if month == 12:
        last_d = date(year + 1, 1, 1) - timedelta(days=1)
    else:
        last_d = date(year, month + 1, 1) - timedelta(days=1)
    return first_d, last_d


def _shift_month(d, delta_months):
    m = d.month - 1 + delta_months
    y = d.year + m // 12
    m = m % 12 + 1
    return _month_bounds(y, m)


def format_filter_short(flt) -> str:
    """Краткое человекочитаемое описание фильтра (включая накопительные И / ИЛИ) для строки статуса."""
    if not flt or not isinstance(flt, dict):
        return ""
    op = flt.get("op")
    if op == "and":
        parts = [format_filter_short(sub) for sub in (flt.get("value") or ())]
        parts = [p for p in parts if p]
        return " И ".join(parts) if parts else clean_str(flt.get("raw"))
    if op == "or":
        parts = [format_filter_short(sub) for sub in (flt.get("value") or ())]
        parts = [p for p in parts if p]
        return " ИЛИ ".join(parts) if parts else clean_str(flt.get("raw"))
    lbl = clean_str(flt.get("label"))
    raw = clean_str(flt.get("raw"))
    if lbl and raw:
        if lbl.lower() == raw.lower() or raw.startswith(lbl):
            return raw
        return f"{lbl} {raw}"
    return raw or lbl


def _clause_dedup_key(flt):
    """Нормализованный хэшируемый ключ условия фильтра для исключения дублей при накоплении."""
    if not isinstance(flt, dict):
        return None
    op = flt.get("op")
    val = flt.get("value")
    if isinstance(val, set):
        val_k = ("set", tuple(sorted(str(x) for x in val)))
    elif isinstance(val, (list, tuple)):
        if op in ("and", "or"):
            val_k = (op, tuple(_clause_dedup_key(sub) for sub in val))
        else:
            val_k = ("seq", tuple(val))
    elif isinstance(val, dict):
        val_k = ("dict", tuple(sorted((str(k), v) for k, v in val.items())))
    else:
        val_k = val
    return (op, val_k)


def _flatten_and_clauses(flt) -> list:
    if not flt or not isinstance(flt, dict):
        return []
    if flt.get("op") == "and":
        res = []
        for sub in (flt.get("value") or ()):
            res.extend(_flatten_and_clauses(sub))
        return res
    return [flt]


def merge_column_filter(existing_flt, new_flt, replace_same_in: bool = False):
    """
    Накопительно объединяет существующий фильтр по столбцу с новым условием:
      • разные условия по одному столбцу (например, ≥ 01.12.2026 и ≤ 15.12.2026,
        ≠ 05.12 и ≠ 06.12, Содержит «А» и Не содержит «Б») объединяются через «И» (op='and');
      • повторный выбор точного равенства (eq + eq, например = 10.12 и = 12.12) объединяется
        через «ИЛИ» (op='or'), чтобы не получать пустое противоречие x == A И x == B;
      • взаимоисключающие бинарные пары (empty/nonempty, flag_yes/flag_no) заменяют противоположность;
      • дубликаты отбрасываются;
      • если replace_same_in=True и оба условия — одиночные списки галочек (op='in'),
        обновляется список галочек (сохраняя остальные условия, если они были).
    """
    if not new_flt:
        return existing_flt
    if not existing_flt:
        return new_flt

    if (
        replace_same_in
        and isinstance(existing_flt, dict)
        and isinstance(new_flt, dict)
        and existing_flt.get("op") == "in"
        and new_flt.get("op") == "in"
    ):
        return new_flt

    clauses = list(_flatten_and_clauses(existing_flt))
    incoming = _flatten_and_clauses(new_flt)

    opposite_binary = {
        "empty": "nonempty",
        "nonempty": "empty",
        "flag_yes": "flag_no",
        "flag_no": "flag_yes",
    }

    for inc in incoming:
        inc_op = inc.get("op")
        inc_key = _clause_dedup_key(inc)

        if replace_same_in and inc_op == "in":
            replaced_in = False
            for idx, ex in enumerate(clauses):
                if ex.get("op") == "in":
                    clauses[idx] = inc
                    replaced_in = True
                    break
            if replaced_in:
                continue

        if inc_op in opposite_binary:
            opp = opposite_binary[inc_op]
            clauses = [c for c in clauses if c.get("op") != opp]

        # Защита от противоречия (eq + eq на одном столбце -> объединяем в OR)
        if inc_op == "eq":
            eq_idx = None
            for idx, ex in enumerate(clauses):
                if ex.get("op") == "eq":
                    eq_idx = idx
                    break
                if ex.get("op") == "or" and all(sub.get("op") == "eq" for sub in (ex.get("value") or ())):
                    eq_idx = idx
                    break
            if eq_idx is not None:
                ex_eq = clauses[eq_idx]
                or_items = list(ex_eq.get("value") or ()) if ex_eq.get("op") == "or" else [ex_eq]
                existing_or_keys = {_clause_dedup_key(x) for x in or_items}
                if inc_key not in existing_or_keys:
                    or_items.append(inc)
                    clauses[eq_idx] = {
                        "op": "or",
                        "value": or_items,
                        "raw": " ИЛИ ".join(format_filter_short(x) for x in or_items),
                        "label": "",
                    }
                continue

        existing_keys = {_clause_dedup_key(c) for c in clauses}
        if inc_key not in existing_keys:
            clauses.append(inc)

    if not clauses:
        return None
    if len(clauses) == 1:
        return clauses[0]
    return {
        "op": "and",
        "value": clauses,
        "raw": " И ".join(format_filter_short(c) for c in clauses),
        "label": "",
    }


def eval_column_filter(raw_val, flt, col_type="text", date_obj=None) -> bool:
    """
    Универсальная проверка соответствия значения ячейки словарю фильтра `flt`:
      flt = {"op": ..., "value": ..., "raw": ..., "label": ...}
    Поддерживает накопительные составные фильтры: op='and' и op='or'.
    col_type: "date" | "number" | "text" | "flag"
    """
    if not flt:
        return True
    op = flt.get("op")
    target = flt.get("value")

    if op == "and":
        subs = target or ()
        return all(eval_column_filter(raw_val, sub, col_type=col_type, date_obj=date_obj) for sub in subs)
    if op == "or":
        subs = target or ()
        return any(eval_column_filter(raw_val, sub, col_type=col_type, date_obj=date_obj) for sub in subs) if subs else True

    if col_type == "flag":
        has_flag = bool(raw_val) and clean_str(raw_val) not in ("", "0", "Нет", "нет", "False", "false")
        if op == "flag_yes":
            return has_flag
        if op == "flag_no":
            return not has_flag
        if op == "empty":
            return not has_flag
        if op == "nonempty":
            return has_flag
        return True

    if col_type == "date":
        d_val = date_obj if isinstance(date_obj, date) and not isinstance(date_obj, datetime) else parse_db_date(
            date_obj if date_obj is not None else raw_val
        )
        d_str = format_date_obj(d_val) if d_val else ""

        if op == "in":
            return d_str in (target or set())
        if op == "empty":
            return d_val is None
        if op == "nonempty":
            return d_val is not None
        if d_val is None:
            return op == "ne"
        if op == "eq":
            return d_val == target
        if op == "ne":
            return d_val != target
        if op == "lt":
            return d_val < target
        if op == "le":
            return d_val <= target
        if op == "gt":
            return d_val > target
        if op == "ge":
            return d_val >= target
        if op == "between":
            return target[0] <= d_val <= target[1]
        return True

    if col_type == "number":
        num_v = _to_float_safe(raw_val)
        txt_s = clean_str(raw_val)
        if op == "empty":
            return num_v is None or txt_s == ""
        if op == "nonempty":
            return num_v is not None and txt_s != ""
        if op == "in":
            return txt_s in (target or set())
        eff = 0.0 if num_v is None else num_v
        if op == "eq":
            return abs(eff - float(target)) <= 1e-6
        if op == "ne":
            return abs(eff - float(target)) > 1e-6
        if op == "lt":
            return eff < float(target) - 1e-6
        if op == "le":
            return eff <= float(target) + 1e-6
        if op == "gt":
            return eff > float(target) + 1e-6
        if op == "ge":
            return eff >= float(target) - 1e-6
        if op == "between":
            return (float(target[0]) - 1e-6) <= eff <= (float(target[1]) + 1e-6)
        return True

    # col_type == "text" (по умолчанию)
    text_v = clean_str(raw_val)
    text_low = text_v.lower()
    if op == "in":
        return text_v in (target or set())
    if op == "empty":
        return text_v == ""
    if op == "nonempty":
        return text_v != ""
    if op == "eq":
        return text_low == str(target or "").lower()
    if op == "ne":
        return text_low != str(target or "").lower()
    if op == "contains":
        return str(target or "").lower() in text_low
    if op == "not_contains":
        return str(target or "").lower() not in text_low
    if op == "startswith":
        return text_low.startswith(str(target or "").lower())
    if op == "not_startswith":
        return not text_low.startswith(str(target or "").lower())
    if op == "endswith":
        return text_low.endswith(str(target or "").lower())
    if op == "not_endswith":
        return not text_low.endswith(str(target or "").lower())
    return True


def _prompt_filter_value(parent, title, prompt_text, col_type="text", initial="", between=False, initial2=""):
    """Компактное модальное окно ввода значения (или диапазона «Между») для фильтров Access."""
    res = {"ok": False, "v1": None, "v2": None}
    dlg = tk.Toplevel(parent)
    dlg.title(title)
    dlg.transient(parent.winfo_toplevel())
    dlg.grab_set()
    dlg.resizable(False, False)

    box = ttk.Frame(dlg, padding=12)
    box.pack(fill=tk.BOTH, expand=True)
    ttk.Label(box, text=prompt_text, font=("Segoe UI", 9, "bold")).pack(anchor=tk.W, pady=(0, 8))

    has_cal = False
    DateEntry = None
    if col_type == "date":
        try:
            from tkcalendar import DateEntry as _DE
            DateEntry = _DE
            has_cal = True
        except ImportError:
            has_cal = False

    def _mk_input(parent_f, init_val):
        if col_type == "date" and has_cal:
            w = DateEntry(parent_f, width=18, date_pattern="dd.mm.yyyy", font=("Segoe UI", 9))
            d_i = parse_db_date(init_val)
            if d_i:
                w.set_date(d_i)
            return w
        var = tk.StringVar(value=str(init_val or ""))
        w = ttk.Entry(parent_f, textvariable=var, width=26, font=("Segoe UI", 9))
        w._var = var
        return w

    r1 = ttk.Frame(box)
    r1.pack(fill=tk.X, pady=3)
    ttk.Label(r1, text="От:" if between else "Значение:", width=10).pack(side=tk.LEFT)
    w1 = _mk_input(r1, initial)
    w1.pack(side=tk.LEFT, fill=tk.X, expand=True)

    w2 = None
    if between:
        r2 = ttk.Frame(box)
        r2.pack(fill=tk.X, pady=3)
        ttk.Label(r2, text="До:", width=10).pack(side=tk.LEFT)
        w2 = _mk_input(r2, initial2 or initial)
        w2.pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _get_txt(w):
        return w.get().strip()

    def _ok(_e=None):
        s1 = _get_txt(w1)
        s2 = _get_txt(w2) if w2 is not None else ""
        if col_type == "date":
            d1 = parse_db_date(s1)
            if not d1:
                messagebox.showwarning("Некорректная дата", "Введите дату в формате ДД.ММ.ГГГГ.", parent=dlg)
                return
            if between:
                d2 = parse_db_date(s2)
                if not d2:
                    messagebox.showwarning("Некорректная дата", "Введите конечную дату в формате ДД.ММ.ГГГГ.", parent=dlg)
                    return
                if d1 > d2:
                    d1, d2 = d2, d1
                res["v1"], res["v2"] = d1, d2
            else:
                res["v1"] = d1
        elif col_type == "number":
            n1 = _to_float_safe(s1)
            if n1 is None:
                messagebox.showwarning("Некорректное число", "Введите числовое значение.", parent=dlg)
                return
            if between:
                n2 = _to_float_safe(s2)
                if n2 is None:
                    messagebox.showwarning("Некорректное число", "Введите конечное числовое значение.", parent=dlg)
                    return
                if n1 > n2:
                    n1, n2 = n2, n1
                res["v1"], res["v2"] = n1, n2
            else:
                res["v1"] = n1
        else:
            if not s1:
                messagebox.showwarning("Пустое значение", "Введите текст для фильтрации.", parent=dlg)
                return
            res["v1"] = s1

        res["ok"] = True
        dlg.destroy()

    btns = ttk.Frame(box)
    btns.pack(fill=tk.X, pady=(10, 0))
    ttk.Button(btns, text="Отмена", command=dlg.destroy).pack(side=tk.RIGHT, padx=(4, 0))
    ttk.Button(btns, text="✅ Применить", command=_ok).pack(side=tk.RIGHT)

    dlg.bind("<Return>", _ok)
    dlg.bind("<Escape>", lambda _e: dlg.destroy())
    w1.focus_set()
    try:
        if not (col_type == "date" and has_cal):
            w1.select_range(0, tk.END)
    except Exception:
        pass

    dlg.update_idletasks()
    px = parent.winfo_rootx() + max(20, (parent.winfo_width() - dlg.winfo_width()) // 2)
    py = parent.winfo_rooty() + max(20, (parent.winfo_height() - dlg.winfo_height()) // 3)
    dlg.geometry(f"+{px}+{py}")
    dlg.wait_window()

    if not res["ok"]:
        return None
    return (res["v1"], res["v2"]) if between else res["v1"]


def show_access_cell_menu(
    parent,
    x_root,
    y_root,
    *,
    col_id,
    col_title,
    col_type="text",
    cell_display="",
    cell_date_obj=None,
    cell_num_val=None,
    has_col_filter=False,
    has_any_filter=False,
    on_sort=None,
    on_apply_filter=None,
    on_clear_col_filter=None,
    on_clear_all_filters=None,
    on_open_list_filter=None,
    list_filter_label=None,
    preview_label=None,
    on_preview=None,
    materials_label=None,
    on_show_materials=None,
    extra_actions=None,
    copy_order_label=None,
    copy_order_value=None,
):
    """
    Показывает всплывающее контекстное меню MS Access на ячейке таблицы.

    Параметры-колбэки:
      • on_sort(col_id, descending: bool)
      • on_apply_filter(col_id, flt_dict)
      • on_clear_col_filter(col_id)
      • on_clear_all_filters()
      • on_open_list_filter(col_id, col_title, x_root, y_root) — опционально (старый диалог со списком)
      • on_preview() — показ эскизов / чертежа
      • on_show_materials() — показ материалов заказа/конструкции из CCALC.BASE3
      • extra_actions — список кортежей (label, callback) для доп. пунктов
    """
    menu = tk.Menu(parent, tearoff=0, font=("Segoe UI", 9))

    val_str = clean_str(cell_display)
    short_val = _short_label(val_str, 26)
    clean_title = clean_str(col_title).replace("✎", "").replace("⧩", "").replace("🔽", "").replace("▲", "").replace("▼", "").strip()

    # 1. Блок «Показать эскизы / чертёж» и «Показать материал ...» (выбор пользователя!)
    if on_preview is not None:
        menu.add_command(
            label=preview_label or "🖼 Показать эскизы / чертёж",
            command=on_preview,
        )
    if on_show_materials is not None:
        menu.add_command(
            label=materials_label or "🧾 Показать материал",
            command=on_show_materials,
        )
    if extra_actions:
        for lbl, cb in extra_actions:
            if lbl == "---":
                menu.add_separator()
            else:
                menu.add_command(label=lbl, command=cb)
    if on_preview is not None or on_show_materials is not None or extra_actions:
        menu.add_separator()

    # 2. Копирование значения ячейки (и номера заказа при наличии)
    def _copy_text(txt):
        try:
            top = parent.winfo_toplevel()
            top.clipboard_clear()
            top.clipboard_append(txt)
        except Exception:
            pass

    if val_str:
        menu.add_command(label=f"📋 Копировать «{short_val}»", command=lambda t=val_str: _copy_text(t))
    else:
        menu.add_command(label="📋 Копировать", state=tk.DISABLED)

    if copy_order_value and clean_str(copy_order_value) != val_str:
        ov = clean_str(copy_order_value)
        menu.add_command(
            label=copy_order_label or f"📋 Копировать заказ «{_short_label(ov, 20)}»",
            command=lambda t=ov: _copy_text(t),
        )

    # 3. Сортировка в стиле MS Access
    if on_sort is not None:
        menu.add_separator()
        if col_type == "date":
            lbl_asc = "↑ Сортировка от старых к новым"
            lbl_desc = "↓ Сортировка от новых к старым"
        elif col_type == "number":
            lbl_asc = "↑ Сортировка от наименьшего к наибольшему"
            lbl_desc = "↓ Сортировка от наибольшего к наименьшему"
        else:
            lbl_asc = "↑ Сортировка от А до Я"
            lbl_desc = "↓ Сортировка от Я до А"

        menu.add_command(label=lbl_asc, command=lambda: on_sort(col_id, False))
        menu.add_command(label=lbl_desc, command=lambda: on_sort(col_id, True))

    # 4. Снятие фильтра и подменю расширенных фильтров (как в men.JPG)
    if (on_apply_filter is not None) or (on_open_list_filter is not None) or (on_clear_col_filter is not None):
        menu.add_separator()

        if on_clear_col_filter is not None:
            menu.add_command(
                label=f"✕ Снять фильтр с «{clean_title}»",
                state=tk.NORMAL if has_col_filter else tk.DISABLED,
                command=lambda: on_clear_col_filter(col_id),
            )
        if on_clear_all_filters is not None and has_any_filter:
            menu.add_command(
                label="✕ Снять все фильтры",
                command=on_clear_all_filters,
            )

        # Подменю расширенных фильтров по типу колонки
        if on_apply_filter is not None and col_type == "date":
            sub = tk.Menu(menu, tearoff=0, font=("Segoe UI", 9))

            def _ask_d(op_code, lbl_op, prompt_lbl):
                init_s = format_date_obj(cell_date_obj) if cell_date_obj else (val_str if parse_db_date(val_str) else format_date_obj(date.today()))
                if op_code == "between":
                    pair = _prompt_filter_value(parent, f"{clean_title}: Между", f"Период для столбца «{clean_title}»:", "date", init_s, between=True, initial2=init_s)
                    if pair:
                        d1, d2 = pair
                        on_apply_filter(col_id, {"op": "between", "value": (d1, d2), "raw": f"{format_date_obj(d1)}..{format_date_obj(d2)}", "label": "Между"})
                else:
                    d_v = _prompt_filter_value(parent, f"{clean_title}: {lbl_op}", f"{prompt_lbl} («{clean_title}»):", "date", init_s)
                    if d_v:
                        on_apply_filter(col_id, {"op": op_code, "value": d_v, "raw": format_date_obj(d_v), "label": lbl_op})

            sub.add_command(label="Равно...", command=lambda: _ask_d("eq", "=", "Дата равна"))
            sub.add_command(label="Не равно...", command=lambda: _ask_d("ne", "≠", "Дата не равна"))
            sub.add_command(label="Не позднее (≤)...", command=lambda: _ask_d("le", "≤", "Не позднее даты"))
            sub.add_command(label="Не ранее (≥)...", command=lambda: _ask_d("ge", "≥", "Не ранее даты"))
            sub.add_command(label="Раньше (<)...", command=lambda: _ask_d("lt", "<", "Раньше даты"))
            sub.add_command(label="Позже (>)...", command=lambda: _ask_d("gt", ">", "Позже даты"))
            sub.add_command(label="Между...", command=lambda: _ask_d("between", "Между", "Период"))
            sub.add_separator()

            today = date.today()
            wk_start = today - timedelta(days=today.weekday())
            wk_end = wk_start + timedelta(days=6)
            m_cur = _month_bounds(today.year, today.month)
            m_prev = _shift_month(today, -1)
            m_next = _shift_month(today, 1)

            date_presets = [
                ("Сегодня",           "eq",      today,                                          format_date_obj(today)),
                ("Вчера",             "eq",      today - timedelta(days=1),                      format_date_obj(today - timedelta(days=1))),
                ("Завтра",            "eq",      today + timedelta(days=1),                      format_date_obj(today + timedelta(days=1))),
                ("---", None, None, None),
                ("Эта неделя",        "between", (wk_start, wk_end),                             "Эта неделя"),
                ("Прошлая неделя",    "between", (wk_start - timedelta(days=7), wk_end - timedelta(days=7)), "Прошлая неделя"),
                ("Следующая неделя",  "between", (wk_start + timedelta(days=7), wk_end + timedelta(days=7)), "Следующая неделя"),
                ("---", None, None, None),
                ("Этот месяц",        "between", m_cur,                                          "Этот месяц"),
                ("Прошлый месяц",     "between", m_prev,                                         "Прошлый месяц"),
                ("Следующий месяц",   "between", m_next,                                         "Следующий месяц"),
            ]
            for plbl, pop, pval, praw in date_presets:
                if plbl == "---":
                    sub.add_separator()
                else:
                    sub.add_command(
                        label=plbl,
                        command=lambda o=pop, v=pval, r=praw, l=plbl: on_apply_filter(col_id, {"op": o, "value": v, "raw": r, "label": l}),
                    )
            sub.add_separator()
            sub.add_command(label="Пустые", command=lambda: on_apply_filter(col_id, {"op": "empty", "value": None, "raw": EMPTY_LBL, "label": ""}))
            sub.add_command(label="Не пустые", command=lambda: on_apply_filter(col_id, {"op": "nonempty", "value": None, "raw": "Не пустые", "label": ""}))
            menu.add_cascade(label="Фильтры дат", menu=sub)

        elif on_apply_filter is not None and col_type == "number":
            sub = tk.Menu(menu, tearoff=0, font=("Segoe UI", 9))

            def _ask_n(op_code, lbl_op, prompt_lbl):
                init_s = val_str if _to_float_safe(val_str) is not None else "0"
                if op_code == "between":
                    pair = _prompt_filter_value(parent, f"{clean_title}: Между", f"Диапазон для «{clean_title}»:", "number", init_s, between=True, initial2=init_s)
                    if pair:
                        n1, n2 = pair
                        on_apply_filter(col_id, {"op": "between", "value": (n1, n2), "raw": f"{n1:g}..{n2:g}", "label": "Между"})
                else:
                    nv = _prompt_filter_value(parent, f"{clean_title}: {lbl_op}", f"{prompt_lbl} («{clean_title}»):", "number", init_s)
                    if nv is not None:
                        on_apply_filter(col_id, {"op": op_code, "value": nv, "raw": f"{nv:g}", "label": lbl_op})

            sub.add_command(label="Равно...", command=lambda: _ask_n("eq", "=", "Равно числу"))
            sub.add_command(label="Не равно...", command=lambda: _ask_n("ne", "≠", "Не равно числу"))
            sub.add_command(label="Меньше (<)...", command=lambda: _ask_n("lt", "<", "Меньше числа"))
            sub.add_command(label="Меньше или равно (≤)...", command=lambda: _ask_n("le", "≤", "Меньше или равно"))
            sub.add_command(label="Больше (>)...", command=lambda: _ask_n("gt", ">", "Больше числа"))
            sub.add_command(label="Больше или равно (≥)...", command=lambda: _ask_n("ge", "≥", "Больше или равно"))
            sub.add_command(label="Между...", command=lambda: _ask_n("between", "Между", "Диапазон"))
            sub.add_separator()
            sub.add_command(label="Пустые", command=lambda: on_apply_filter(col_id, {"op": "empty", "value": None, "raw": EMPTY_LBL, "label": ""}))
            sub.add_command(label="Не пустые", command=lambda: on_apply_filter(col_id, {"op": "nonempty", "value": None, "raw": "Не пустые", "label": ""}))
            menu.add_cascade(label="Числовые фильтры", menu=sub)

        elif on_apply_filter is not None and col_type == "text":
            sub = tk.Menu(menu, tearoff=0, font=("Segoe UI", 9))

            def _ask_t(op_code, lbl_op, prompt_lbl):
                tv = _prompt_filter_value(parent, f"{clean_title}: {lbl_op}", f"{prompt_lbl} («{clean_title}»):", "text", val_str)
                if tv is not None:
                    on_apply_filter(col_id, {"op": op_code, "value": tv.lower(), "raw": tv, "label": lbl_op})

            sub.add_command(label="Равно...", command=lambda: _ask_t("eq", "=", "Равно тексту"))
            sub.add_command(label="Не равно...", command=lambda: _ask_t("ne", "≠", "Не равно тексту"))
            sub.add_command(label="Начинается с...", command=lambda: _ask_t("startswith", "Нач.", "Начинается с"))
            sub.add_command(label="Не начинается с...", command=lambda: _ask_t("not_startswith", "Не нач.", "Не начинается с"))
            sub.add_command(label="Содержит...", command=lambda: _ask_t("contains", "Содерж.", "Содержит текст"))
            sub.add_command(label="Не содержит...", command=lambda: _ask_t("not_contains", "Не содерж.", "Не содержит текст"))
            sub.add_command(label="Заканчивается на...", command=lambda: _ask_t("endswith", "Заканч.", "Заканчивается на"))
            sub.add_command(label="Не заканчивается на...", command=lambda: _ask_t("not_endswith", "Не заканч.", "Не заканчивается на"))
            sub.add_separator()
            sub.add_command(label="Пустые", command=lambda: on_apply_filter(col_id, {"op": "empty", "value": None, "raw": EMPTY_LBL, "label": ""}))
            sub.add_command(label="Не пустые", command=lambda: on_apply_filter(col_id, {"op": "nonempty", "value": None, "raw": "Не пустые", "label": ""}))
            menu.add_cascade(label="Текстовые фильтры", menu=sub)

        # Опция открытия диалога со списком значений (галочки)
        if on_open_list_filter is not None:
            menu.add_command(
                label=list_filter_label or "📋 Фильтр по списку (галочки)...",
                command=lambda: on_open_list_filter(col_id, clean_title, x_root, y_root),
            )

    # 5. Быстрые фильтры по текущему значению ячейки (1-в-1 как на скриншоте men.JPG!)
    if on_apply_filter is not None:
        menu.add_separator()
        if col_type == "flag":
            menu.add_command(label="Только отмеченные (✓)", command=lambda: on_apply_filter(col_id, {"op": "flag_yes", "value": True, "raw": "✓", "label": "Да"}))
            menu.add_command(label="Только пустые", command=lambda: on_apply_filter(col_id, {"op": "flag_no", "value": False, "raw": "Нет", "label": "Нет"}))
        elif col_type == "date":
            d_obj = cell_date_obj if isinstance(cell_date_obj, date) and not isinstance(cell_date_obj, datetime) else parse_db_date(
                cell_date_obj if cell_date_obj is not None else val_str
            )
            if d_obj is not None:
                d_txt = format_date_obj(d_obj)
                menu.add_command(label=f"Равно {d_txt}",      command=lambda d=d_obj, s=d_txt: on_apply_filter(col_id, {"op": "eq", "value": d, "raw": s, "label": "="}))
                menu.add_command(label=f"Не равно {d_txt}",   command=lambda d=d_obj, s=d_txt: on_apply_filter(col_id, {"op": "ne", "value": d, "raw": s, "label": "≠"}))
                menu.add_command(label=f"Не позднее {d_txt}", command=lambda d=d_obj, s=d_txt: on_apply_filter(col_id, {"op": "le", "value": d, "raw": s, "label": "≤"}))
                menu.add_command(label=f"Не ранее {d_txt}",   command=lambda d=d_obj, s=d_txt: on_apply_filter(col_id, {"op": "ge", "value": d, "raw": s, "label": "≥"}))
            else:
                menu.add_command(label="Пустые",    command=lambda: on_apply_filter(col_id, {"op": "empty",    "value": None, "raw": EMPTY_LBL,  "label": ""}))
                menu.add_command(label="Не пустые", command=lambda: on_apply_filter(col_id, {"op": "nonempty", "value": None, "raw": "Не пустые", "label": ""}))
        elif col_type == "number":
            n_obj = cell_num_val if cell_num_val is not None else _to_float_safe(val_str)
            if n_obj is not None and val_str != "":
                n_txt = val_str
                menu.add_command(label=f"Равно {n_txt}",            command=lambda n=n_obj, s=n_txt: on_apply_filter(col_id, {"op": "eq", "value": n, "raw": s, "label": "="}))
                menu.add_command(label=f"Не равно {n_txt}",         command=lambda n=n_obj, s=n_txt: on_apply_filter(col_id, {"op": "ne", "value": n, "raw": s, "label": "≠"}))
                menu.add_command(label=f"Меньше или равно {n_txt}", command=lambda n=n_obj, s=n_txt: on_apply_filter(col_id, {"op": "le", "value": n, "raw": s, "label": "≤"}))
                menu.add_command(label=f"Больше или равно {n_txt}", command=lambda n=n_obj, s=n_txt: on_apply_filter(col_id, {"op": "ge", "value": n, "raw": s, "label": "≥"}))
            else:
                menu.add_command(label="Пустые",    command=lambda: on_apply_filter(col_id, {"op": "empty",    "value": None, "raw": EMPTY_LBL,  "label": ""}))
                menu.add_command(label="Не пустые", command=lambda: on_apply_filter(col_id, {"op": "nonempty", "value": None, "raw": "Не пустые", "label": ""}))
        else:
            if val_str:
                v_low = val_str.lower()
                menu.add_command(label=f"Равно «{short_val}»",       command=lambda vl=v_low, r=val_str: on_apply_filter(col_id, {"op": "eq",           "value": vl, "raw": r, "label": "="}))
                menu.add_command(label=f"Не равно «{short_val}»",    command=lambda vl=v_low, r=val_str: on_apply_filter(col_id, {"op": "ne",           "value": vl, "raw": r, "label": "≠"}))
                menu.add_command(label=f"Содержит «{short_val}»",    command=lambda vl=v_low, r=val_str: on_apply_filter(col_id, {"op": "contains",     "value": vl, "raw": r, "label": "Содерж."}))
                menu.add_command(label=f"Не содержит «{short_val}»", command=lambda vl=v_low, r=val_str: on_apply_filter(col_id, {"op": "not_contains", "value": vl, "raw": r, "label": "Не содерж."}))
            else:
                menu.add_command(label="Пустые",    command=lambda: on_apply_filter(col_id, {"op": "empty",    "value": None, "raw": EMPTY_LBL,  "label": ""}))
                menu.add_command(label="Не пустые", command=lambda: on_apply_filter(col_id, {"op": "nonempty", "value": None, "raw": "Не пустые", "label": ""}))

    try:
        menu.tk_popup(x_root, y_root)
    finally:
        menu.grab_release()


# ==============================================================================
# ПРОСМОТР МАТЕРИАЛОВ ЗАКАЗА / КОНСТРУКЦИИ ИЗ ТАБЛИЦЫ CCALC.BASE3
# ==============================================================================
def _natural_sort_ru(text):
    s = clean_str(text).lower().replace("ё", "е")
    if not s:
        return (1, [])
    return (0, [int(tok) if tok.isdigit() else tok for tok in re.split(r"(\d+)", s)])


def _find_b3_col(cols, exact_candidates, substr_candidates=()):
    cmap = {c.strip().lower(): c for c in cols}
    for cand in exact_candidates:
        if cand.lower() in cmap:
            return cmap[cand.lower()]
    for c in cols:
        cl = c.strip().lower()
        if any(sub.lower() in cl for sub in substr_candidates):
            return c
    return None


def _fmt_qty_clean(val):
    f = float(val or 0.0)
    if abs(f) < 1e-9:
        return ""
    if abs(f - round(f)) < 1e-6:
        return str(int(round(f)))
    s = f"{f:.3f}".rstrip("0").rstrip(".")
    return s


def _extract_row_kon_num(row):
    kn = row.get("KONNUM")
    if kn not in (None, "", 0, "0"):
        try:
            return int(kn)
        except (ValueError, TypeError):
            pass
    kid = row.get("KONID")
    if kid not in (None, "", 0, "0"):
        try:
            return int(kid)
        except (ValueError, TypeError):
            pass
    return 0


def fetch_base3_materials(zaknum, konnum=None, konid=None, group_identical=True):
    """
    Читает материалы из CCALC.BASE3 для заказа (`zaknum`) или конкретной конструкции
    (`konnum` / `konid`). Возвращает `(rows, meta)`.
    Сортировка по умолчанию — строго по наименованию (`matname`).
    """
    import config_db

    zk = clean_str(zaknum)
    if not zk:
        return [], {
            "has_kolvoclear": False,
            "has_razdel": False,
            "has_color": False,
            "has_kon": False,
            "scope": "order",
            "raw_count": 0,
        }

    k_num = int(konnum or 0) if konnum not in (None, "", 0, "0") else 0
    k_id = int(konid or 0) if konid not in (None, "", 0, "0") else 0
    is_construction = (k_num > 0) or (k_id > 0)

    src_db = config_db.SRC_DB
    conn = None
    try:
        conn = config_db.connect_db(src_db)
        with conn.cursor(buffered=True) as cur_m:
            cur_m.execute(f"SHOW COLUMNS FROM `{src_db}`.`BASE3`")
            b3_cols = [r[0] for r in cur_m.fetchall()]

        c_zak = _find_b3_col(b3_cols, ["ZAKNUM"], ["zak"])
        if not c_zak:
            raise RuntimeError(f"В {src_db}.BASE3 не найден столбец ZAKNUM.")
        c_konnum = _find_b3_col(b3_cols, ["KONNUM"], [])
        c_konid = _find_b3_col(b3_cols, ["KONID"], [])
        c_art = _find_b3_col(b3_cols, ["MATART"], ["art"])
        c_name = _find_b3_col(b3_cols, ["MATNAME", "NAME"], ["matname", "name"])
        c_ed = _find_b3_col(b3_cols, ["EDIZM"], ["edizm"])
        c_kol = _find_b3_col(b3_cols, ["KOLVO"], [])
        c_kolc = _find_b3_col(b3_cols, ["KOLVOCLEAR"], [])
        c_col = _find_b3_col(b3_cols, ["MATCOLOR", "MATKOLOR", "COLOR", "COLORNAME"], ["color", "kolor", "цвет"])
        c_raz = _find_b3_col(b3_cols, ["RAZDEL"], ["razdel"])

        sel_parts = [
            f"`{c_zak}` AS ZAKNUM",
            f"`{c_konnum}` AS KONNUM" if c_konnum else "NULL AS KONNUM",
            f"`{c_konid}` AS KONID" if c_konid else "NULL AS KONID",
            f"`{c_art}` AS MATART" if c_art else "'' AS MATART",
            f"`{c_name}` AS MATNAME" if c_name else "'' AS MATNAME",
            f"`{c_ed}` AS EDIZM" if c_ed else "'' AS EDIZM",
            f"`{c_kol}` AS KOLVO" if c_kol else "0 AS KOLVO",
            f"`{c_kolc}` AS KOLVOCLEAR" if c_kolc else "NULL AS KOLVOCLEAR",
            f"`{c_col}` AS MATCOLOR" if c_col else "'' AS MATCOLOR",
            f"`{c_raz}` AS RAZDEL" if c_raz else "'' AS RAZDEL",
        ]

        where_sql = f"TRIM(`{c_zak}`) = %s"
        params = [zk]

        def _query_rows(extra_where="", extra_params=()):
            w = where_sql + (f" AND ({extra_where})" if extra_where else "")
            sql = f"SELECT {', '.join(sel_parts)} FROM `{src_db}`.`BASE3` WHERE {w}"
            with conn.cursor(dictionary=True, buffered=True) as cur:
                cur.execute(sql, tuple(params + list(extra_params)))
                return cur.fetchall()

        raw_rows = []
        if is_construction and (c_konnum or c_konid):
            if c_konnum and c_konid and k_num > 0:
                raw_rows = _query_rows(
                    f"COALESCE(NULLIF(`{c_konnum}`, 0), `{c_konid}`) = %s",
                    (k_num,),
                )
                if not raw_rows and k_id > 0 and k_id != k_num:
                    raw_rows = _query_rows(f"`{c_konid}` = %s", (k_id,))
            elif c_konnum and k_num > 0:
                raw_rows = _query_rows(f"`{c_konnum}` = %s", (k_num,))
            elif c_konid:
                target_id = k_id if k_id > 0 else k_num
                raw_rows = _query_rows(f"`{c_konid}` = %s", (target_id,))
        else:
            raw_rows = _query_rows()
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass

    parsed = []
    for r in raw_rows:
        matart = clean_str(r.get("MATART"))
        matname = clean_str(r.get("MATNAME"))
        edizm = clean_str(r.get("EDIZM"))
        matcolor = clean_str(r.get("MATCOLOR"))
        razdel = clean_str(r.get("RAZDEL"))
        if not matart and not matname:
            continue

        kolvo = _to_float_safe(r.get("KOLVO"))
        kol_v = 0.0 if kolvo is None else kolvo
        raw_kc = r.get("KOLVOCLEAR")
        kolc = _to_float_safe(raw_kc)
        kolc_v = kol_v if (kolc is None and c_kolc) else (0.0 if kolc is None else kolc)

        if abs(kol_v) < 1e-9 and abs(kolc_v) < 1e-9:
            continue

        kon_val = _extract_row_kon_num(r)
        parsed.append({
            "matname": matname or matart,
            "matart": matart,
            "konnum": kon_val,
            "kolvo": kol_v,
            "kolvoclear": kolc_v,
            "edizm": edizm,
            "matcolor": matcolor,
            "razdel": razdel,
        })

    if group_identical:
        agg = {}
        for it in parsed:
            key = (
                it["matname"].lower(),
                it["matart"].lower(),
                it["edizm"].lower(),
                it["matcolor"].lower(),
                it["razdel"].lower(),
            )
            if key not in agg:
                agg[key] = dict(it)
                agg[key]["kon_set"] = {it["konnum"]} if it["konnum"] > 0 else set()
            else:
                agg[key]["kolvo"] += it["kolvo"]
                agg[key]["kolvoclear"] += it["kolvoclear"]
                if it["konnum"] > 0:
                    agg[key]["kon_set"].add(it["konnum"])
        out = []
        for it in agg.values():
            ks = sorted(it.pop("kon_set", set()))
            it["kon_str"] = ", ".join(str(x) for x in ks) if ks else ""
            out.append(it)
    else:
        for it in parsed:
            it["kon_str"] = str(it["konnum"]) if it["konnum"] > 0 else ""
        out = parsed

    out.sort(key=lambda x: (
        _natural_sort_ru(x.get("matname")),
        _natural_sort_ru(x.get("matart")),
        _natural_sort_ru(x.get("matcolor")),
        x.get("konnum") or 0,
    ))

    meta = {
        "has_kolvoclear": bool(c_kolc),
        "has_razdel": bool(c_raz),
        "has_color": bool(c_col),
        "has_kon": bool(c_konnum or c_konid),
        "scope": "construction" if is_construction else "order",
        "raw_count": len(parsed),
    }
    return out, meta


class Base3MaterialsDialog(tk.Toplevel):
    """Окно просмотра списка материалов из CCALC.BASE3 (по заказу или по конструкции)."""

    def __init__(self, parent, zaknum, konnum=None, konid=None, title_suffix=""):
        super().__init__(parent)
        self.zaknum = clean_str(zaknum)
        self.konnum = int(konnum or 0) if konnum not in (None, "", 0, "0") else 0
        self.konid = int(konid or 0) if konid not in (None, "", 0, "0") else 0
        self.has_construction = (self.konnum > 0) or (self.konid > 0)
        self.title_suffix = clean_str(title_suffix)

        self.var_scope = tk.StringVar(value="KON" if self.has_construction else "ORDER")
        self.var_group = tk.BooleanVar(value=True)
        self.var_search = tk.StringVar()

        self.rows_all = []
        self.rows_displayed = []
        self.meta = {}
        self.col_defs = []
        self.column_filters = {}
        self.sort_col = "matname"
        self.sort_desc = False

        self.geometry("1040x640")
        self.minsize(760, 420)
        self.transient(parent.winfo_toplevel())

        self._build_ui()
        self.bind("<Escape>", lambda _e: self.destroy())
        self._reload_data()

    def _build_ui(self):
        hdr = tk.Frame(self, bg="#0f172a", padx=12, pady=8)
        hdr.pack(side=tk.TOP, fill=tk.X)

        self.lbl_header = tk.Label(
            hdr, text="", bg="#0f172a", fg="#f8fafc",
            font=("Segoe UI", 10, "bold"), anchor="w",
        )
        self.lbl_header.pack(side=tk.LEFT, fill=tk.X, expand=True)

        tk.Button(
            hdr, text="✕ Закрыть", command=self.destroy,
            bg="#334155", fg="#f8fafc", activebackground="#475569", activeforeground="#ffffff",
            font=("Segoe UI", 8, "bold"), relief=tk.FLAT, padx=10, pady=2, cursor="hand2",
        ).pack(side=tk.RIGHT)

        bar = ttk.Frame(self, padding=(10, 6))
        bar.pack(side=tk.TOP, fill=tk.X)

        if self.has_construction:
            kon_lbl = f"К{self.konnum}" if self.konnum > 0 else f"ID {self.konid}"
            ttk.Radiobutton(
                bar, text=f"Только {kon_lbl}", variable=self.var_scope, value="KON",
                command=self._reload_data,
            ).pack(side=tk.LEFT, padx=(0, 4))
            ttk.Radiobutton(
                bar, text="Весь заказ", variable=self.var_scope, value="ORDER",
                command=self._reload_data,
            ).pack(side=tk.LEFT, padx=(0, 8))
            ttk.Separator(bar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        ttk.Checkbutton(
            bar, text="Суммировать одинаковые", variable=self.var_group,
            command=self._reload_data,
        ).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(bar, text="Поиск:").pack(side=tk.LEFT)
        ent_q = ttk.Entry(bar, textvariable=self.var_search, width=24)
        ent_q.pack(side=tk.LEFT, padx=(4, 6))
        self.var_search.trace_add("write", lambda *_: self._render_rows())

        ttk.Button(bar, text="✕ Сброс", command=self._reset_filters).pack(side=tk.LEFT, padx=2)

        ttk.Button(bar, text="📊 Excel", command=self._export_excel).pack(side=tk.RIGHT, padx=2)
        ttk.Button(bar, text="📋 Копировать всё", command=self._copy_tsv).pack(side=tk.RIGHT, padx=2)

        tbl_box = ttk.Frame(self, padding=(10, 2))
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(tbl_box, columns=("matname",), show="headings", selectmode="browse")
        sb_y = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.tree.yview)
        sb_x = ttk.Scrollbar(tbl_box, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree.tag_configure("even", background="#ffffff")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.bind("<Button-3>", self._on_right_click)

        self.lbl_footer = ttk.Label(
            self, text="", font=("Segoe UI", 9, "bold"), foreground="#1e293b", padding=(10, 5)
        )
        self.lbl_footer.pack(side=tk.BOTTOM, fill=tk.X)

    def _compute_col_defs(self):
        cols = [
            ("matname", "Наименование (MATNAME)", 370, tk.W, True, "text"),
            ("matart",  "Артикул",                135, tk.W, False, "text"),
        ]
        if self.meta.get("has_kon") and not self.var_group.get():
            cols.append(("kon_str", "К", 48, tk.CENTER, False, "number"))
        elif self.meta.get("has_kon") and self.var_scope.get() == "ORDER":
            cols.append(("kon_str", "Констр.", 74, tk.CENTER, False, "text"))
        cols.append(("kolvo", "Кол-во", 92, tk.E, False, "number"))
        if self.meta.get("has_kolvoclear"):
            cols.append(("kolvoclear", "Чист. кол.", 92, tk.E, False, "number"))
        cols.append(("edizm", "Ед. изм.", 68, tk.CENTER, False, "text"))
        if self.meta.get("has_color"):
            cols.append(("matcolor", "Цвет", 150, tk.W, False, "text"))
        if self.meta.get("has_razdel"):
            cols.append(("razdel", "Раздел", 130, tk.W, False, "text"))
        return cols

    def _configure_columns(self):
        self.col_defs = self._compute_col_defs()
        col_ids = [c[0] for c in self.col_defs]
        self.tree.configure(columns=col_ids)
        for cid, title, w, anc, stretch, _ctype in self.col_defs:
            self.tree.heading(cid, text=title, command=lambda c=cid: self._sort_by(c))
            self.tree.column(cid, width=w, minwidth=44, anchor=anc, stretch=stretch)

    def _reload_data(self):
        use_kon = (self.var_scope.get() == "KON") and self.has_construction
        try:
            rows, meta = fetch_base3_materials(
                self.zaknum,
                konnum=(self.konnum if use_kon else None),
                konid=(self.konid if use_kon else None),
                group_identical=bool(self.var_group.get()),
            )
        except Exception as e:
            messagebox.showerror("Ошибка чтения BASE3", f"Не удалось загрузить материалы из BASE3:\n{e}", parent=self)
            return

        self.rows_all = rows
        self.meta = meta
        self.column_filters.clear()
        self._configure_columns()

        if use_kon:
            kon_lbl = f"К{self.konnum}" if self.konnum > 0 else f"ID {self.konid}"
            title = f"Материалы (BASE3) — Заказ {self.zaknum}, конструкция {kon_lbl}"
            banner = f"🧾 Материалы из BASE3   •   Заказ: {self.zaknum}   •   Конструкция: {kon_lbl}"
        else:
            title = f"Материалы (BASE3) — Заказ {self.zaknum}"
            banner = f"🧾 Материалы из BASE3   •   Весь заказ: {self.zaknum}"
        if self.title_suffix:
            banner += f"   •   {self.title_suffix}"
        self.title(title)
        self.lbl_header.configure(text=banner)

        self._render_rows()

    def _reset_filters(self):
        self.var_search.set("")
        self.column_filters.clear()
        self._render_rows()

    def _sort_by(self, col_id):
        if self.sort_col == col_id:
            self.sort_desc = not self.sort_desc
        else:
            self.sort_col = col_id
            self.sort_desc = False
        self._render_rows()

    def _sort_by_dir(self, col_id, descending=False):
        self.sort_col = col_id
        self.sort_desc = bool(descending)
        self._render_rows()

    def _row_display_val(self, row, col_id):
        if col_id in ("kolvo", "kolvoclear"):
            return _fmt_qty_clean(row.get(col_id))
        return clean_str(row.get(col_id))

    def _render_rows(self):
        ctype_map = {c[0]: c[5] for c in self.col_defs}
        for cid, base_title, _w, _anc, _str, _ct in self.col_defs:
            mark = " ⧩" if cid in self.column_filters else ""
            arrow = (" ▼" if self.sort_desc else " ▲") if cid == self.sort_col else ""
            self.tree.heading(cid, text=base_title + mark + arrow)

        q = self.var_search.get().strip().lower()
        filtered = []
        for r in self.rows_all:
            if q:
                hay = " ".join(clean_str(r.get(k)) for k in ("matname", "matart", "matcolor", "razdel", "edizm")).lower()
                if q not in hay:
                    continue
            ok = True
            for fcol, flt in self.column_filters.items():
                ct = ctype_map.get(fcol, "text")
                raw_v = r.get(fcol) if ct == "number" else self._row_display_val(r, fcol)
                if not eval_column_filter(raw_v, flt, col_type=ct):
                    ok = False
                    break
            if ok:
                filtered.append(r)

        sc = self.sort_col if self.sort_col in ctype_map else "matname"
        if ctype_map.get(sc) == "number":
            filtered.sort(
                key=lambda r: (
                    _to_float_safe(r.get(sc)) if _to_float_safe(r.get(sc)) is not None else -1e18,
                    _natural_sort_ru(r.get("matname")),
                ),
                reverse=self.sort_desc,
            )
        else:
            filtered.sort(
                key=lambda r: (
                    _natural_sort_ru(r.get(sc)),
                    _natural_sort_ru(r.get("matname")),
                    _natural_sort_ru(r.get("matart")),
                ),
                reverse=self.sort_desc,
            )

        self.rows_displayed = filtered
        self.tree.delete(*self.tree.get_children())
        totals_by_ed = {}
        for idx, r in enumerate(filtered):
            vals = tuple(self._row_display_val(r, c[0]) for c in self.col_defs)
            self.tree.insert("", tk.END, values=vals, tags=("even" if idx % 2 == 0 else "odd",))
            ed = clean_str(r.get("edizm")) or "—"
            totals_by_ed[ed] = totals_by_ed.get(ed, 0.0) + float(r.get("kolvo") or 0.0)

        ed_parts = [f"{ed}: {_fmt_qty_clean(tot) or '0'}" for ed, tot in sorted(totals_by_ed.items()) if abs(tot) > 1e-9]
        ed_txt = "  |  Суммы: " + " • ".join(ed_parts[:6]) if ed_parts else ""
        flt_info = f" (из {len(self.rows_all)})" if (q or self.column_filters) else ""
        mode_txt = "сгруппировано" if self.var_group.get() else "по строкам BASE3"
        self.lbl_footer.configure(
            text=f"Позиций: {len(filtered)}{flt_info} [{mode_txt}]{ed_txt}"
        )

    def _on_right_click(self, event):
        region = self.tree.identify("region", event.x, event.y)
        if region == "heading":
            return "break"
        if region not in ("cell", "tree"):
            return
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
            self.tree.focus(iid)
        col_ident = self.tree.identify_column(event.x)
        try:
            c_idx = int(col_ident.lstrip("#")) - 1
        except Exception:
            c_idx = 0
        if not (0 <= c_idx < len(self.col_defs)):
            c_idx = 0
        cid, ctitle, _w, _anc, _str, ctype = self.col_defs[c_idx]
        vals = self.tree.item(iid, "values") or ()
        cdisp = clean_str(vals[c_idx] if c_idx < len(vals) else "")

        def _apply_f(col_id, flt):
            self.column_filters[col_id] = merge_column_filter(self.column_filters.get(col_id), flt)
            self._render_rows()

        def _clear_f(col_id):
            self.column_filters.pop(col_id, None)
            self._render_rows()

        show_access_cell_menu(
            self, event.x_root, event.y_root,
            col_id=cid,
            col_title=ctitle,
            col_type=ctype,
            cell_display=cdisp,
            has_col_filter=(cid in self.column_filters),
            has_any_filter=bool(self.column_filters),
            on_sort=self._sort_by_dir,
            on_apply_filter=_apply_f,
            on_clear_col_filter=_clear_f,
            on_clear_all_filters=self._reset_filters,
            copy_order_value=self.zaknum,
        )
        return "break"

    def _copy_tsv(self):
        if not self.rows_displayed:
            return
        lines = ["\t".join(c[1] for c in self.col_defs)]
        for r in self.rows_displayed:
            lines.append("\t".join(self._row_display_val(r, c[0]) for c in self.col_defs))
        text = "\n".join(lines)
        try:
            top = self.winfo_toplevel()
            top.clipboard_clear()
            top.clipboard_append(text)
            self.lbl_footer.configure(
                text=f"✅ Скопировано в буфер ({len(self.rows_displayed)} поз.) — можно вставлять в Excel"
            )
        except Exception as e:
            messagebox.showerror("Буфер обмена", str(e), parent=self)

    def _export_excel(self):
        if not self.rows_displayed:
            messagebox.showwarning("Excel", "Нет данных для выгрузки.", parent=self)
            return
        use_kon = (self.var_scope.get() == "KON") and self.has_construction
        tag = f"{self.zaknum}_K{self.konnum}" if (use_kon and self.konnum > 0) else self.zaknum
        safe_tag = re.sub(r"[^A-Za-zА-Яа-я0-9_-]", "_", tag)
        dst = filedialog.asksaveasfilename(
            parent=self,
            title="Сохранить материалы BASE3 в Excel",
            defaultextension=".xlsx",
            initialfile=f"Materials_{safe_tag}_{date.today().strftime('%Y%m%d')}.xlsx",
            filetypes=[("Excel файлы", "*.xlsx")],
        )
        if not dst:
            return
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            from openpyxl.utils import get_column_letter

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Материалы BASE3"

            hdr_fill = PatternFill("solid", fgColor="1E293B")
            hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            body_font = Font(name="Calibri", size=10, color="0F172A")
            thin = Side(style="thin", color="CBD5E1")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            scope_txt = f"Заказ {self.zaknum}, конструкция К{self.konnum}" if (use_kon and self.konnum > 0) else f"Заказ {self.zaknum}"
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(self.col_defs))
            tc = ws.cell(row=1, column=1, value=f"Материалы из BASE3 — {scope_txt} | Позиций: {len(self.rows_displayed)}")
            tc.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            tc.fill = PatternFill("solid", fgColor="0F172A")
            ws.row_dimensions[1].height = 24

            for ci, (cid, ctitle, w_px, _anc, _str, _ct) in enumerate(self.col_defs, start=1):
                c = ws.cell(row=2, column=ci, value=ctitle)
                c.fill, c.font, c.border = hdr_fill, hdr_font, border
                c.alignment = Alignment(horizontal="center", vertical="center")
                ws.column_dimensions[get_column_letter(ci)].width = max(10, round(w_px / 7.2, 1))
            ws.row_dimensions[2].height = 24

            for ri, r in enumerate(self.rows_displayed, start=3):
                for ci, (cid, _ctitle, _w, _anc, _str, ctype) in enumerate(self.col_defs, start=1):
                    if cid in ("kolvo", "kolvoclear"):
                        val = round(float(r.get(cid) or 0.0), 3)
                    else:
                        val = self._row_display_val(r, cid)
                    c = ws.cell(row=ri, column=ci, value=val)
                    c.font, c.border = body_font, border
                    if cid in ("kolvo", "kolvoclear"):
                        c.number_format = "#,##0.###"
                        c.alignment = Alignment(horizontal="right")

            ws.freeze_panes = "A3"
            ws.auto_filter.ref = f"A2:{get_column_letter(len(self.col_defs))}{2 + len(self.rows_displayed)}"
            wb.save(dst)
            self.lbl_footer.configure(text=f"✅ Выгружено в Excel: {dst}")
        except Exception as e:
            messagebox.showerror("Ошибка экспорта Excel", str(e), parent=self)


def show_base3_materials_dialog(parent, zaknum, konnum=None, konid=None, title_suffix=""):
    """Открывает окно со списком материалов из CCALC.BASE3 (для заказа или конструкции)."""
    zk = clean_str(zaknum)
    if not zk:
        messagebox.showwarning("Материалы", "Не указан номер заказа.", parent=parent)
        return None
    return Base3MaterialsDialog(parent, zk, konnum=konnum, konid=konid, title_suffix=title_suffix)
