# -*- coding: utf-8 -*-
"""
Модуль 19: glass_cnc_export.py (Версия 6.5)
Выгрузка карт 2D-раскроя стекла на стол ЧПУ в формате Optima / Bottero HEX:
  [P1H1R7D50R57D0X...Y...Z...W...Q...]
Особенности:
  - Все размеры в десятых долях миллиметра в верхнем регистре HEX (3208.0 мм -> 7D50);
  - Автоматическая реконструкция 5-уровневого гильотинного дерева X->Y->Z->W->Q;
  - Группировка идентичных подряд идущих листов в диапазон (H2-4);
  - Встроенный верификатор (обратное декодирование и сверка всех деталей перед записью);
  - Tkinter-диалог выгрузки с выбором материалов, формата стола (3208×2248 или полный),
    предпросмотром CNC-кода и сохранением файлов вида Z{раскрой}-{код}.
"""

from __future__ import annotations

import re
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from glass_engine import MethodResult, SheetPlan

LEVEL_CMDS = ("X", "Y", "Z", "W", "Q")


def _to_hex10(mm_val: float) -> str:
    v = int(round(mm_val * 10.0))
    if v <= 0:
        raise ValueError(f"Некорректный размер для ЧПУ: {mm_val}")
    return f"{v:X}"


def _find_guillotine_cuts(
    rects: list[tuple[int, int, int, int]],
    axis: str,
    x0: int,
    y0: int,
    w: int,
    h: int,
) -> list[int]:
    if axis == "V":
        start, end = x0, x0 + w
        cands = sorted({r[0] for r in rects} | {r[0] + r[2] for r in rects})
        return [cx for cx in cands if start < cx < end and not any(r[0] < cx < r[0] + r[2] for r in rects)]
    start, end = y0, y0 + h
    cands = sorted({r[1] for r in rects} | {r[1] + r[3] for r in rects})
    return [cy for cy in cands if start < cy < end and not any(r[1] < cy < r[1] + r[3] for r in rects)]


def _emit_tree(
    rects: list[tuple[int, int, int, int]],
    x0: int,
    y0: int,
    w: int,
    h: int,
    level: int,
    out_tokens: list[tuple[str, int]],
) -> None:
    if not rects:
        return
    if len(rects) == 1:
        rx, ry, rw, rh = rects[0]
        if rx == x0 and ry == y0 and rw == w and rh == h:
            return
    if level >= len(LEVEL_CMDS):
        raise ValueError(
            f"Превышена глубина резов ЧПУ (>5 уровней X/Y/Z/W/Q) в области {w}×{h} ({len(rects)} дет.). "
            "Выберите другой способ раскроя (например, 1, 2, 5 или 7)."
        )

    cmd = LEVEL_CMDS[level]
    axis = "V" if (level % 2 == 0) else "H"
    cuts = _find_guillotine_cuts(rects, axis, x0, y0, w, h)

    if axis == "V":
        edges = [x0] + cuts + [x0 + w]
        intervals = [
            (a, b, [r for r in rects if r[0] >= a and r[0] + r[2] <= b])
            for a, b in zip(edges[:-1], edges[1:])
        ]
        while intervals and not intervals[-1][2]:
            intervals.pop()
        if len(intervals) == 1 and intervals[0][0] == x0 and intervals[0][1] == x0 + w:
            out_tokens.append((cmd, w))
            _emit_tree(intervals[0][2], x0, y0, w, h, level + 1, out_tokens)
        else:
            for a, b, sub in intervals:
                sw = b - a
                out_tokens.append((cmd, sw))
                if sub:
                    _emit_tree(sub, a, y0, sw, h, level + 1, out_tokens)
    else:
        edges = [y0] + cuts + [y0 + h]
        intervals = [
            (a, b, [r for r in rects if r[1] >= a and r[1] + r[3] <= b])
            for a, b in zip(edges[:-1], edges[1:])
        ]
        while intervals and not intervals[-1][2]:
            intervals.pop()
        if len(intervals) == 1 and intervals[0][0] == y0 and intervals[0][1] == y0 + h:
            out_tokens.append((cmd, h))
            _emit_tree(intervals[0][2], x0, y0, w, h, level + 1, out_tokens)
        else:
            for a, b, sub in intervals:
                sh = b - a
                out_tokens.append((cmd, sh))
                if sub:
                    _emit_tree(sub, x0, a, w, sh, level + 1, out_tokens)


def decode_optima_body_to_leaves(body_str: str) -> list[tuple[int, int]]:
    """Декодирует строку формата R...R...X...Y...Z...W...Q... обратно в список (w, h) для верификации."""
    toks = re.findall(r"([A-Z])([0-9A-F]+)", body_str)
    if len(toks) < 2 or toks[0][0] != "R" or toks[1][0] != "R":
        raise ValueError("Некорректный заголовок R/R.")
    w_tot = int(toks[0][1], 16) / 10.0
    h_tot = int(toks[1][1], 16) / 10.0

    cmd_lvl = {"X": 0, "Y": 1, "Z": 2, "W": 3, "Q": 4}
    root = {"lvl": -1, "w": w_tot, "h": h_tot, "children": []}
    stack = [root]
    for cmd, val in toks[2:]:
        lvl = cmd_lvl[cmd]
        mm_v = int(val, 16) / 10.0
        while stack[-1]["lvl"] >= lvl:
            stack.pop()
        parent = stack[-1]
        node = {
            "lvl": lvl,
            "w": mm_v if lvl % 2 == 0 else parent["w"],
            "h": parent["h"] if lvl % 2 == 0 else mm_v,
            "children": [],
        }
        parent["children"].append(node)
        stack.append(node)

    leaves: list[tuple[int, int]] = []

    def _collect(n: dict) -> None:
        if not n["children"]:
            leaves.append((int(round(n["w"])), int(round(n["h"]))))
        else:
            for ch in n["children"]:
                _collect(ch)

    for ch in root["children"]:
        _collect(ch)
    return leaves


def encode_sheet_plan_body(
    plan: SheetPlan,
    edge_deduct_mm: int = 2,
) -> tuple[str, int, int]:
    """
    Кодирует один SheetPlan в тело строки стола ЧПУ: R<W>R<H>X...Y...Z...W...Q...
    edge_deduct_mm=2 переводит 3210×2250 -> 3208×2248 (как в Opty-Win).
    Возвращает: (body_str, table_w, table_h).
    """
    if not plan.placements:
        raise ValueError(f"Лист #{plan.sheet_idx} пуст.")

    table_w = plan.sheet_w - edge_deduct_mm
    table_h = plan.sheet_h - edge_deduct_mm

    # В SheetPlan детали прижаты к (trim_mm, trim_mm); переводим в систему стола от (0, 0)
    min_x = min(p.x for p in plan.placements)
    min_y = min(p.y for p in plan.placements)
    rects = [(p.x - min_x, p.y - min_y, p.w, p.h) for p in plan.placements]

    used_w = max(r[0] + r[2] for r in rects)
    used_h = max(r[1] + r[3] for r in rects)
    if used_w > table_w or used_h > table_h:
        # Автоматический откат на полный формат листа, если детали занимают > sheet_w - 2
        if used_w <= plan.sheet_w and used_h <= plan.sheet_h:
            table_w, table_h = plan.sheet_w, plan.sheet_h
        else:
            raise ValueError(
                f"Лист #{plan.sheet_idx}: раскладка {used_w}×{used_h} мм превышает формат стола {table_w}×{table_h} мм."
            )

    tokens: list[tuple[str, int]] = []
    _emit_tree(rects, 0, 0, table_w, table_h, 0, tokens)
    body = f"R{_to_hex10(table_w)}R{_to_hex10(table_h)}" + "".join(f"{c}{_to_hex10(v)}" for c, v in tokens)

    # Обязательная обратная верификация
    decoded_leaves = decode_optima_body_to_leaves(body)
    orig_dims = sorted((p.w, p.h) for p in plan.placements)
    if sorted(decoded_leaves) != orig_dims:
        raise ValueError(
            f"Лист #{plan.sheet_idx}: ошибка верификации CNC-дерева "
            f"(ожидалось {len(orig_dims)} дет., декодировано {len(decoded_leaves)})."
        )

    return body, table_w, table_h


def build_optima_cnc_text(
    plans: list[SheetPlan],
    edge_deduct_mm: int = 2,
    compress_repeats: bool = True,
) -> tuple[str, int]:
    """
    Формирует полный текст файла выгрузки на стол ЧПУ (CRLF).
    Возвращает: (текст_файла, кол-во_строк_программ).
    """
    bodies: list[str] = []
    for pl in plans:
        body, _, _ = encode_sheet_plan_body(pl, edge_deduct_mm=edge_deduct_mm)
        bodies.append(body)

    lines: list[str] = []
    i = 0
    sheet_num = 1
    while i < len(bodies):
        b = bodies[i]
        j = i + 1
        if compress_repeats:
            while j < len(bodies) and bodies[j] == b:
                j += 1
        cnt = j - i
        h_tag = f"{sheet_num:X}" if cnt == 1 else f"{sheet_num:X}-{sheet_num + cnt - 1:X}"
        lines.append(f"[P1H{h_tag}{b}]")
        sheet_num += cnt
        i = j

    return "\r\n".join(lines) + "\r\n", len(lines)


def make_cnc_filename(raskroi_num: str | None, batch_code: str) -> str:
    """
    Формирует короткое латинское имя файла для стола раскроя (без расширения, как Z575-1N / Z575-4i).
    """
    r_clean = re.sub(r"[^0-9A-Za-z]", "", str(raskroi_num or "0")) or "0"
    trans = {
        "Нейтральный": "N", "Серый": "S", "Бронза": "B", "Серебро": "Sr",
        "Золото": "G", "Синий": "Bl", "Голубой": "Lb", "Зеленый": "Gr",
        "Графит": "Gf", "без цвета": "X",
    }
    code = batch_code.strip()
    m = re.match(r"^([^\[]+)\[([^\]]+)\]$", code)
    if m:
        base = m.group(1).strip()
        col = m.group(2).strip()
        suffix = trans.get(col, re.sub(r"[^0-9A-Za-z]", "", col)[:3] or "C")
        tag = f"{base}{suffix}"
    else:
        tag = code
    tag = re.sub(r"[^0-9A-Za-z_-]", "", tag) or "G"
    return f"Z{r_clean}-{tag}"


class GlassCNCExportDialog(tk.Toplevel):
    """Диалог выгрузки раскроя на стол ЧПУ с предпросмотром кода и проверкой дерева резов."""

    def __init__(
        self,
        parent: tk.Misc,
        raskroi_num: str | None,
        active_result_by_batch: dict[str, MethodResult],
        base_code_by_batch: dict[str, str],
        sandwich_codes: set[str],
    ) -> None:
        super().__init__(parent)
        self.title(f"Выгрузка на стол раскроя (Optima / Bottero HEX) — Раскрой № {raskroi_num or '—'}")
        self.geometry("1040x620")
        self.minsize(880, 500)
        self.transient(parent.winfo_toplevel())
        self.grab_set()

        self.raskroi_num = raskroi_num
        self.active_result_by_batch = active_result_by_batch
        self.base_code_by_batch = base_code_by_batch
        self.sandwich_codes = sandwich_codes

        self._generated: dict[str, tuple[str, str]] = {}  # batch_code -> (filename, cnc_text)
        self._row_vars: list[tuple[str, tk.BooleanVar, tk.StringVar]] = []

        self._build_ui()
        self._regenerate_all()

    def _build_ui(self) -> None:
        top = ttk.Frame(self, padding=8)
        top.pack(fill=tk.X)

        self.v_edge_mode = tk.StringVar(value="opti_2mm")
        ttk.Label(top, text="Формат листа ЧПУ:", font=("Segoe UI", 9, "bold")).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Radiobutton(
            top, text="3208×2248 (−2 мм, как Opty-Win)", variable=self.v_edge_mode,
            value="opti_2mm", command=self._regenerate_all,
        ).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(
            top, text="Полный размер (3210×2250)", variable=self.v_edge_mode,
            value="full", command=self._regenerate_all,
        ).pack(side=tk.LEFT, padx=4)

        self.v_compress = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            top, text="Объединять одинаковые листы (H2-4)", variable=self.v_compress,
            command=self._regenerate_all,
        ).pack(side=tk.LEFT, padx=12)

        paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 6))

        # Левая панель: список материалов и имен файлов
        left = ttk.LabelFrame(paned, text="Файлы к выгрузке", padding=6)
        paned.add(left, weight=2)

        hdr = ttk.Frame(left)
        hdr.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(hdr, text="Выгр.", width=5, font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        ttk.Label(hdr, text="Материал / Цвет", width=19, font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        ttk.Label(hdr, text="Имя файла", width=16, font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        ttk.Label(hdr, text="Статус", font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT, padx=4)

        self.status_labels: dict[str, ttk.Label] = {}
        for b_code in sorted(self.active_result_by_batch.keys()):
            base_c = self.base_code_by_batch.get(b_code, b_code)
            is_sd = base_c in self.sandwich_codes
            v_chk = tk.BooleanVar(value=not is_sd)
            v_fn = tk.StringVar(value=make_cnc_filename(self.raskroi_num, b_code))
            self._row_vars.append((b_code, v_chk, v_fn))

            row_f = ttk.Frame(left)
            row_f.pack(fill=tk.X, pady=2)
            ttk.Checkbutton(row_f, variable=v_chk).pack(side=tk.LEFT, padx=(2, 6))
            btn_mat = ttk.Button(
                row_f, text=b_code, width=18,
                command=lambda bc=b_code: self._show_preview(bc),
            )
            btn_mat.pack(side=tk.LEFT, padx=2)
            ttk.Entry(row_f, textvariable=v_fn, width=16).pack(side=tk.LEFT, padx=4)
            lbl_st = ttk.Label(row_f, text="...", font=("Segoe UI", 8))
            lbl_st.pack(side=tk.LEFT, padx=4)
            self.status_labels[b_code] = lbl_st

        # Правая панель: предпросмотр CNC-кода
        right = ttk.LabelFrame(paned, text="Предпросмотр файла ЧПУ (кликните по материалу слева)", padding=6)
        paned.add(right, weight=3)

        self.txt_preview = tk.Text(right, font=("Consolas", 9), wrap="none", bg="#0f172a", fg="#e2e8f0", padx=8, pady=8)
        sb_y = ttk.Scrollbar(right, orient=tk.VERTICAL, command=self.txt_preview.yview)
        sb_x = ttk.Scrollbar(right, orient=tk.HORIZONTAL, command=self.txt_preview.xview)
        self.txt_preview.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.txt_preview.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Нижняя панель выбора папки и выгрузки
        bot = ttk.Frame(self, padding=8)
        bot.pack(fill=tk.X)
        ttk.Label(bot, text="Папка выгрузки:").pack(side=tk.LEFT, padx=(0, 4))
        default_dir = str(Path(__file__).resolve().parent / "CNC_GLASS")
        self.v_dir = tk.StringVar(value=default_dir)
        ttk.Entry(bot, textvariable=self.v_dir, width=54).pack(side=tk.LEFT, padx=4)
        ttk.Button(bot, text="📁 Выбрать...", command=self._choose_dir).pack(side=tk.LEFT, padx=3)

        ttk.Button(bot, text="Закрыть", command=self.destroy).pack(side=tk.RIGHT, padx=4)
        ttk.Button(bot, text="📤 Сохранить файлы на стол ЧПУ", command=self._export_files).pack(side=tk.RIGHT, padx=4)

    def _choose_dir(self) -> None:
        d = filedialog.askdirectory(initialdir=self.v_dir.get(), title="Выберите папку для выгрузки ЧПУ", parent=self)
        if d:
            self.v_dir.set(d)

    def _regenerate_all(self) -> None:
        self._generated.clear()
        deduct = 2 if self.v_edge_mode.get() == "opti_2mm" else 0
        compress = self.v_compress.get()
        first_ok = None

        for b_code, _v_chk, v_fn in self._row_vars:
            res = self.active_result_by_batch[b_code]
            try:
                cnc_text, n_lines = build_optima_cnc_text(res.plans, edge_deduct_mm=deduct, compress_repeats=compress)
                self._generated[b_code] = (v_fn.get().strip(), cnc_text)
                self.status_labels[b_code].config(text=f"✓ OK ({len(res.plans)} л., {n_lines} стр.)", foreground="#15803d")
                if first_ok is None:
                    first_ok = b_code
            except Exception as exc:
                self.status_labels[b_code].config(text=f"⚠ {str(exc)[:34]}", foreground="#b91c1c")

        if first_ok:
            self._show_preview(first_ok)

    def _show_preview(self, b_code: str) -> None:
        self.txt_preview.delete("1.0", tk.END)
        item = self._generated.get(b_code)
        if not item:
            self.txt_preview.insert("1.0", f"Для материала '{b_code}' не удалось сформировать CNC-файл.\nПопробуйте другой способ раскроя.")
            return
        fn, txt = item
        self.txt_preview.insert("1.0", f"; Материал: {b_code} | Файл: {fn}\n; Строк: {len(txt.splitlines())}\n\n{txt}")

    def _export_files(self) -> None:
        out_dir = Path(self.v_dir.get().strip())
        try:
            out_dir.mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            messagebox.showerror("Ошибка папки", f"Не удалось создать папку:\n{exc}", parent=self)
            return

        written = []
        skipped = []
        for b_code, v_chk, v_fn in self._row_vars:
            if not v_chk.get():
                continue
            item = self._generated.get(b_code)
            if not item:
                skipped.append(b_code)
                continue
            fname = v_fn.get().strip() or make_cnc_filename(self.raskroi_num, b_code)
            target = out_dir / fname
            target.write_bytes(item[1].encode("ascii"))
            written.append(fname)

        if not written:
            messagebox.showwarning("Нечего выгружать", "Не выбрано ни одного корректного материала.", parent=self)
            return

        msg = f"Выгружено файлов в {out_dir}:\n• " + "\n• ".join(written)
        if skipped:
            msg += "\n\nПропущено из-за ошибок глубины резов: " + ", ".join(skipped)
        messagebox.showinfo("Выгрузка завершена", msg, parent=self)