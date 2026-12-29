# -*- coding: utf-8 -*-
"""
Модуль 12: nakl_raskroy.py (v7.9 / NAKL7.9-ERP — шпросы исключены из этикеток раскроя ПВХ)
Движок термоэтикеток (100x35 мм, HPRT LPG4) с чистой векторной генерацией эскизов
из MySQL (`CCALC`.`BASE7`, `BASE8`, `BASE3`, `BASE6`) и прямой GDI-печатью:
  - контуры рам, порогов, импостов, штульпов, створок и арок (GEOMETRY);
  - подсветка текущей детали сплошной заливкой и настраиваемой толщиной линии (`vec_highlight_line_w`);
  - сплошные линии открывания (`vec_open_line_w`), ручки, оконные и дверные петли;
  - отображение заполнения из BASE6 (сэндвич СД24/СД32, СП <толщина>-1К/2К + -S<цвет> + -I);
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

import config_db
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
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.colors import black, white
    from reportlab.pdfgen.canvas import Canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.utils import ImageReader
except ImportError:
    A4 = mm = black = white = Canvas = pdfmetrics = TTFont = ImageReader = None
    MISSING_DEPS.append("reportlab")

try:
    import pypdfium2 as pdfium
except ImportError:
    pdfium = None
    MISSING_DEPS.append("pypdfium2")


VERSION = 'NAKL7.9-ERP'
DEFAULT_PRINTER = 'HPRT LPG4'
FIXED_WIN_ERP_DIR = Path(r'C:\ERP')


def _is_temp_or_meipass_path(path: Path) -> bool:
    """Возвращает True, если путь попадает во временную папку Temp/TMP или PyInstaller _MEIPASS."""
    try:
        p_norm = os.path.normcase(os.path.abspath(str(path)))
    except Exception:
        p_norm = str(path)

    meipass = getattr(sys, '_MEIPASS', None)
    if meipass:
        try:
            mp_norm = os.path.normcase(os.path.abspath(str(meipass)))
            if p_norm == mp_norm or p_norm.startswith(mp_norm + os.sep):
                return True
        except Exception:
            pass

    # Проверка сегментов пути на PyInstaller _MEI* (регистронезависимо на всех ОС)
    norm_slashed = p_norm.lower().replace('\\', '/')
    segments = [seg for seg in norm_slashed.split('/') if seg]
    if any(seg.startswith('_mei') for seg in segments):
        return True

    temp_roots = []
    for env_k in ('TEMP', 'TMP', 'TMPDIR'):
        ev = os.environ.get(env_k)
        if ev:
            temp_roots.append(ev)
    try:
        temp_roots.append(tempfile.gettempdir())
    except Exception:
        pass

    for tr in temp_roots:
        try:
            tr_norm = os.path.normcase(os.path.abspath(str(tr)))
            if p_norm == tr_norm or p_norm.startswith(tr_norm + os.sep):
                return True
        except Exception:
            continue
    return False


def _get_user_layout_path() -> Path:
    """Резервный локальный путь в профиле пользователя (только если C:\ERP недоступна для записи)."""
    if sys.platform == 'win32':
        base = os.environ.get('LOCALAPPDATA') or os.environ.get('APPDATA')
        base_dir = Path(base) if base else Path.home()
        return base_dir / 'WindowERP' / 'label_layout.json'
    return Path.home() / '.config' / 'WindowERP' / 'label_layout.json'


def _get_layout_candidates() -> list:
    """
    Возвращает упорядоченный список постоянных (не временных) путей для label_layout.json:
      - На Windows: всегда первым идёт C:\ERP\label_layout.json (при запуске .exe или если C:\ERP существует),
        затем папка рядом с sys.executable, затем config_db.get_app_path (если он НЕ в Temp/_MEI),
        затем %LOCALAPPDATA%\WindowERP\label_layout.json.
      - Любые пути в Temp / _MEIPASS жёстко отфильтровываются.
    """
    raw_list = []
    is_frozen = bool(getattr(sys, 'frozen', False))

    if sys.platform == 'win32':
        fixed_p = FIXED_WIN_ERP_DIR / 'label_layout.json'
        if is_frozen or FIXED_WIN_ERP_DIR.exists():
            raw_list.append(fixed_p)

        if is_frozen:
            try:
                raw_list.append(Path(sys.executable).resolve().parent / 'label_layout.json')
            except Exception:
                pass
        else:
            try:
                raw_list.append(Path(__file__).resolve().with_name('label_layout.json'))
            except Exception:
                pass
            if fixed_p not in raw_list:
                raw_list.append(fixed_p)
    else:
        if is_frozen:
            try:
                raw_list.append(Path(sys.executable).resolve().parent / 'label_layout.json')
            except Exception:
                pass
        else:
            try:
                raw_list.append(Path(__file__).resolve().with_name('label_layout.json'))
            except Exception:
                pass

    get_app_path_fn = getattr(config_db, 'get_app_path', None)
    if callable(get_app_path_fn):
        try:
            p_cfg = Path(get_app_path_fn('label_layout.json'))
            if str(p_cfg).strip():
                raw_list.append(p_cfg)
        except Exception:
            pass

    raw_list.append(_get_user_layout_path())

    result = []
    seen = set()
    for p in raw_list:
        if _is_temp_or_meipass_path(p):
            continue
        try:
            key = os.path.normcase(os.path.abspath(str(p)))
        except Exception:
            key = str(p).lower()
        if key not in seen:
            seen.add(key)
            result.append(p)

    if not result:
        result.append(FIXED_WIN_ERP_DIR / 'label_layout.json' if sys.platform == 'win32' else _get_user_layout_path())
    return result


def _get_primary_layout_path() -> Path:
    """Главный постоянный путь к label_layout.json (на Windows — C:\ERP\label_layout.json)."""
    return _get_layout_candidates()[0]


LAYOUT_FILE = _get_primary_layout_path()

ORIENT_ORDER = {'Л': 0, 'П': 1, 'В': 2, 'Н': 3}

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
    "vec_highlight_line_w": 2.1,
    "vec_show_dims": 1,
    "vec_highlight_part": 1,
    "vec_show_infill": 1,
    "vec_infill_vert_fs": 4.0,
    "print_offset_x": 0.0,
    "print_offset_y": 0.0,
    "stroke_w": 1.2,
    "frn_max_w": 45.0, "frn_max_lines": 3, "prim_max_lines": 2,
    "y_l1": 29.0, "y_l2": 25.5, "y_l3": 20.0,
    "y_l4": 16.5, "y_l4b": 13.5, "y_l4c": 10.5,
    "y_l7": 8.0, "y_l8": 5.0, "y_l8b": 2.5,
    "sz_zaknum": 24, "sz_role": 18, "sz_matname": 12, "sz_color": 12,
    "sz_length": 14, "sz_angles": 14, "sz_frn": 8, "sz_seal": 8,
    "sz_prim": 8, "sz_qr_val": 7, "sz_nofile": 7,
    "sz_ship_car": 13, "y_ship_car": 1.2
}

LAYOUT_LABELS = {
    "vec_line_w": "Эскиз: толщина линий контура (pt)",
    "vec_open_line_w": "Эскиз: толщина линий открывания (pt)",
    "vec_highlight_line_w": "Эскиз: толщина линии выделения (pt)",
    "vec_highlight_part": "Эскиз: подсветка текущей детали (0/1)",
    "vec_show_infill": "Эскиз: показывать заполнение СП/СД (0/1)",
    "vec_infill_vert_fs": "Эскиз: порог шрифта СП для поворота (pt)",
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
    "sz_prim": "Шрифт: Примечание (pt)", "sz_qr_val": "Шрифт: Код под QR (pt)",
    "sz_ship_car": "Шрифт: Отгрузка/Машина (pt)", "y_ship_car": "Y Отгрузка/Машина (мм)"
}

INT_KEYS = (
    {k for k in DEFAULT_LAYOUT if k.startswith('sz_')}
    | {'vec_show_dims', 'vec_highlight_part', 'vec_show_infill'}
)
LAYOUT = DEFAULT_LAYOUT.copy()

FONT_NAME, FONT_BOLD = 'LabelFont', 'LabelFont-Bold'
_FONTS_REGISTERED = False


def _pick_existing_layout_path():
    """Выбирает актуальный существующий label_layout.json среди постоянных (не временных) путей."""
    cands = _get_layout_candidates()
    existing = []
    for idx, p in enumerate(cands):
        if p.is_file():
            try:
                mt = p.stat().st_mtime
            except OSError:
                mt = 0.0
            # При равном времени модификации приоритет у первого (C:\ERP\label_layout.json)
            existing.append((mt, -idx, p))
    if existing:
        existing.sort(key=lambda item: (item[0], item[1]), reverse=True)
        return existing[0][2]
    return None


def load_layout():
    """Загружает настройки из C:\ERP\label_layout.json (или резервного постоянного пути), отбрасывая устаревшие ключи."""
    global LAYOUT_FILE
    src_path = _pick_existing_layout_path()
    if src_path is None:
        LAYOUT_FILE = _get_primary_layout_path()
        return None
    try:
        raw = json.loads(src_path.read_text(encoding='utf-8-sig'))
        if isinstance(raw, dict):
            for k, v in raw.items():
                if k in DEFAULT_LAYOUT:
                    LAYOUT[k] = v
        LAYOUT_FILE = src_path
        return src_path
    except Exception as e:
        print(f"Ошибка чтения конфига макета ({src_path}): {e}")
        return None


def save_layout():
    """
    Сохраняет настройки макета в постоянный файл label_layout.json:
      1) На Windows — в первую очередь в C:\ERP\label_layout.json (автоматически создавая C:\ERP при необходимости);
      2) Никогда не пишет во временную папку Temp или PyInstaller _MEIPASS;
      3) При отсутствии прав на запись в основной каталог использует %LOCALAPPDATA%\WindowERP\label_layout.json.
    Возвращает Path сохранённого файла.
    """
    global LAYOUT_FILE
    clean_cfg = {k: LAYOUT[k] for k in DEFAULT_LAYOUT}
    payload = json.dumps(clean_cfg, indent=2, ensure_ascii=False)

    targets = _get_layout_candidates()
    errors = []

    for idx, target in enumerate(targets):
        if _is_temp_or_meipass_path(target):
            continue
        tmp_target = target.with_name(f"{target.name}.{os.getpid()}.tmp")
        try:
            target.parent.mkdir(parents=True, exist_ok=True)
            tmp_target.write_text(payload, encoding='utf-8')
            os.replace(str(tmp_target), str(target))
            if not target.is_file():
                raise OSError("Файл не появился на диске после записи")
            LAYOUT_FILE = target

            # Синхронизируем другие уже существующие копии (например, в %LOCALAPPDATA%), чтобы не перебивали при чтении
            for other in targets[idx + 1:]:
                try:
                    if other.is_file() and os.path.normcase(os.path.abspath(str(other))) != os.path.normcase(os.path.abspath(str(target))):
                        other.write_text(payload, encoding='utf-8')
                except Exception:
                    pass
            return target
        except Exception as e:
            errors.append(f"{target}: {e}")
            try:
                if tmp_target.exists():
                    tmp_target.unlink()
            except Exception:
                pass

    raise OSError("Не удалось сохранить label_layout.json ни в один постоянный каталог:\n" + "\n".join(errors))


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
def _extract_glass_thickness_str(spname_raw, thickness=None):
    """Извлекает толщину стеклопакета (мм) из BASE6.THICKNESS или строки SPNAME."""
    if thickness is not None:
        try:
            tf = float(str(thickness).replace(',', '.').strip())
            if tf > 0:
                return str(int(round(tf)))
        except (ValueError, TypeError):
            pass

    s = clean_str(spname_raw)
    s_low = s.lower()
    if not s_low:
        return ''

    # 1. Ведущая толщина в начале SPNAME (например: '* 32 (4-10-4-10-4)', '24 (4-16-4)', 'СПО 24 ...')
    m_lead = re.match(r'^[\*\s]*(?:спд?|спо|сп)?\s*(\d{2})(?=\s|\(|мм|$)', s_low)
    if m_lead:
        v = int(m_lead.group(1))
        if 10 <= v <= 64:
            return str(v)

    # 2. Вычисление толщины суммой слоёв формулы (4-16-4 -> 24, 4солар-10-4-10-4энерго -> 32)
    m_par = re.search(r'\(([^)]+)\)', s_low)
    formula = m_par.group(1) if m_par else s_low
    parts_f = [tok.strip() for tok in formula.split('-') if tok.strip()]
    if len(parts_f) >= 3:
        vals = []
        valid = True
        for tok in parts_f:
            # Игнорируем хвостовые метки вида '2к', '1к' вне скобок
            if re.fullmatch(r'[123]\s*к', tok):
                continue
            m_tr = re.match(r'^(\d+)\.(\d+)\.(\d+)', tok)
            if m_tr:
                vals.append(float(m_tr.group(1)) + float(m_tr.group(2)) + float(m_tr.group(3)) * 0.38)
                continue
            m_num = re.match(r'^(\d+(?:[.,]\d+)?)', tok)
            if not m_num:
                valid = False
                break
            fv = float(m_num.group(1).replace(',', '.'))
            if fv <= 0 or fv > 30:
                valid = False
                break
            vals.append(fv)
        if valid and len(vals) >= 3:
            total = int(round(sum(vals)))
            if 10 <= total <= 64:
                return str(total)

    # 3. Явное указание «XX мм»
    m_mm = re.search(r'\b(\d{1,2})\s*мм\b', s_low)
    if m_mm:
        v = int(m_mm.group(1))
        if 4 <= v <= 64:
            return str(v)

    return ''


def format_infill_label(spname, colorname='', thickness=None):
    """
    Преобразует строку заполнения BASE6 в (kind, label):
      - Сэндвич: ('sandwich', 'СД24' / 'СД32' ...)
      - Стеклопакет: ('glass', '<толщина>-1К' / '<толщина>-2К' + ['-S<БукваЦвета>'] + ['-I'])
    """
    s = clean_str(spname)
    s_low = s.lower()
    if not s:
        return None, ''

    if 'сендвич' in s_low or 'сэндвич' in s_low or 'панел' in s_low:
        thick_str = ''
        if thickness is not None:
            try:
                tf = float(str(thickness).replace(',', '.').strip())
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

    thick_str = _extract_glass_thickness_str(s, thickness=thickness)
    prefix = f"{thick_str}-" if thick_str else ''

    suffixes = []
    if re.search(r'(?:солар|solar|(?:\d|\s)сол(?:\.|[^а-яё]|$))', s_low):
        col_clean = re.sub(r'^[^A-Za-zА-Яа-яЁё]+', '', clean_str(colorname))
        first_ch = col_clean[0].upper() if col_clean else ''
        lat_ch = CYR_TO_LAT_FIRST.get(first_ch, first_ch if ('A' <= first_ch <= 'Z') else '')
        suffixes.append(f"-S{lat_ch}")

    if re.search(r'(?:энерго|low-?e|\d+i\b)', s_low):
        suffixes.append("-I")

    return 'glass', prefix + kam + ''.join(suffixes)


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



def _norm_bc(val):
    """Нормализует штрих-код для сопоставления (убирает .0 и ведущие нули)."""
    s = clean_str(val)
    if not s:
        return ''
    if s.endswith('.0'):
        s = s[:-2]
    return s.lstrip('0') or '0'


def _to_int_safe(val):
    s = clean_str(val)
    if not s:
        return None
    if s.endswith('.0'):
        s = s[:-2]
    try:
        return int(s)
    except (ValueError, TypeError):
        return None


def _attach_code_detal_from_base7(parts):
    """Дозагружает точный CODE_DETAL из CCALC.BASE7 (с учётом ведущего нуля в штрих-коде и NUMIZDELIE)."""
    if not parts:
        return
    zaknums = sorted({
        clean_str(p.get('ZAKNUM')) for p in parts
        if clean_str(p.get('ZAKNUM')) and clean_str(p.get('ZAKNUM')) != 'DEMO-123'
        and not clean_str(p.get('CODE_DETAL'))
    })
    if not zaknums:
        return

    conn_s = None
    try:
        conn_s = connect_db(SRC_DB)
        by_bc, by_izd_el, by_el = {}, {}, {}
        chunk_size = 200
        with conn_s.cursor(dictionary=True) as cur_s:
            for start in range(0, len(zaknums), chunk_size):
                chunk = zaknums[start:start + chunk_size]
                ph = ", ".join(["%s"] * len(chunk))
                cur_s.execute(
                    f"SELECT ZAKNUM, KONID, KONNUM, NUMIZDELIE, ELEMID, BARCODE, CODE_DETAL "
                    f"FROM `{SRC_DB}`.`BASE7` "
                    f"WHERE ZAKNUM IN ({ph}) AND CODE_DETAL IS NOT NULL AND TRIM(CODE_DETAL) <> ''",
                    tuple(chunk),
                )
                for r in cur_s.fetchall():
                    zk = clean_str(r.get('ZAKNUM'))
                    cd = re.sub(r'\s+', ' ', clean_str(r.get('CODE_DETAL')))
                    if not zk or not cd:
                        continue
                    bc = _norm_bc(r.get('BARCODE'))
                    if bc:
                        by_bc[(zk, bc)] = cd
                    izd = _to_int_safe(r.get('NUMIZDELIE')) or 1
                    el = _to_int_safe(r.get('ELEMID'))
                    if el is not None:
                        for kv_raw in (r.get('KONID'), r.get('KONNUM')):
                            kv = _to_int_safe(kv_raw)
                            if kv is not None:
                                by_izd_el[(zk, kv, izd, el)] = cd
                                by_el.setdefault((zk, kv, el), cd)

        for p in parts:
            if clean_str(p.get('CODE_DETAL')):
                continue
            zk = clean_str(p.get('ZAKNUM'))
            cd = by_bc.get((zk, _norm_bc(p.get('DETAL')))) if clean_str(p.get('DETAL')) else None
            if not cd:
                kv = _to_int_safe(p.get('KONID'))
                if kv is None:
                    kv = _to_int_safe(p.get('KONNUM'))
                el = _to_int_safe(p.get('ELEMID'))
                if kv is not None and el is not None:
                    izd = _to_int_safe(p.get('NUMIZDELIE')) or 1
                    cd = by_izd_el.get((zk, kv, izd, el)) or by_el.get((zk, kv, el))
            if cd:
                p['CODE_DETAL'] = cd
    except Exception:
        pass
    finally:
        if conn_s:
            try:
                conn_s.close()
            except Exception:
                pass


def _format_role_label(rec):
    """Формирует метку конструкции/детали (из CODE_DETAL без дублирования направления; резервно KONNUM/KONID.OBJID)."""
    gri = str(rec.get('GRI') or '').strip().lower()
    letter = str((rec.get('ORIENT2') if gri == '3' else rec.get('ORIENT')) or '').strip()
    cd = re.sub(r'\s+', ' ', clean_str(rec.get('CODE_DETAL')))
    if cd:
        tokens = cd.split(' ')
        last_tok = tokens[-1].upper() if len(tokens) > 1 else ''
        if letter and last_tok not in ('Л', 'П', 'В', 'Н', 'L', 'R', 'T', 'B', 'H', 'V'):
            role = f"{cd} {letter}"
        else:
            role = cd
    else:
        k_val = rec.get('KONNUM') if rec.get('KONNUM') not in (None, '', 0, '0') else rec.get('KONID')
        role = f"K{k_val or ''}.{rec.get('OBJID') or ''}" + (f" {letter}" if letter else "")
    if _is_truthy_flag(rec.get('RUCHKA')) and 'рчк' not in role.lower():
        role += 'Рчк'
    return role


def _norm_cd_base(val):
    """Нормализует базовый код детали/створки (первый токен, верхний регистр, кир. К -> лат. K)."""
    s = re.sub(r'\s+', ' ', clean_str(val))
    if not s:
        return ''
    tok = s.split(' ')[0].upper()
    return tok.replace('К', 'K')


def _b8_row_rank(row):
    """Приоритет записи BASE8: выше — та, где заполнены TYPENAME и NAPRNAME (и меньший NAMEID)."""
    t = clean_str(row.get('TYPENAME'))
    n = clean_str(row.get('NAPRNAME'))
    nm = clean_str(row.get('NAME'))
    score = (2 if t else 0) + (1 if n else 0)
    has_name = 1 if nm else 0
    nid = _to_int_safe(row.get('NAMEID'))
    if nid is None:
        nid = _to_int_safe(row.get('id'))
    neg_nid = -(nid if nid is not None else 10**9)
    return (score, has_name, neg_nid)


def _merge_b8_best(existing, candidate):
    """Выбирает более полную запись BASE8, сохраняя NAME если у лучшей он пустой."""
    if existing is None:
        return dict(candidate)
    if _b8_row_rank(candidate) > _b8_row_rank(existing):
        merged = dict(candidate)
        if not clean_str(merged.get('NAME')) and clean_str(existing.get('NAME')):
            merged['NAME'] = existing.get('NAME')
        return merged
    merged = dict(existing)
    if not clean_str(merged.get('NAME')) and clean_str(candidate.get('NAME')):
        merged['NAME'] = candidate.get('NAME')
    return merged


def _infer_opening_from_sash_bars(sash_bars):
    """Резервное определение типа/направления открывания по OPENTYPE и положению ручки створки."""
    handle_orient = ''
    fallback_open_type = None
    for b in sash_bars or ():
        if _is_truthy_flag(b.get('RUCHKA')):
            o = clean_str(b.get('ORIENT')).upper()
            if o:
                handle_orient = o
        ot_raw = b.get('OPENTYPE')
        if ot_raw not in (None, '', '\\N'):
            ot_i = _to_int_safe(ot_raw)
            if ot_i is not None:
                fallback_open_type = ot_i
    tname, napr = '', ''
    if fallback_open_type == 4:
        tname = 'О'
    elif fallback_open_type in (1, 2, 3) or handle_orient:
        tname = 'П'
    if fallback_open_type == 2 or handle_orient == 'Л':
        napr = 'Пр'
    elif fallback_open_type == 1 or handle_orient == 'П':
        napr = 'Лв'
    return tname, napr


def _format_opening_pair(tname, napr):
    t = clean_str(tname)
    n = clean_str(napr)
    if t and n:
        return f"{t} – {n}"
    return t or n


def _attach_hardware_from_base8(parts):
    """
    Привязывает фурнитуру и вид/направление открывания (FRN_NAME, FRN_TYPENAME, FRN_NAPRNAME)
    из CCALC.BASE8 строго к КАЖДОЙ створке и КАЖДОМУ изделию (RAMAID) конструкции:
      • для деталей створки (PROFILTYPE = 2) — только фурнитура ИМЕННО этой створки;
      • для рамы / импоста / штульпа / порога — только фурнитура створок ЭТОГО ЖЕ изделия (RAMAID)
        слева направо (для створочного импоста внутри одной створки — только этой створки);
      • для рам и импостов глухих изделий (глухарей, где у RAMAID нет створок) и глухих конструкций —
        фурнитура НЕ печатается (поля остаются пустыми).
    Возвращает множество id(part) для деталей, по которым фурнитура окончательно определена
    (чтобы резервный CCALC_FRN / frn_map не перезаписывал глухари чужой фурнитурой).
    """
    resolved_part_ids = set()
    if not parts:
        return resolved_part_ids

    zaknums = sorted({
        clean_str(p.get('ZAKNUM')) for p in parts
        if clean_str(p.get('ZAKNUM')) and clean_str(p.get('ZAKNUM')) != 'DEMO-123'
    })
    if not zaknums:
        return resolved_part_ids

    conn_s = None
    try:
        conn_s = connect_db(SRC_DB)
        with conn_s.cursor(dictionary=True) as cur_s:
            cur_s.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`BASE8`")
            b8_cols = {c['Field'].upper(): c['Field'] for c in cur_s.fetchall()}
            if not b8_cols:
                return resolved_part_ids

            b8_sel = [
                f"`{b8_cols['ZAKNUM']}` AS ZAKNUM" if 'ZAKNUM' in b8_cols else "'' AS ZAKNUM",
                f"`{b8_cols['KONID']}` AS KONID" if 'KONID' in b8_cols else "NULL AS KONID",
                f"`{b8_cols['KONNUM']}` AS KONNUM" if 'KONNUM' in b8_cols else "NULL AS KONNUM",
                f"`{b8_cols['CODE_DETAL']}` AS CODE_DETAL" if 'CODE_DETAL' in b8_cols else "'' AS CODE_DETAL",
                f"`{b8_cols['NAME']}` AS NAME" if 'NAME' in b8_cols else "'' AS NAME",
                f"`{b8_cols['TYPENAME']}` AS TYPENAME" if 'TYPENAME' in b8_cols else "'' AS TYPENAME",
                f"`{b8_cols['NAPRNAME']}` AS NAPRNAME" if 'NAPRNAME' in b8_cols else "'' AS NAPRNAME",
                f"`{b8_cols['NAMEID']}` AS NAMEID" if 'NAMEID' in b8_cols else "NULL AS NAMEID",
            ]
            for opt_c in ('NUMIZDELIE', 'RAMAID', 'OBJID'):
                if opt_c in b8_cols:
                    b8_sel.append(f"`{b8_cols[opt_c]}` AS {opt_c}")
            order_b8 = f" ORDER BY `{b8_cols['NAMEID']}` ASC" if 'NAMEID' in b8_cols else ""

            b8_by_kon_izd_cd = {}  # (zk, k_val, izd, cd_base) -> best row
            b8_by_kon_cd = {}      # (zk, k_val, cd_base) -> best row
            b8_by_kon_obj = {}     # (zk, k_val, rama_id, obj_id) -> best row
            b8_all_by_kon = {}     # (zk, k_val) -> list of rows

            sashes = {}            # (zk, k_val, izd, rama_id, obj_id) -> {'bars': [...], 'min_x': float, 'bbox': ..., 'cds': set}
            b7_bc_to_sash = {}     # (zk, bc_norm) -> skey
            b7_el_to_sash = {}     # (zk, k_val, izd, elem_id) -> skey
            b7_cd_to_sash = {}     # (zk, k_val, cd_base) -> skey
            b7_bc_to_rama = {}     # (zk, bc_norm) -> rama_id
            b7_el_to_rama = {}     # (zk, k_val, izd, elem_id) -> rama_id
            b7_el_to_rama_any = {} # (zk, k_val, elem_id) -> rama_id
            b7_bc_to_mid = {}      # (zk, bc_norm) -> (mx, my) для створочных импостов
            b7_el_to_mid = {}      # (zk, k_val, izd, elem_id) -> (mx, my)
            b7_has_kon = set()     # (zk, k_val) — любая конструкция, присутствующая в BASE7 (в т.ч. глухари)

            chunk_size = 200
            for start in range(0, len(zaknums), chunk_size):
                chunk = zaknums[start:start + chunk_size]
                ph = ", ".join(["%s"] * len(chunk))

                # 1. Загружаем BASE8
                cur_s.execute(
                    f"SELECT {', '.join(b8_sel)} FROM `{SRC_DB}`.`BASE8` "
                    f"WHERE ZAKNUM IN ({ph}){order_b8}",
                    tuple(chunk),
                )
                for r8 in cur_s.fetchall():
                    zk = clean_str(r8.get('ZAKNUM'))
                    if not zk:
                        continue
                    cd_base = _norm_cd_base(r8.get('CODE_DETAL'))
                    izd_8 = _to_int_safe(r8.get('NUMIZDELIE'))
                    rama_8 = _to_int_safe(r8.get('RAMAID'))
                    obj_8 = _to_int_safe(r8.get('OBJID'))
                    k_vals = sorted({
                        kv for kv in (_to_int_safe(r8.get('KONID')), _to_int_safe(r8.get('KONNUM')))
                        if kv is not None
                    })
                    if not k_vals:
                        continue
                    for kv in k_vals:
                        b8_all_by_kon.setdefault((zk, kv), []).append(r8)
                        if cd_base:
                            b8_by_kon_cd[(zk, kv, cd_base)] = _merge_b8_best(
                                b8_by_kon_cd.get((zk, kv, cd_base)), r8
                            )
                            if izd_8 is not None:
                                b8_by_kon_izd_cd[(zk, kv, izd_8, cd_base)] = _merge_b8_best(
                                    b8_by_kon_izd_cd.get((zk, kv, izd_8, cd_base)), r8
                                )
                        if obj_8 is not None:
                            rk_o = (zk, kv, rama_8 if rama_8 is not None else 0, obj_8)
                            b8_by_kon_obj[rk_o] = _merge_b8_best(b8_by_kon_obj.get(rk_o), r8)

                # 2. Загружаем профили (1=рама, 2=створка, 3=импост) из BASE7:
                #    фиксируем наличие конструкции (включая глухари), точный RAMAID и группируем створки
                cur_s.execute(
                    f"SELECT ZAKNUM, KONID, KONNUM, NUMIZDELIE, RAMAID, OBJID, ELEMID, "
                    f"PROFILTYPE, BARCODE, CODE_DETAL, ORIENT, RUCHKA, OPENTYPE, GEOMETRY, GEOMETRYB "
                    f"FROM `{SRC_DB}`.`BASE7` "
                    f"WHERE ZAKNUM IN ({ph}) AND PROFILTYPE IN (1, 2, 3) "
                    f"AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%уплотн%'",
                    tuple(chunk),
                )
                for b7 in cur_s.fetchall():
                    zk = clean_str(b7.get('ZAKNUM'))
                    if not zk:
                        continue
                    k_primary = _to_int_safe(b7.get('KONID'))
                    if k_primary is None:
                        k_primary = _to_int_safe(b7.get('KONNUM'))
                    if k_primary is None:
                        continue
                    k_aliases = sorted({
                        kv for kv in (_to_int_safe(b7.get('KONID')), _to_int_safe(b7.get('KONNUM')))
                        if kv is not None
                    })
                    izd = _to_int_safe(b7.get('NUMIZDELIE')) or 1
                    rama_id = _to_int_safe(b7.get('RAMAID')) or 0
                    obj_id = _to_int_safe(b7.get('OBJID')) or 0
                    el = _to_int_safe(b7.get('ELEMID'))
                    ptype = _to_int_safe(b7.get('PROFILTYPE')) or 0
                    bc_norm = _norm_bc(b7.get('BARCODE'))
                    cd_base = _norm_cd_base(b7.get('CODE_DETAL'))

                    for kv in k_aliases:
                        b7_has_kon.add((zk, kv))
                    if bc_norm and rama_id > 0:
                        b7_bc_to_rama[(zk, bc_norm)] = rama_id
                    if el is not None and rama_id > 0:
                        for kv in k_aliases:
                            b7_el_to_rama[(zk, kv, izd, el)] = rama_id
                            b7_el_to_rama_any.setdefault((zk, kv, el), rama_id)

                    pts = parse_geometry_points(b7.get('GEOMETRY')) or parse_geometry_points(b7.get('GEOMETRYB'))

                    if ptype == 3 and pts:
                        mid = (
                            sum(pt[0] for pt in pts) / len(pts),
                            sum(pt[1] for pt in pts) / len(pts),
                        )
                        if bc_norm:
                            b7_bc_to_mid[(zk, bc_norm)] = mid
                        if el is not None:
                            for kv in k_aliases:
                                b7_el_to_mid[(zk, kv, izd, el)] = mid

                    if ptype != 2:
                        continue

                    skey = (zk, k_primary, izd, rama_id, obj_id)
                    slot = sashes.setdefault(skey, {
                        'bars': [], 'cds': set(), 'min_x': None, 'bbox': None, 'k_aliases': k_aliases,
                        'zk': zk, 'k_primary': k_primary, 'izd': izd, 'rama_id': rama_id, 'obj_id': obj_id,
                    })
                    slot['bars'].append(b7)
                    if cd_base:
                        slot['cds'].add(cd_base)
                        for kv in k_aliases:
                            b7_cd_to_sash.setdefault((zk, kv, cd_base), skey)
                    if bc_norm:
                        b7_bc_to_sash[(zk, bc_norm)] = skey
                    if el is not None:
                        for kv in k_aliases:
                            b7_el_to_sash[(zk, kv, izd, el)] = skey

                    if pts:
                        xs_p = [pt[0] for pt in pts]
                        ys_p = [pt[1] for pt in pts]
                        mx, my, Mx, My = min(xs_p), min(ys_p), max(xs_p), max(ys_p)
                        if slot['min_x'] is None or mx < slot['min_x']:
                            slot['min_x'] = mx
                        if slot['bbox'] is None:
                            slot['bbox'] = [mx, my, Mx, My]
                        else:
                            bb = slot['bbox']
                            bb[0] = min(bb[0], mx)
                            bb[1] = min(bb[1], my)
                            bb[2] = max(bb[2], Mx)
                            bb[3] = max(bb[3], My)

        # 3. Определяем точную запись (NAME, TYPENAME, NAPRNAME) для КАЖДОЙ створки
        sash_frn = {}
        sashes_by_kon_izd = {}
        sashes_by_kon_izd_rama = {}
        sashes_by_kon_ro = {}

        for skey, slot in sashes.items():
            zk, izd, rama_id, obj_id = slot['zk'], slot['izd'], slot['rama_id'], slot['obj_id']
            best_r8 = None
            for kv in slot['k_aliases']:
                for cd_b in sorted(slot['cds']):
                    cand = b8_by_kon_izd_cd.get((zk, kv, izd, cd_b))
                    if cand is not None:
                        best_r8 = _merge_b8_best(best_r8, cand)
            if best_r8 is None:
                for kv in slot['k_aliases']:
                    for cd_b in sorted(slot['cds']):
                        cand = b8_by_kon_cd.get((zk, kv, cd_b))
                        if cand is not None:
                            best_r8 = _merge_b8_best(best_r8, cand)
            if best_r8 is None:
                for kv in slot['k_aliases']:
                    cand = b8_by_kon_obj.get((zk, kv, rama_id, obj_id))
                    if cand is not None:
                        best_r8 = _merge_b8_best(best_r8, cand)

            frn_name = clean_str(best_r8.get('NAME')) if best_r8 else ''
            tname = clean_str(best_r8.get('TYPENAME')) if best_r8 else ''
            napr = clean_str(best_r8.get('NAPRNAME')) if best_r8 else ''

            if (not tname) or (tname.upper() in ('П', 'ПО') and not napr):
                inf_t, inf_n = _infer_opening_from_sash_bars(slot['bars'])
                if not tname and inf_t:
                    tname = inf_t
                if not napr and inf_n and tname.upper() in ('П', 'ПО'):
                    napr = inf_n

            if frn_name or tname or napr:
                sash_frn[skey] = (frn_name, tname, napr)

            for kv in slot['k_aliases']:
                sashes_by_kon_izd.setdefault((zk, kv, izd), []).append(skey)
                sashes_by_kon_izd_rama.setdefault((zk, kv, izd, rama_id), []).append(skey)
                sashes_by_kon_ro.setdefault((zk, kv, rama_id, obj_id), []).append((izd, skey))

        # 3b. Если для копии NUMIZDELIE > 1 не нашлась запись BASE8 по её CODE_DETAL — берём от min(NUMIZDELIE)
        for skey, slot in sashes.items():
            if skey in sash_frn:
                continue
            zk, rama_id, obj_id = slot['zk'], slot['rama_id'], slot['obj_id']
            for kv in slot['k_aliases']:
                peers = sorted(sashes_by_kon_ro.get((zk, kv, rama_id, obj_id), []), key=lambda x: x[0])
                for _p_izd, p_skey in peers:
                    if p_skey in sash_frn:
                        sash_frn[skey] = sash_frn[p_skey]
                        break
                if skey in sash_frn:
                    break

        # 3c. Если в конструкции ровно 1 створка и запись BASE8 без CODE_DETAL — используем её
        for (zk, kv, _izd), sk_list in sashes_by_kon_izd.items():
            if len(sk_list) == 1 and sk_list[0] not in sash_frn:
                best_single = None
                for r8 in b8_all_by_kon.get((zk, kv), []):
                    best_single = _merge_b8_best(best_single, r8)
                if best_single is not None:
                    nm = clean_str(best_single.get('NAME'))
                    tn = clean_str(best_single.get('TYPENAME'))
                    np_ = clean_str(best_single.get('NAPRNAME'))
                    if nm or tn or np_:
                        sash_frn[sk_list[0]] = (nm, tn, np_)

        def _summarize_sashes(sk_list):
            if not sk_list:
                return None
            ordered = sorted(
                sk_list,
                key=lambda sk: (
                    sashes[sk]['min_x'] if sashes[sk]['min_x'] is not None else 1e9,
                    sashes[sk]['rama_id'],
                    sashes[sk]['obj_id'],
                ),
            )
            entries = [sash_frn[sk] for sk in ordered if sk in sash_frn]
            if not entries:
                return None
            if len(entries) == 1:
                return entries[0]
            uniq_entries = list(dict.fromkeys(entries))
            if len(uniq_entries) == 1:
                return uniq_entries[0]
            uniq_names = list(dict.fromkeys(nm for nm, _t, _n in entries if nm))
            sum_name = " / ".join(uniq_names)
            open_parts = []
            for _nm, t_val, n_val in entries:
                lbl = _format_opening_pair(t_val, n_val)
                if lbl:
                    open_parts.append(lbl)
            if not open_parts:
                return (sum_name, '', '')
            return (sum_name, " / ".join(open_parts), '')

        # 4. Назначаем фурнитуру каждой детали в parts
        for p in parts:
            zk = clean_str(p.get('ZAKNUM'))
            if not zk or zk == 'DEMO-123':
                continue
            kv = _to_int_safe(p.get('KONID'))
            if kv is None:
                kv = _to_int_safe(p.get('KONNUM'))
            if kv is None:
                continue

            if ((zk, kv) not in b8_all_by_kon) and ((zk, kv) not in b7_has_kon):
                continue

            izd = _to_int_safe(p.get('NUMIZDELIE')) or 1
            obj_id = _to_int_safe(p.get('OBJID')) or 0
            el = _to_int_safe(p.get('ELEMID'))
            bc_norm = _norm_bc(p.get('DETAL'))
            cd_base = _norm_cd_base(p.get('CODE_DETAL'))
            ptype = _to_int_safe(p.get('PROFILTYPE')) or 0
            gri = clean_str(p.get('GRI')).lower()
            is_sash_part = (ptype == 2) or (gri == 's')

            rama_id = _to_int_safe(p.get('RAMAID')) or 0
            if rama_id == 0:
                if bc_norm and (zk, bc_norm) in b7_bc_to_rama:
                    rama_id = b7_bc_to_rama[(zk, bc_norm)]
                elif el is not None and (zk, kv, izd, el) in b7_el_to_rama:
                    rama_id = b7_el_to_rama[(zk, kv, izd, el)]
                elif el is not None and (zk, kv, el) in b7_el_to_rama_any:
                    rama_id = b7_el_to_rama_any[(zk, kv, el)]

            chosen = None
            has_unit_sashes = False

            if is_sash_part:
                has_unit_sashes = True
                skey = None
                if bc_norm:
                    skey = b7_bc_to_sash.get((zk, bc_norm))
                if skey is None and el is not None:
                    skey = b7_el_to_sash.get((zk, kv, izd, el))
                if skey is None and (zk, kv, izd, rama_id, obj_id) in sashes:
                    skey = (zk, kv, izd, rama_id, obj_id)
                if skey is None and cd_base:
                    skey = b7_cd_to_sash.get((zk, kv, cd_base))
                if skey is None:
                    peers = sorted(sashes_by_kon_ro.get((zk, kv, rama_id, obj_id), []), key=lambda x: x[0])
                    if peers:
                        skey = peers[0][1]

                if skey is not None and skey in sash_frn:
                    chosen = sash_frn[skey]
                elif skey is None:
                    direct_r8 = (
                        b8_by_kon_izd_cd.get((zk, kv, izd, cd_base))
                        or b8_by_kon_cd.get((zk, kv, cd_base))
                        or b8_by_kon_obj.get((zk, kv, rama_id, obj_id))
                    ) if (cd_base or obj_id) else None
                    if direct_r8 is not None:
                        chosen = (
                            clean_str(direct_r8.get('NAME')),
                            clean_str(direct_r8.get('TYPENAME')),
                            clean_str(direct_r8.get('NAPRNAME')),
                        )
                    else:
                        inf_t, inf_n = _infer_opening_from_sash_bars([p])
                        if inf_t or inf_n:
                            chosen = ('', inf_t, inf_n)
            else:
                # Рама / импост / штульп / порог: берём ТОЛЬКО створки ЭТОГО ЖЕ изделия (rama_id)!
                sk_list = sashes_by_kon_izd_rama.get((zk, kv, izd, rama_id), [])
                if not sk_list:
                    same_kon_rama = [
                        (i_v, sl) for (z_k, k_v, i_v, r_v), sl in sashes_by_kon_izd_rama.items()
                        if z_k == zk and k_v == kv and r_v == rama_id and sl
                    ]
                    if same_kon_rama:
                        same_kon_rama.sort(key=lambda x: x[0])
                        sk_list = same_kon_rama[0][1]

                # Для створочного импоста (строго внутри контура одной створки) — только фурнитура этой створки
                if len(sk_list) > 1 and (ptype == 3 or gri == '3'):
                    m_low = clean_str(p.get('MATNAME')).lower()
                    if 'штульп' not in m_low and 'порог' not in m_low:
                        mid = (
                            b7_bc_to_mid.get((zk, bc_norm)) if bc_norm else None
                        ) or (
                            b7_el_to_mid.get((zk, kv, izd, el)) if el is not None else None
                        )
                        if mid is not None:
                            for sk in sk_list:
                                bb = sashes[sk].get('bbox')
                                if bb and (bb[0] + 10.0) <= mid[0] <= (bb[2] - 10.0) and (bb[1] + 10.0) <= mid[1] <= (bb[3] - 10.0):
                                    sk_list = [sk]
                                    break

                if sk_list:
                    has_unit_sashes = True
                    chosen = _summarize_sashes(sk_list)

            if chosen is not None:
                p['FRN_NAME'], p['FRN_TYPENAME'], p['FRN_NAPRNAME'] = chosen
                resolved_part_ids.add(id(p))
            elif (not has_unit_sashes) and ((zk, kv) in b7_has_kon):
                # Глухое изделие (глухарь без створок) — фурнитуру не печатаем и блокируем CCALC_FRN fallback
                p['FRN_NAME'], p['FRN_TYPENAME'], p['FRN_NAPRNAME'] = '', '', ''
                resolved_part_ids.add(id(p))
            elif (zk, kv) in b8_all_by_kon:
                # BASE8 по конструкции присутствует, но на эту створку/изделие фурнитуры нет
                p['FRN_NAME'], p['FRN_TYPENAME'], p['FRN_NAPRNAME'] = '', '', ''
                resolved_part_ids.add(id(p))
    except Exception as e:
        print(f"⚠ Ошибка чтения фурнитуры BASE8: {e}")
    finally:
        if conn_s:
            try:
                conn_s.close()
            except Exception:
                pass
    return resolved_part_ids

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
        ox0, ox1, oy0, oy1 = min(xs), max(xs), min(ys), max(ys)
        w, h = ox1 - ox0, oy1 - oy0
        if w > 40 and h > 40:
            ux = sorted({round(x, 1) for x in xs})
            uy = sorted({round(y, 1) for y in ys})
            ix0, ix1 = (ux[1], ux[-2]) if (len(ux) >= 4 and 6.0 <= (ux[1] - ux[0]) <= 36.0 and 6.0 <= (ux[-1] - ux[-2]) <= 36.0) else (ox0 + min(18.0, w * 0.14), ox1 - min(18.0, w * 0.14))
            iy0, iy1 = (uy[1], uy[-2]) if (len(uy) >= 4 and 6.0 <= (uy[1] - uy[0]) <= 36.0 and 6.0 <= (uy[-1] - uy[-2]) <= 36.0) else (oy0 + min(18.0, h * 0.14), oy1 - min(18.0, h * 0.14))
            cells_by_rama.setdefault(rid, []).append((ix0, iy0, ix1, iy1) if (ix1 - ix0 > 24 and iy1 - iy0 > 24) else (ox0, oy0, ox1, oy1))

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

    rec_bc = _norm_bc(current_rec.get('DETAL'))
    if rec_bc:
        bc_hits = [id(p) for p, _, _ in parsed if _norm_bc(p.get('BARCODE')) == rec_bc]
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
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`BASE8`")
                b8_cols = {c['Field'].upper(): c['Field'] for c in cur.fetchall()}
                sel_nid = f", `{b8_cols['NAMEID']}` AS NAMEID" if 'NAMEID' in b8_cols else ", NULL AS NAMEID"
                ord_nid = f" ORDER BY `{b8_cols['NAMEID']}` ASC" if 'NAMEID' in b8_cols else ""
                cur.execute(
                    f"SELECT ZAKNUM, KONID, KONNUM, CODE_DETAL, TYPENAME, NAPRNAME, NAME{sel_nid} "
                    f"FROM `{SRC_DB}`.`BASE8` WHERE ZAKNUM IN ({ph}){ord_nid}",
                    tuple(zaknums),
                )
                best_b8_raw = {}
                for b8 in cur.fetchall():
                    zk = clean_str(b8.get('ZAKNUM'))
                    cd_b = _norm_cd_base(b8.get('CODE_DETAL'))
                    if not zk or not cd_b:
                        continue
                    for kv_raw in (b8.get('KONID'), b8.get('KONNUM')):
                        kv = _to_int_safe(kv_raw)
                        if kv is None:
                            continue
                        rk = (zk, kv, cd_b)
                        best_b8_raw[rk] = _merge_b8_best(best_b8_raw.get(rk), b8)
                for (zk, kv, cd_b), b8 in best_b8_raw.items():
                    openings_by_key.setdefault((zk, kv), {})[cd_b] = {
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


def _choose_infill_badge_layout(c, bw, bh, kind, label, vert_threshold=4.0):
    """
    Интеллектуальный выбор ориентации и кегля подписи заполнения (СП / СД):
      - на широких и близких к квадрату проёмах (bh <= bw * 1.35) — всегда горизонтально;
      - на высоких узких проёмах (bh > bw * 1.35) — вертикально (поворот 90° снизу вверх),
        если горизонтальный шрифт мельче vert_threshold (по умолчанию 4.0 pt, задаётся в макете
        vec_infill_vert_fs) и вертикальный даёт заметный выигрыш (>= +0.5 pt)
        или если горизонтальная надпись не помещается по ширине проёма.
    Возвращает кортеж: (is_vertical, font_sz, draw_v_slashes).
    """
    def _fit(avail_len, avail_thick):
        fs = min(5.2, max(2.0, avail_thick))
        while fs > 2.0 and c.stringWidth(label, FONT_BOLD, fs) > avail_len:
            fs -= 0.25
        fits = c.stringWidth(label, FONT_BOLD, fs) <= avail_len + 0.3
        return fs, fits

    # Горизонтальный вариант
    max_w_h = max(2.0, bw - 0.9 * mm)
    max_h_h = max(2.2, bh * (0.42 if kind == 'glass' else 0.52))
    fs_h, fits_h = _fit(max_w_h, max_h_h)

    # Вертикальный вариант (поворот +90°, чтение снизу вверх)
    draw_v_slashes = (kind == 'glass' and bh >= 8.5 * mm and bw >= 3.2 * mm)
    avail_len_v = max(2.0, bh - (3.4 * mm if draw_v_slashes else 0.9 * mm))
    avail_thick_v = max(2.0, min(bw - 0.7 * mm, bw * 0.62))
    fs_v, fits_v = _fit(avail_len_v, avail_thick_v)

    use_vertical = False
    if bh > bw * 1.35:
        if (not fits_h and fits_v) or (fs_h < float(vert_threshold) and fs_v >= fs_h + 0.5):
            use_vertical = True

    if use_vertical:
        return True, fs_v, draw_v_slashes
    return False, fs_h, False


def _pdf_draw_infill_badge(c, x0, y0, x1, y1, kind, label, vert_threshold=4.0):
    bw, bh = x1 - x0, y1 - y0
    if bw < 2.2 * mm or bh < 2.2 * mm or not label:
        return
    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0

    is_vertical, font_sz, draw_v_slashes = _choose_infill_badge_layout(
        c, bw, bh, kind, label, vert_threshold=vert_threshold
    )
    txt_w = c.stringWidth(label, FONT_BOLD, font_sz)
    txt_h = font_sz * 0.85

    if is_vertical:
        if draw_v_slashes:
            _pdf_draw_glass_slashes(c, cx, y1 - 1.55 * mm, bw, min(bh, bw * 1.5))
            top_lim = y1 - 2.8 * mm
            text_cy = (y0 + top_lim) / 2.0
            max_pill_len = max(2.0, top_lim - y0 - 0.4 * mm)
        else:
            text_cy = cy
            max_pill_len = max(2.0, bh - 0.4 * mm)

        pill_len = min(max_pill_len, txt_w + 0.9 * mm)
        pill_thk = min(bw - 0.35 * mm, txt_h + 0.6 * mm)

        c.saveState()
        try:
            c.translate(cx, text_cy)
            c.rotate(90)
            if kind == 'sandwich':
                c.setFillColor(white)
                c.setStrokeColor(white)
                c.rect(-pill_len / 2.0, -pill_thk / 2.0, pill_len, pill_thk, stroke=0, fill=1)
            c.setFillColor(black)
            c.setFont(FONT_BOLD, font_sz)
            c.drawCentredString(0.0, -font_sz * 0.33, label)
        finally:
            c.restoreState()
        return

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
        if kind == 'sandwich':
            c.setFillColor(white)
            c.setStrokeColor(white)
            c.rect(cx - pill_w / 2.0, text_cy - pill_h / 2.0, pill_w, pill_h, stroke=0, fill=1)
        c.setFillColor(black)
        c.setFont(FONT_BOLD, font_sz)
        c.drawCentredString(cx, text_cy - font_sz * 0.33, label)
    finally:
        c.restoreState()


def draw_vector_sketch(c, geom_data, L, current_rec=None, box_rect=None):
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

    show_dims = bool(int(L.get('vec_show_dims', 1)))
    line_w = max(0.25, float(L.get('vec_line_w', 0.7)))
    open_lw = max(0.25, float(L.get('vec_open_line_w', 0.55)))
    raw_hlw = L.get('vec_highlight_line_w')
    if raw_hlw in (None, ''):
        highlight_lw = line_w * 3.0
    else:
        try:
            highlight_lw = max(0.25, float(raw_hlw))
        except (ValueError, TypeError):
            highlight_lw = line_w * 3.0
    hl_pad = max(1.0 * mm, highlight_lw * 0.55)
    raw_ivfs = L.get('vec_infill_vert_fs')
    if raw_ivfs in (None, ''):
        infill_vert_fs = 4.0
    else:
        try:
            infill_vert_fs = max(0.0, float(raw_ivfs))
        except (ValueError, TypeError):
            infill_vert_fs = 4.0

    if box_rect is not None:
        bx, by, bw, bh = box_rect
        pad_l = (3.2 * mm) if show_dims else (0.8 * mm)
        pad_b = (3.2 * mm) if show_dims else (0.8 * mm)
        pad_r, pad_t = hl_pad, hl_pad
        scale = min(max(bw - pad_l - pad_r, 6.0 * mm) / w_mm, max(bh - pad_b - pad_t, 6.0 * mm) / h_mm)
        draw_w, draw_h = w_mm * scale, h_mm * scale
        x0 = bx + pad_l + (bw - pad_l - pad_r - draw_w) / 2.0
        y0 = by + pad_b + (bh - pad_b - pad_t - draw_h) / 2.0
    else:
        lh = float(L['label_h']) * mm
        img_right = float(L['img_right_edge']) * mm
        box_h = float(L['img_max_h']) * mm
        box_w = float(L.get('img_max_w', 30.0)) * mm
        pad_l = (2.8 * mm) if show_dims else (0.5 * mm)
        pad_b = (3.2 * mm) if show_dims else (0.8 * mm)
        pad_r, pad_t = hl_pad, hl_pad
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

        # 1. Профили (2 прохода): сначала обычные (1->3->2), затем выделенные ПОВЕРХ с заливкой и толщиной vec_highlight_line_w
        for draw_highlighted in (False, True):
            for target_ptype in (1, 3, 2):
                for p, poly, _base in parsed:
                    if int(p.get('PROFILTYPE') or 0) != target_ptype:
                        continue
                    is_current = id(p) in highlighted_ids
                    if is_current != draw_highlighted:
                        continue
                    is_porog = (target_ptype == 1 and 'порог' in clean_str(p.get('MATNAME')).lower())

                    c.setStrokeColor(black)
                    c.setFillColor(black if is_current else white)
                    c.setLineJoin(1)
                    c.setLineCap(1 if is_current else 0)
                    lw_eff = highlight_lw if is_current else (line_w * (1.35 if is_porog else 1.0))
                    c.setLineWidth(lw_eff)

                    pts_pt = [to_pt(x, y) for x, y in poly]
                    if len(pts_pt) >= 3:
                        _pdf_draw_polygon(c, pts_pt, stroke=1, fill=1)
                    elif len(pts_pt) == 2:
                        c.line(pts_pt[0][0], pts_pt[0][1], pts_pt[1][0], pts_pt[1][1])
        c.setLineCap(0)

        # 2. Створки: линии открывания, ручки, петли
        sashes = {}
        for p, poly, base in parsed:
            if int(p.get('PROFILTYPE') or 0) == 2:
                sk = (_to_int_safe(p.get('RAMAID')) or 0, _to_int_safe(p.get('OBJID')) or 0)
                sashes.setdefault(sk, []).append((p, poly, base))

        sash_entries, door_sash_count = [], 0
        for _skey, sash_bars in sashes.items():
            open_info = handle_bar = fallback_open_type = None
            best_oi_score = -1
            for p, poly, base in sash_bars:
                cd_base = _norm_cd_base(p.get('CODE_DETAL'))
                if cd_base:
                    cand_oi = openings.get(cd_base)
                    if cand_oi is not None:
                        sc = (2 if cand_oi.get('type') else 0) + (1 if cand_oi.get('napr') else 0)
                        if sc > best_oi_score:
                            open_info = cand_oi
                            best_oi_score = sc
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

            tname = clean_str((open_info or {}).get('type', '')).upper()
            napr = clean_str((open_info or {}).get('napr', ''))
            if not tname and (fallback_open_type or handle_bar):
                tname = 'О' if fallback_open_type == 4 else 'П'
            if tname in ('П', 'ПО') and not napr:
                if fallback_open_type == 2 or (handle_bar and clean_str(handle_bar[0].get('ORIENT')).upper() == 'Л'):
                    napr = 'Пр'
                elif fallback_open_type == 1 or (handle_bar and clean_str(handle_bar[0].get('ORIENT')).upper() == 'П'):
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
            _pdf_draw_infill_badge(
                c, p_bl[0], p_bl[1], p_tr[0], p_tr[1], kind, lbl,
                vert_threshold=infill_vert_fs,
            )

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

    frn_map, tbl_map = {}, {}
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

    # Сначала подтягиваем точный CODE_DETAL из CCALC.BASE7
    _attach_code_detal_from_base7(parts)

    for p in parts:
        key = (clean_str(p.get('ZAKNUM')), p.get('KONID'))
        t = tbl_map.get(key, {})
        p['SEAL_COLOR'] = t.get('SEAL')
        p['STAP_NAME'] = t.get('STAP')
        p['FRN_NAME'] = ''
        p['FRN_TYPENAME'] = ''
        p['FRN_NAPRNAME'] = ''

    # Привязываем фурнитуру и вид открывания строго по створке и своему изделию (RAMAID) из BASE8 + BASE7
    resolved_part_ids = _attach_hardware_from_base8(parts)

    # Резерв: CCALC_FRN используется только если по детали нет данных ни в BASE8, ни в BASE7
    for p in parts:
        if id(p) in resolved_part_ids:
            continue
        zk_p = clean_str(p.get('ZAKNUM'))
        f = frn_map.get((zk_p, p.get('KONID')), {})
        if f:
            p['FRN_NAME'] = f.get('NAME')
            p['FRN_TYPENAME'] = f.get('TYPENAME')
            p['FRN_NAPRNAME'] = f.get('NAPRNAME')

    # Подтягиваем дату отгрузки и номер машины из CCALC.LIST11
    _attach_ship_car_from_list11(parts, zaknums)
    return parts


def _format_ship_car_short(ship_val, car_val):
    dt = parse_db_date(ship_val)
    d_s = dt.strftime('%d.%m') if dt else ''
    c_s = clean_str(car_val)
    if c_s.endswith('.0'):
        c_s = c_s[:-2]
    if c_s == '0':
        c_s = ''
    if c_s and re.fullmatch(r'\d+[A-Za-zА-Яа-яЁё]?', c_s):
        c_s = f'М:{c_s}'
    return ' '.join(x for x in (d_s, c_s) if x)


def _attach_ship_car_from_list11(parts, zaknums):
    if not parts or not zaknums:
        return
    conn_s = None
    try:
        conn_s = connect_db(SRC_DB)
        ph = ", ".join(["%s"] * len(zaknums))
        raw_map = {}  # zk -> [ship_val, car_val]

        with conn_s.cursor(dictionary=True) as cur_s:
            for tbl_name in ('LIST11', 'LIST1'):
                cur_s.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE %s", (tbl_name,))
                if not cur_s.fetchone():
                    continue
                cur_s.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`{tbl_name}`")
                cols = [r['Field'] for r in cur_s.fetchall()]
                cmap = {c.strip().lower(): c for c in cols}
                c_zak = cmap.get('заказчи') or cmap.get('заказчик') or cmap.get('zaknum') or cols[0]
                c_ship = cmap.get('дата отгрузки') or next((c for c in cols if 'отгруз' in c.lower()), None)
                c_car = cmap.get('отливы') or next((c for c in cols if 'машин' in c.lower()), None)
                if not (c_ship or c_car):
                    continue
                s_sh = f"MAX(`{c_ship}`)" if c_ship else "NULL"
                s_cr = f"MAX(NULLIF(TRIM(CAST(`{c_car}` AS CHAR)), ''))" if c_car else "NULL"
                cur_s.execute(
                    f"SELECT `{c_zak}` AS ZK, {s_sh} AS SH, {s_cr} AS CR "
                    f"FROM `{SRC_DB}`.`{tbl_name}` WHERE `{c_zak}` IN ({ph}) GROUP BY `{c_zak}`",
                    tuple(zaknums),
                )
                for r in cur_s.fetchall():
                    zk = clean_str(r.get('ZK'))
                    if not zk:
                        continue
                    slot = raw_map.setdefault(zk, [None, None])
                    if slot[0] is None and r.get('SH') not in (None, ''):
                        slot[0] = r.get('SH')
                    if slot[1] is None and clean_str(r.get('CR')) not in ('', '0', '0.0'):
                        slot[1] = r.get('CR')

        for p in parts:
            zk = clean_str(p.get('ZAKNUM'))
            if zk in raw_map:
                sc = _format_ship_car_short(raw_map[zk][0], raw_map[zk][1])
                if sc:
                    p['SHIP_CAR'] = sc
    except Exception:
        pass
    finally:
        if conn_s:
            try:
                conn_s.close()
            except Exception:
                pass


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


def fetch_zayavki_summary(limit=200):
    """
    Возвращает список производственных заявок по убыванию номера (исключая 0 и 999):
      [{'zayavka_num': int, 'RASKROI_NUM': int, 'zaknums': [...], 'zaks': '...',
        'orders_cnt': int, 'parts_cnt': int, 'has_raskroi': bool,
        'has_glass': bool, 'created_at': str}]
    Источники: CCALC.LIST1 (заявка) + CCALC.RASKROI (RASKROI_NUM) + CCALC.GLASS_RASKROI_JOBS.
    """
    conn = None
    try:
        conn = connect_db(SRC_DB)
        by_num = {}

        with conn.cursor(dictionary=True, buffered=True) as cur:
            # 1. Заявки из CCALC.LIST1
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'LIST1'")
            if cur.fetchone():
                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LIST1`")
                cols = [r['Field'] for r in cur.fetchall()]
                cmap = {c.strip().lower(): c for c in cols}
                c_zak = cmap.get('заказчи') or cmap.get('заказчик') or cols[0]
                c_zay = cmap.get('заявка')
                c_prof = cmap.get('проф')
                if c_zay:
                    sel_prof = f"COALESCE(`{c_prof}`, '')" if c_prof else "''"
                    cur.execute(f"""
                        SELECT `{c_zay}` AS ZAY, `{c_zak}` AS ZK, {sel_prof} AS PROF
                        FROM `{SRC_DB}`.`LIST1`
                        WHERE `{c_zay}` IS NOT NULL
                          AND `{c_zak}` IS NOT NULL AND TRIM(`{c_zak}`) <> ''
                    """)
                    for r in cur.fetchall():
                        if clean_str(r.get('PROF')).lower() in ('ав', 'алюминий'):
                            continue
                        z_raw = clean_str(r.get('ZAY'))
                        if z_raw.endswith('.0'):
                            z_raw = z_raw[:-2]
                        if not z_raw.isdigit():
                            continue
                        z_num = int(z_raw)
                        if z_num in (0, 999):
                            continue
                        zk = clean_str(r.get('ZK'))
                        if not zk:
                            continue
                        rec = by_num.setdefault(z_num, {
                            'zayavka_num': z_num,
                            'zak_set': set(),
                            'parts_cnt': 0,
                            'has_raskroi': False,
                            'has_glass': False,
                            'created_at': '',
                        })
                        rec['zak_set'].add(zk)

            # 2. Сохранённые раскрои профиля CCALC.RASKROI
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'RASKROI'")
            if cur.fetchone():
                cur.execute(f"""
                    SELECT RASKROI_NUM, MAX(CREATED_AT) AS created_at,
                           GROUP_CONCAT(DISTINCT ZAKNUM ORDER BY ZAKNUM SEPARATOR ',') AS zaks,
                           COUNT(*) AS parts_cnt
                    FROM `{SRC_DB}`.`RASKROI`
                    WHERE RASKROI_NUM IS NOT NULL
                    GROUP BY RASKROI_NUM
                """)
                for r in cur.fetchall():
                    s_rn = clean_str(r.get('RASKROI_NUM'))
                    if s_rn.endswith('.0'):
                        s_rn = s_rn[:-2]
                    if not s_rn.isdigit():
                        continue
                    z_num = int(s_rn)
                    if z_num in (0, 999):
                        continue
                    rec = by_num.setdefault(z_num, {
                        'zayavka_num': z_num,
                        'zak_set': set(),
                        'parts_cnt': 0,
                        'has_raskroi': False,
                        'has_glass': False,
                        'created_at': '',
                    })
                    rec['has_raskroi'] = True
                    rec['parts_cnt'] = int(r.get('parts_cnt') or 0)
                    rec['created_at'] = str(r.get('created_at') or '')[:10]
                    for zk in str(r.get('zaks') or '').split(','):
                        zk_c = clean_str(zk)
                        if zk_c:
                            rec['zak_set'].add(zk_c)

            # 3. Сохранённые раскрои стекла CCALC.GLASS_RASKROI_JOBS
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'GLASS_RASKROI_JOBS'")
            if cur.fetchone():
                cur.execute(f"SELECT raskroi_num FROM `{SRC_DB}`.`GLASS_RASKROI_JOBS`")
                for r in cur.fetchall():
                    s_gn = clean_str(r.get('raskroi_num'))
                    if s_gn.isdigit():
                        z_num = int(s_gn)
                        if z_num in by_num:
                            by_num[z_num]['has_glass'] = True

        result = []
        for z_num in sorted(by_num.keys(), reverse=True)[:int(limit)]:
            rec = by_num[z_num]
            z_list = sorted(rec['zak_set'])
            result.append({
                'zayavka_num': z_num,
                'RASKROI_NUM': z_num,
                'zaknums': z_list,
                'zaks': ', '.join(z_list),
                'orders_cnt': len(z_list),
                'parts_cnt': rec['parts_cnt'],
                'has_raskroi': rec['has_raskroi'],
                'has_glass': rec['has_glass'],
                'created_at': rec['created_at'],
            })
        return result
    finally:
        if conn:
            try:
                conn.close()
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
            if parts:
                return _enrich_parts_from_workshop(cur, parts)

        # Резерв: если заказ ещё не перенесён в workshop.CCALC — читаем напрямую из CCALC.BASE7/BASE4/BASE8
        conn_src = None
        try:
            conn_src = connect_db(SRC_DB)
            with conn_src.cursor(dictionary=True) as cur_s:
                cur_s.execute(
                    f"SELECT ZAKNUM, KONNAME, NUMIZDELIE, BARCODE AS DETAL, BARCODEIZD AS BCI, "
                    f"PROFILTYPE, COALESCE(KONID, KONNUM) AS KONID, RAMAID, MATNAME, MATART, "
                    f"ELEMID, OBJID, CODE_DETAL, MATCOLOR, LENGTH, ZAKID, ANGLE_L, ANGLE_R, STAR, "
                    f"ORIENT, ORIENT2, IMPOST, RUCHKA, ZAMOK, DUGA "
                    f"FROM `{SRC_DB}`.`BASE7` WHERE ZAKNUM IN ({ph}) AND PROFILTYPE IN (1, 2, 3) "
                    f"AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%уплотн%' "
                    f"AND LOWER(COALESCE(RAZDEL, '')) != 'остекление' "
                    f"AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%шпрос%' "
                    f"AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%раскладк%' "
                    f"AND LOWER(COALESCE(MATNAME, '')) NOT LIKE '%фальш%' "
                    f"AND LOWER(COALESCE(MATART, '')) NOT LIKE '%шпр%'",
                    tuple(z_list),
                )
                parts = cur_s.fetchall()
                if not parts:
                    return []

                prim_map, frn_map, seal_map, stap_map = {}, {}, {}, {}
                try:
                    cur_s.execute(
                        f"SELECT ZAKNUM, COALESCE(KONID, KONNUM) AS KID, MAX(PRIMPROIZV) AS PRIM "
                        f"FROM `{SRC_DB}`.`BASE4` WHERE ZAKNUM IN ({ph}) GROUP BY ZAKNUM, KID",
                        tuple(z_list),
                    )
                    for r4 in cur_s.fetchall():
                        prim_map[(clean_str(r4.get('ZAKNUM')), r4.get('KID'))] = clean_str(r4.get('PRIM'))
                except Exception:
                    pass
                try:
                    cur_s.execute(
                        f"SELECT ZAKNUM, COALESCE(KONID, KONNUM) AS KID, NAME, TYPENAME, NAPRNAME "
                        f"FROM `{SRC_DB}`.`BASE8` WHERE ZAKNUM IN ({ph}) ORDER BY ZAKNUM, KID, NAMEID DESC",
                        tuple(z_list),
                    )
                    for r8 in cur_s.fetchall():
                        frn_map[(clean_str(r8.get('ZAKNUM')), r8.get('KID'))] = r8
                except Exception:
                    pass
                try:
                    cur_s.execute(
                        f"SELECT ZAKNUM, COALESCE(KONID, KONNUM) AS KID, "
                        f"MIN(CASE WHEN LOWER(COALESCE(MATNAME, '')) LIKE '%уплотн%' THEN MATCOLOR END) AS SEAL, "
                        f"MIN(CASE WHEN PROFILTYPE = 5 OR LOWER(COALESCE(MATNAME, '')) LIKE '%штапик%' THEN MATNAME END) AS STAP "
                        f"FROM `{SRC_DB}`.`BASE7` WHERE ZAKNUM IN ({ph}) GROUP BY ZAKNUM, KID",
                        tuple(z_list),
                    )
                    for r7 in cur_s.fetchall():
                        k7 = (clean_str(r7.get('ZAKNUM')), r7.get('KID'))
                        seal_map[k7] = r7.get('SEAL')
                        stap_map[k7] = r7.get('STAP')
                except Exception:
                    pass

                for p in parts:
                    k = (clean_str(p.get('ZAKNUM')), p.get('KONID'))
                    p['GRI'] = _infer_gri(p.get('PROFILTYPE'), p.get('MATNAME'))
                    p['PRIMPROIZV'] = prim_map.get(k, '')
                    p['FRN_NAME'] = ''
                    p['FRN_TYPENAME'] = ''
                    p['FRN_NAPRNAME'] = ''
                    p['SEAL_COLOR'] = seal_map.get(k)
                    p['STAP_NAME'] = stap_map.get(k)
            resolved_part_ids = _attach_hardware_from_base8(parts)
            for p in parts:
                if id(p) in resolved_part_ids:
                    continue
                zk_p = clean_str(p.get('ZAKNUM'))
                f8 = frn_map.get((zk_p, p.get('KONID')), {})
                if f8:
                    p['FRN_NAME'] = f8.get('NAME')
                    p['FRN_TYPENAME'] = f8.get('TYPENAME')
                    p['FRN_NAPRNAME'] = f8.get('NAPRNAME')
            _attach_ship_car_from_list11(parts, z_list)
            return parts
        finally:
            if conn_src:
                try:
                    conn_src.close()
                except Exception:
                    pass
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
                    f"SELECT ZAKNUM, KONID, KONNUM, NUMIZDELIE, ELEMID, OBJID, RAMAID, BARCODE, "
                    f"CODE_DETAL, ORIENT, ORIENT2, RUCHKA, ZAMOK, DUGA, PROFILTYPE, MATNAME, MATCOLOR, "
                    f"LENGTH, ANGLE_L, ANGLE_R FROM `{SRC_DB}`.`BASE7` "
                    f"WHERE ZAKNUM IN ({ph}) AND PROFILTYPE IN (1, 2, 3)",
                    tuple(zaknums),
                )
                for b7 in cur_src.fetchall():
                    zk, bc = clean_str(b7.get('ZAKNUM')), _norm_bc(b7.get('BARCODE'))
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
                    zk, det = clean_str(w.get('ZAKNUM')), _norm_bc(w.get('DETAL'))
                    if det:
                        ws_by_detal[(zk, det)] = w
                    ws_by_key[(zk, w.get('KONID'), w.get('ELEMID'))] = w

            result = []
            for r in rask_rows:
                zk = clean_str(r.get('ZAKNUM'))
                kid = r.get('KONID') if r.get('KONID') is not None else r.get('KONNUM')
                el, bc = r.get('ELEMID'), clean_str(r.get('BARCODE'))
                bc_norm = _norm_bc(bc)

                ws = (ws_by_detal.get((zk, bc_norm)) if bc_norm else None) or ws_by_key.get((zk, kid, el))
                b7 = (b7_by_bc.get((zk, bc_norm)) if bc_norm else None) or b7_by_key.get((zk, kid, el)) or {}

                if ws:
                    rec = dict(ws)
                    if not clean_str(rec.get('CODE_DETAL')) and clean_str(b7.get('CODE_DETAL')):
                        rec['CODE_DETAL'] = clean_str(b7.get('CODE_DETAL'))
                else:
                    rec = {
                        'ZAKNUM': zk, 'KONID': kid, 'KONNUM': r.get('KONNUM') or b7.get('KONNUM'),
                        'NUMIZDELIE': b7.get('NUMIZDELIE') or 1,
                        'OBJID': r.get('OBJID') or b7.get('OBJID'),
                        'ELEMID': el, 'RAMAID': r.get('RAMAID') or b7.get('RAMAID'), 'DETAL': bc,
                        'CODE_DETAL': clean_str(b7.get('CODE_DETAL')),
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
    """
    Очередность печати этикеток в «Задания в цех»:
      - По раскрою (keep_raskroi_order=True): сохраняет порядок раскроя из RASKROI.
      - По группам (keep_raskroi_order=False):
          РАМЫ -> СТВОРКИ -> ИМПОСТА -> ШТУЛЬПЫ -> ПОРОГИ.
          Внутри каждой группы:
            1) длина детали (LENGTH) от максимальной к минимальной;
            2) далее по номеру конструкции (KONID / KONNUM);
            3) для РАМЫ и СТВОРКИ — парование противоположных сторон:
               лево-право (Л, П), верх-низ (В, Н). При равной длине сначала Л-П, затем В-Н.
    """
    allowed = {'r', 's', '3', 'п', 'ш', 'w', 't', 'т'}
    gri_of = lambda p: clean_str(p.get('GRI')).lower()

    def _to_int(v, default=10**9):
        s = clean_str(v)
        if s.endswith('.0'):
            s = s[:-2]
        return int(s) if s.isdigit() else default

    def _kon_int(p):
        for k in ('KONID', 'KONNUM'):
            val = _to_int(p.get(k), default=None)
            if val is not None:
                return val
        return 10**9

    def _len_val(p):
        try:
            return round(float(str(p.get('LENGTH') or 0).replace(',', '.').strip()), 1)
        except (TypeError, ValueError):
            return 0.0

    filtered = [
        p for p in parts
        if gri_of(p) in allowed
        or 'штульп' in clean_str(p.get('MATNAME')).lower()
        or 'порог' in clean_str(p.get('MATNAME')).lower()
    ]
    if keep_raskroi_order:
        return [('РАСКРОЙ', filtered)] if filtered else []

    def _group_of(p):
        g = gri_of(p)
        m = clean_str(p.get('MATNAME')).lower()
        if g == 'п' or 'порог' in m:
            return 'ПОРОГИ'
        if g in ('ш', 'w', 't', 'т') or 'штульп' in m:
            return 'ШТУЛЬПЫ'
        if g == 'r':
            return 'РАМЫ'
        if g == 's':
            return 'СТВОРКИ'
        if g == '3':
            return 'ИМПОСТА'
        return 'ШТУЛЬПЫ'

    def _sort_paired_group(items):
        lr_buckets = {}  # (zak, kon, izd, rama, obj) -> {'first': [Л...], 'second': [П...]}
        vn_buckets = {}  # (zak, kon, izd, rama, obj) -> {'first': [В...], 'second': [Н...]}
        other_items = []

        for p in items:
            bkey = (
                clean_str(p.get('ZAKNUM')),
                _kon_int(p),
                _to_int(p.get('NUMIZDELIE'), default=1),
                _to_int(p.get('RAMAID'), default=0),
                _to_int(p.get('OBJID'), default=0),
            )
            orr = clean_str(p.get('ORIENT')).upper()
            if orr in ('Л', 'П'):
                bk = lr_buckets.setdefault(bkey, {'first': [], 'second': []})
                bk['first' if orr == 'Л' else 'second'].append(p)
            elif orr in ('В', 'Н'):
                bk = vn_buckets.setdefault(bkey, {'first': [], 'second': []})
                bk['first' if orr == 'В' else 'second'].append(p)
            else:
                other_items.append(p)

        units = []

        def _emit_pairs(buckets, axis_order):
            for bkey, sides in buckets.items():
                zak, kon, izd, rama, obj = bkey
                s1 = sorted(sides['first'],  key=lambda p: (-_len_val(p), clean_str(p.get('DETAL'))))
                s2 = sorted(sides['second'], key=lambda p: (-_len_val(p), clean_str(p.get('DETAL'))))
                n_pairs = max(len(s1), len(s2))
                for i in range(n_pairs):
                    pair = []
                    if i < len(s1):
                        pair.append(s1[i])
                    if i < len(s2):
                        pair.append(s2[i])
                    lens = [_len_val(x) for x in pair]
                    skey = (-max(lens), kon, zak, izd, rama, obj, axis_order, -min(lens), i)
                    units.append((skey, pair))

        _emit_pairs(lr_buckets, axis_order=0)  # 0: лево-право (Л, П)
        _emit_pairs(vn_buckets, axis_order=1)  # 1: верх-низ   (В, Н)

        for idx_o, p in enumerate(other_items):
            l_v = _len_val(p)
            skey = (
                -l_v,
                _kon_int(p),
                clean_str(p.get('ZAKNUM')),
                _to_int(p.get('NUMIZDELIE'), default=1),
                _to_int(p.get('RAMAID'), default=0),
                _to_int(p.get('OBJID'), default=0),
                2,
                -l_v,
                idx_o,
            )
            units.append((skey, [p]))

        units.sort(key=lambda u: u[0])
        return [p for _, pair in units for p in pair]

    def _sort_simple_group(items):
        return sorted(
            items,
            key=lambda p: (
                -_len_val(p),
                _kon_int(p),
                clean_str(p.get('ZAKNUM')),
                _to_int(p.get('NUMIZDELIE'), default=1),
                _to_int(p.get('RAMAID'), default=0),
                _to_int(p.get('OBJID'), default=0),
                ORIENT_ORDER.get(clean_str(p.get('ORIENT')).upper(), 99),
                clean_str(p.get('DETAL')),
            ),
        )

    by_grp = {'РАМЫ': [], 'СТВОРКИ': [], 'ИМПОСТА': [], 'ШТУЛЬПЫ': [], 'ПОРОГИ': []}
    for p in filtered:
        by_grp[_group_of(p)].append(p)

    groups = [
        ('РАМЫ',    _sort_paired_group(by_grp['РАМЫ'])),
        ('СТВОРКИ', _sort_paired_group(by_grp['СТВОРКИ'])),
        ('ИМПОСТА', _sort_simple_group(by_grp['ИМПОСТА'])),
        ('ШТУЛЬПЫ', _sort_simple_group(by_grp['ШТУЛЬПЫ'])),
        ('ПОРОГИ',  _sort_simple_group(by_grp['ПОРОГИ'])),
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

    role = _format_role_label(rec)
    role_x = left_x + zak_w + c.stringWidth(' ', FONT_BOLD, L['sz_role'])
    max_role_w = max(14.0 * mm, (lw - 1.0 * mm) - role_x)
    sz_role = _fit_font_size(c, role, FONT_BOLD, float(L['sz_role']), 10.0, max_role_w)
    sketch_start_x = img_right - float(L.get('img_max_w', 30.0)) * mm
    _draw_text_over_sketch(c, role_x, L['y_l1'] * mm, role, FONT_BOLD, sz_role, sketch_start_x)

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
            sz_or_fit = _fit_font_size(c, orient, FONT_BOLD, sz_or, 6.5, frn_max_w)
            c.setFont(FONT_BOLD, sz_or_fit)
            c.drawString(txt_x, y_or, _fit_single_line(c, orient, FONT_BOLD, sz_or_fit, frn_max_w))

    seal = clean_color(rec.get('SEAL_COLOR'))
    raw_stap = (rec.get('STAP_NAME') or '').strip()
    l7 = ([f"У: {seal}"] if seal else []) + ([f"Ш: {shorten_text(raw_stap)}".strip()] if raw_stap else [])
    if l7:
        c.setFont(FONT_BOLD, L['sz_seal'])
        c.drawString(txt_x, L['y_l7'] * mm, "  ".join(l7))

    ship_car = clean_str(rec.get('SHIP_CAR'))

    prim = shorten_text(rec.get('PRIMPROIZV'))
    if prim:
        c.setFont(FONT_BOLD, L['sz_prim'])
        prim_right_limit = (img_right - 34.0 * mm) if ship_car else (lw - 1.5 * mm)
        prim_w = max(22.0 * mm, prim_right_limit - txt_x)
        p_lines = wrap_text(c, prim, FONT_BOLD, L['sz_prim'], prim_w, int(L['prim_max_lines']))
        for idx, y_key in enumerate(('y_l8', 'y_l8b')):
            if idx < len(p_lines):
                c.drawString(txt_x, L[y_key] * mm, p_lines[idx])

    # --- ДАТА ОТГРУЗКИ И НОМЕР МАШИНЫ В ПРАВОМ НИЖНЕМ УГЛУ (КРУПНО ПОВЕРХ ЭСКИЗА) ---
    if ship_car:
        max_sc_w = max(24.0 * mm, float(L.get('img_max_w', 30.0)) * mm + 6.0 * mm)
        sz_sc = _fit_font_size(c, ship_car, FONT_BOLD, float(L.get('sz_ship_car', 13)), 8.0, max_sc_w)
        tw = c.stringWidth(ship_car, FONT_BOLD, sz_sc)
        th = sz_sc * 0.85
        pad_x = 1.0 * mm
        pad_y = 0.7 * mm
        rx = img_right
        by = float(L.get('y_ship_car', 1.2)) * mm

        c.saveState()
        try:
            c.setFillColor(white)
            c.setStrokeColor(white)
            c.rect(rx - tw - pad_x * 2, by - pad_y * 0.6, tw + pad_x * 2, th + pad_y * 1.6, stroke=0, fill=1)
            c.setFillColor(black)
            c.setFont(FONT_BOLD, sz_sc)
            c.drawRightString(rx - pad_x, by + 0.3 * mm, ship_car)
        finally:
            c.restoreState()


# ================= ФОРМАТ A4 (205 × 36 мм, 8 этикеток на лист A4) =================
# Минимальные верхнее/нижнее поля (4.5 мм): 8 × 36 + 4.5 + 4.5 = 297 мм (весь лист A4).
# 4 зоны: [1: 75 мм текст + крупный № Заказа] [2: 50 мм профиль/длина/упл.] [3: 50 мм эскиз] [4: 30 мм QR]
A4_LABEL_W_MM = 205.0
A4_LABEL_H_MM = 36.0
A4_MARGIN_TOP_MM = 4.5
A4_MARGIN_BOTTOM_MM = 4.5
A4_PART1_W_MM = 75.0
A4_PART2_W_MM = 50.0
A4_PART3_W_MM = 50.0
A4_PART4_W_MM = 30.0
A4_LABELS_PER_PAGE = 8  # (297 - 4.5 - 4.5) / 36 = 8


def _fit_single_line(c, text, font, size, max_w):
    s = str(text or '').strip()
    if not s or c.stringWidth(s, font, size) <= max_w:
        return s
    while s and c.stringWidth(s + '…', font, size) > max_w:
        s = s[:-1]
    return (s + '…') if s else ''


def _fit_font_size(c, text, font, max_size, min_size, max_w):
    s = str(text or '').strip()
    sz = float(max_size)
    while sz > float(min_size) and c.stringWidth(s, font, sz) > max_w:
        sz -= 0.5
    return sz


def _draw_text_over_sketch(c, x_pt, y_pt, text, font, size, sketch_start_x):
    """Рисует текст; если он заходит на область эскиза (x > sketch_start_x), подкладывает аккуратную белую подложку под перекрывающуюся часть."""
    if not text:
        return
    tw = c.stringWidth(text, font, size)
    if x_pt + tw > sketch_start_x:
        bg_x = max(x_pt - 0.6 * mm, sketch_start_x - 0.4 * mm)
        bg_w = (x_pt + tw + 0.8 * mm) - bg_x
        th = size * 0.82
        c.saveState()
        c.setFillColor(white)
        c.setStrokeColor(white)
        c.rect(bg_x, y_pt - 0.5 * mm, bg_w, th + 1.0 * mm, stroke=0, fill=1)
        c.restoreState()
    c.setFillColor(black)
    c.setFont(font, size)
    c.drawString(x_pt, y_pt, text)


def draw_label_a4(c, x, y, rec, cfg=None, geom_cache=None):
    """
    Рисует одну этикетку формата A4 (205 × 36 мм) в точке (x, y) нижнего левого угла
    без боковых рамок (разделительные линии между этикетками рисуются только горизонтально):
      • Часть 1 (75 мм): Роль + дата отгр./машина одним крупным шрифтом, крупный № Заказа (до 30 pt, может заходить на 2-ю колонку), фурнитура, открывание.
      • Часть 2 (50 мм): Крупное наименование профиля (12 pt), цвет (10.5 pt, может заходить на эскиз), по центру L:XXXX и углы AL° AR°, увеличенный уплотнитель и штапик (11 pt).
      • Внизу частей 1+2 (125 мм): Примечание производства (PRIMPROIZV, до 2 строк).
      • Часть 3 (50 мм): Векторный эскиз конструкции из CCALC.BASE7/BASE8/BASE3/BASE6.
      • Часть 4 (30 мм): QR-код детали и подпись кода DETAL.
    """
    L = cfg or LAYOUT
    lw = A4_LABEL_W_MM * mm
    lh = A4_LABEL_H_MM * mm
    p1_w = A4_PART1_W_MM * mm
    p2_w = A4_PART2_W_MM * mm
    p3_w = A4_PART3_W_MM * mm
    p4_w = A4_PART4_W_MM * mm

    p1_x = 0.0
    p2_x = p1_w
    p3_x = p1_w + p2_w
    p4_x = p1_w + p2_w + p3_w
    pad = 1.5 * mm

    c.saveState()
    c.translate(x, y)
    try:
        # ---------- Часть 3 (50 мм): Векторный эскиз рисуем ПЕРВЫМ, чтобы текст из 2-й колонки ложился поверх ----------
        sketch_box = (p3_x + 1.0 * mm, 1.0 * mm, p3_w - 2.0 * mm, lh - 2.0 * mm)
        a4_sketch_cfg = dict(L)
        a4_sketch_cfg['vec_line_w'] = max(0.75, float(L.get('vec_line_w', 0.7)))
        a4_sketch_cfg['vec_open_line_w'] = max(0.55, float(L.get('vec_open_line_w', 0.55)))
        raw_hlw_a4 = L.get('vec_highlight_line_w')
        if raw_hlw_a4 in (None, ''):
            a4_sketch_cfg['vec_highlight_line_w'] = a4_sketch_cfg['vec_line_w'] * 3.0
        else:
            try:
                a4_sketch_cfg['vec_highlight_line_w'] = max(0.25, float(raw_hlw_a4))
            except (ValueError, TypeError):
                a4_sketch_cfg['vec_highlight_line_w'] = a4_sketch_cfg['vec_line_w'] * 3.0
        geom_data = (geom_cache or {}).get((clean_str(rec.get('ZAKNUM')), rec.get('KONID')))
        if not (geom_data and draw_vector_sketch(c, geom_data, a4_sketch_cfg, current_rec=rec, box_rect=sketch_box)):
            c.setStrokeColor(black)
            c.setFillColor(black)
            c.setLineWidth(0.4)
            c.rect(p3_x + 3 * mm, 2 * mm, p3_w - 6 * mm, lh - 4 * mm, stroke=1, fill=0)
            c.setFont(FONT_BOLD, 8)
            c.drawCentredString(p3_x + p3_w / 2.0, lh / 2.0, 'нет геометрии')

        c.setStrokeColor(black)
        c.setFillColor(black)

        # ---------- Часть 1 (75 мм): Роль + Отгрузка/Машина, № Заказа (может заходить на 2-ю колонку), Фурнитура ----------
        p1_txt_x = p1_x + pad
        p1_max_w = p1_w - 2 * pad

        role = _format_role_label(rec)
        ship_car = clean_str(rec.get('SHIP_CAR'))
        role_with_ship = f"{role}  {ship_car}".strip() if ship_car else role
        sz_role = _fit_font_size(c, role_with_ship, FONT_BOLD, 16, 10, p1_max_w)
        c.setFont(FONT_BOLD, sz_role)
        c.drawString(p1_txt_x, lh - 5.2 * mm, _fit_single_line(c, role_with_ship, FONT_BOLD, sz_role, p1_max_w))

        # Номер заказа: 30 pt, свободно может выходить во 2-ю колонку вплоть до поля L:XXXX (~88 мм)
        zak = str(rec.get('ZAKNUM') or '').strip()
        zak_max_w = 88.0 * mm
        sz_zak = _fit_font_size(c, zak, FONT_BOLD, 30.0, 14.0, zak_max_w)
        c.setFont(FONT_BOLD, sz_zak)
        c.drawString(p1_txt_x, 19.5 * mm, zak)

        frn_raw = clean_str(rec.get('FRN_NAME'))
        y_cur = 15.6 * mm
        if frn_raw:
            c.setFont(FONT_BOLD, 8.8)
            f_lines = wrap_text(c, frn_raw, FONT_BOLD, 8.8, p1_max_w, max_lines=2)
            for idx_f, fln in enumerate(f_lines):
                c.drawString(p1_txt_x, y_cur - idx_f * 3.3 * mm, fln)
            y_cur -= len(f_lines) * 3.3 * mm

        t_frn = clean_str(rec.get('FRN_TYPENAME'))
        n_frn = clean_str(rec.get('FRN_NAPRNAME'))
        orient = f"{t_frn} – {n_frn}" if (t_frn and n_frn) else (t_frn or n_frn)
        if orient:
            c.setFont(FONT_BOLD, 9.5)
            c.drawString(p1_txt_x, max(y_cur - 0.5 * mm, 8.8 * mm), _fit_single_line(c, orient, FONT_BOLD, 9.5, p1_max_w))

        # ---------- Часть 2 (50 мм): Профиль (крупно), Цвет (может наезжать на эскиз), Длина, Углы, Упл./Штапик ----------
        p2_txt_x = p2_x + pad
        p2_to_qr_w = p4_x - p2_txt_x - 2.0 * mm  # максимум до границы QR-кода (~96.5 мм)
        cx2 = p2_x + p2_w / 2.0

        # Увеличенное наименование профиля (12 pt; при длинном названии допускается заход в зону эскиза до QR)
        matname_raw = clean_str(rec.get('MATNAME'))
        sz_mat = _fit_font_size(c, matname_raw, FONT_BOLD, 12.0, 9.5, p2_to_qr_w)
        mat_disp = _fit_single_line(c, matname_raw, FONT_BOLD, sz_mat, p2_to_qr_w)
        _draw_text_over_sketch(c, p2_txt_x, 31.5 * mm, mat_disp, FONT_BOLD, sz_mat, p3_x)

        # Цвет профиля (10.5 pt; может свободно находить на эскиз конструкции вплоть до QR)
        color_txt = clean_color(rec.get('MATCOLOR'))
        if color_txt:
            col_full = f"Цвет: {color_txt}"
            sz_col = _fit_font_size(c, col_full, FONT_BOLD, 10.5, 8.5, p2_to_qr_w)
            col_disp = _fit_single_line(c, col_full, FONT_BOLD, sz_col, p2_to_qr_w)
            _draw_text_over_sketch(c, p2_txt_x, 27.6 * mm, col_disp, FONT_BOLD, sz_col, p3_x)

        l_str = f"L:{int(round(float(rec.get('LENGTH') or 0)))}"
        c.setFont(FONT_BOLD, 15.0)
        c.drawCentredString(cx2, 19.5 * mm, l_str)

        al = int(round(float(rec.get('ANGLE_L') or 0)))
        ar = int(round(float(rec.get('ANGLE_R') or 0)))
        c.setFont(FONT_BOLD, 10.0)
        c.drawCentredString(cx2, 14.8 * mm, f"{al}°  {ar}°")

        # Увеличенные уплотнитель и штапик (11 pt; при необходимости заходят на нижний край зоны эскиза)
        seal = clean_color(rec.get('SEAL_COLOR'))
        raw_stap = clean_str(rec.get('STAP_NAME'))
        seal_parts = []
        if seal:
            seal_parts.append(f"Упл. {seal}")
        if raw_stap:
            seal_parts.append(f"Ш: {shorten_text(raw_stap)}")
        if seal_parts:
            seal_full = "  ".join(seal_parts)
            sz_seal = _fit_font_size(c, seal_full, FONT_BOLD, 11.0, 9.0, p2_to_qr_w)
            seal_disp = _fit_single_line(c, seal_full, FONT_BOLD, sz_seal, p2_to_qr_w)
            _draw_text_over_sketch(c, p2_txt_x, 9.2 * mm, seal_disp, FONT_BOLD, sz_seal, p3_x)

        # ---------- Примечание PRIMPROIZV внизу частей 1 + 2 (125 мм) ----------
        prim = clean_str(rec.get('PRIMPROIZV'))
        if prim:
            prim_max_w = (p1_w + p2_w) - 2 * pad
            c.setFont(FONT_BOLD, 8.5)
            p_lines = wrap_text(c, prim, FONT_BOLD, 8.5, prim_max_w, max_lines=2)
            if len(p_lines) == 1:
                c.drawString(p1_txt_x, 2.2 * mm, p_lines[0])
            else:
                c.drawString(p1_txt_x, 5.0 * mm, p_lines[0])
                c.drawString(p1_txt_x, 1.5 * mm, p_lines[1])

        # ---------- Часть 4 (30 мм): QR-код и номер детали DETAL ----------
        c.setStrokeColor(black)
        c.setFillColor(black)
        c.setLineWidth(0.5)
        bc_val = clean_str(rec.get('DETAL'))
        qr_reader = get_qr_reader(bc_val)
        qr_size = 24.5 * mm
        cx4 = p4_x + p4_w / 2.0
        qr_x = cx4 - qr_size / 2.0
        qr_y = 8.2 * mm

        if qr_reader is not None:
            c.drawImage(qr_reader, qr_x, qr_y, width=qr_size, height=qr_size, preserveAspectRatio=True, mask='auto')
        else:
            c.rect(qr_x, qr_y, qr_size, qr_size, stroke=1, fill=0)

        if bc_val:
            sz_bc = _fit_font_size(c, bc_val, FONT_BOLD, 8.2, 6.0, p4_w - 2 * mm)
            c.setFont(FONT_BOLD, sz_bc)
            c.drawCentredString(cx4, 2.6 * mm, bc_val)
    finally:
        c.restoreState()


def build_pdf_a4_to(target, title_tag, parts, keep_raskroi_order=False, geom_cache=None):
    """
    Генерирует PDF формата A4 (книжная, 205 × 36 мм, 8 этикеток на лист):
      - сплошной поток (в т.ч. в режиме «по группам», без разрывов между группами);
      - без заголовков групп и номеров страниц;
      - минимальные верхнее и нижнее поля (4.5 мм);
      - только горизонтальные линии разграничения между этикетками.
    """
    register_fonts()
    if geom_cache is None:
        geom_cache = fetch_geometries_for_parts(parts)

    pw, ph = A4
    label_w = A4_LABEL_W_MM * mm
    label_h = A4_LABEL_H_MM * mm
    margin_top = A4_MARGIN_TOP_MM * mm
    margin_x = (pw - label_w) / 2.0
    per_page = A4_LABELS_PER_PAGE

    c = Canvas(target, pagesize=A4)
    c.setTitle(f'{VERSION} — Этикетки A4 {title_tag}')

    groups = sort_for_print(parts, keep_raskroi_order=keep_raskroi_order)
    flat_items = [rec for _group_name, grp_items in groups for rec in grp_items]

    idx = 0
    total_items = len(flat_items)
    while idx < total_items:
        for slot in range(per_page):
            if idx >= total_items:
                break
            y = ph - margin_top - (slot + 1) * label_h
            try:
                draw_label_a4(c, margin_x, y, flat_items[idx], geom_cache=geom_cache)
            except Exception as e:
                print(f"⚠ Ошибка отрисовки A4 {flat_items[idx].get('DETAL')}: {e}")
            if slot < per_page - 1:
                c.saveState()
                c.setStrokeColor(black)
                c.setLineWidth(0.5)
                c.line(margin_x, y, margin_x + label_w, y)
                c.restoreState()
            idx += 1
        c.showPage()
    c.save()


def build_pdf_a4_bytes(title_tag, parts, keep_raskroi_order=False, geom_cache=None):
    buf = io.BytesIO()
    build_pdf_a4_to(buf, title_tag, parts, keep_raskroi_order=keep_raskroi_order, geom_cache=geom_cache)
    buf.seek(0)
    return buf


def build_pdf_to(target, title_tag, parts, keep_raskroi_order=False, geom_cache=None, page_format='THERMO'):
    if str(page_format or 'THERMO').upper() == 'A4':
        build_pdf_a4_to(target, title_tag, parts, keep_raskroi_order=keep_raskroi_order, geom_cache=geom_cache)
        return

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


def build_pdf_bytes(title_tag, parts, keep_raskroi_order=False, geom_cache=None, page_format='THERMO'):
    buf = io.BytesIO()
    build_pdf_to(
        buf, title_tag, parts,
        keep_raskroi_order=keep_raskroi_order,
        geom_cache=geom_cache,
        page_format=page_format,
    )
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


def get_default_printer():
    """Возвращает имя принтера по умолчанию операционной системы (или пустую строку)."""
    if sys.platform == 'win32':
        try:
            import win32print
            return str(win32print.GetDefaultPrinter() or '').strip()
        except Exception:
            return ''
    try:
        import subprocess
        out = subprocess.check_output(['lpstat', '-d'], text=True, stderr=subprocess.DEVNULL, timeout=3)
        for line in out.splitlines():
            if ':' in line:
                return line.split(':', 1)[1].strip()
    except Exception:
        pass
    return ''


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

        def _on_wheel(ev):
            if ev.delta:
                canvas.yview_scroll(int(-1 * (ev.delta / 120)), 'units')
        canvas.bind('<MouseWheel>', _on_wheel)
        self.frame.bind('<MouseWheel>', _on_wheel)

        self.vars = {}
        for row, (key, title) in enumerate(LAYOUT_LABELS.items()):
            lbl = ttk.Label(self.frame, text=title)
            lbl.grid(row=row, column=0, sticky='w', pady=2, padx=4)
            lbl.bind('<MouseWheel>', _on_wheel)
            init_val = int(LAYOUT[key]) if key in INT_KEYS else round(float(LAYOUT[key]), 2)
            var = tk.StringVar(value=str(init_val))
            self.vars[key] = var
            if key in ('vec_line_w', 'vec_open_line_w'):
                from_, to_, step = 0.2, 2.5, 0.05
            elif key == 'vec_highlight_line_w':
                from_, to_, step = 0.25, 8.0, 0.05
            elif key == 'vec_infill_vert_fs':
                from_, to_, step = 0.0, 6.0, 0.1
            elif key in ('print_offset_x', 'print_offset_y'):
                from_, to_, step = -10.0, 10.0, 0.5
            elif key in ('vec_show_dims', 'vec_highlight_part', 'vec_show_infill'):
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
            sp.bind('<FocusOut>', lambda e: self.apply_live())

        self.lbl_path = ttk.Label(
            self.win,
            text=f'Файл макета: {LAYOUT_FILE}',
            font=('Segoe UI', 8),
            foreground='#475569',
            padding=(10, 2),
        )
        self.lbl_path.pack(side=tk.BOTTOM, fill=tk.X)

        bar = ttk.Frame(self.win, padding=8)
        bar.pack(side=tk.BOTTOM, fill=tk.X)
        ttk.Button(bar, text='💾 Сохранить в JSON', command=self.save).pack(side=tk.LEFT, padx=4)
        ttk.Button(bar, text='🔄 Сброс', command=self.reset).pack(side=tk.LEFT, padx=4)
        ttk.Button(bar, text='Применить', command=self.apply_live).pack(side=tk.RIGHT, padx=4)

    def apply_live(self):
        for k, var in self.vars.items():
            try:
                raw_s = str(var.get()).replace(',', '.').strip()
                if not raw_s:
                    continue
                v = float(raw_s)
                LAYOUT[k] = int(round(v)) if k in INT_KEYS else round(v, 2)
            except (tk.TclError, ValueError):
                pass
        self.on_change()

    def save(self):
        self.apply_live()
        try:
            saved_path = save_layout()
        except Exception as e:
            messagebox.showerror('Ошибка сохранения макета', str(e), parent=self.win)
            return
        self.lbl_path.configure(text=f'Файл макета: {saved_path}')
        messagebox.showinfo('Сохранено', f'Макет сохранён:\n{saved_path}', parent=self.win)

    def reset(self):
        LAYOUT.update(DEFAULT_LAYOUT)
        for k, var in self.vars.items():
            init_val = int(LAYOUT[k]) if k in INT_KEYS else round(float(LAYOUT[k]), 2)
            var.set(str(init_val))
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