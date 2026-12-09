# -*- coding: utf-8 -*-
"""
Модуль 5: cnc_engine.py (v5.8)
Движок расчета технологических операций и формирования файлов выгрузки ЧПУ:
  - STURTZ (STBAZ-IPT-4000): генерация файлов .sob (Ver02.07-00) и .soe (этикетки EDNT / EDNR)
  - RAPID (MFC Evolution): генерация файлов .ubz (строки P и N с L1..L14 и L-полями операций)
  - Управление сопоставлением артикулов профиля (MATART -> 13-значный код STURTZ и 6-значный PRGNR RAPID)
    с автоматической синхронизацией через таблицу БД MySQL `CCALC`.`PROFILE_PARAMS`.
"""

import os
import re
import json
from config_db import (
    SRC_DB,
    connect_db,
    clean_str
)

# ================== ШАБЛОНЫ ПРОФИЛЕЙ СТАНКА (STURTZ 13 зн. / RAPID PRGNR) ==================
DEFAULT_BR_TO_PROFILE = {
    'BR-05000': '1032130010001',
    'BR-01000': '1012130010001',
    'BR-03000': '1021030010001',
    'BR-07000': '1012080010001',
    'BR-08000': '1022140010001',
    'BR-09000': '1032320010001',
}
BR_TO_PROFILE = dict(DEFAULT_BR_TO_PROFILE)

TEMPLATE_PROFILES = {
    '1012130010001': {'name': 'Рама 60 мм (BR-01000)',    'type': 'рама',    'prgnr': '716000'},
    '1012080010001': {'name': 'Рама 70 мм (BR-07000)',    'type': 'рама',    'prgnr': '717000'},
    '1012330010001': {'name': 'Рама 60 мм альт.',         'type': 'рама',    'prgnr': '716000'},
    '1032130010001': {'name': 'Створка 60 мм (BR-05000)', 'type': 'створка', 'prgnr': '726000'},
    '1032320010001': {'name': 'Створка 70 мм (BR-09000)', 'type': 'створка', 'prgnr': '727000'},
    '1032350010001': {'name': 'Створка 60 мм белая',      'type': 'створка', 'prgnr': '726000'},
    '1021030010001': {'name': 'Импост 60 мм (BR-03000)',  'type': 'импост',  'prgnr': '736000'},
    '1022140010001': {'name': 'Импост 70 мм (BR-08000)',  'type': 'импост',  'prgnr': '737000'},
    '1022350010001': {'name': 'Импост 70 мм белый',       'type': 'импост',  'prgnr': '737000'},
    '1042130010001': {'name': 'Штульп (B21314-09000)',    'type': 'штульп',  'prgnr': '747000'},
}

PROFILE_TYPES = {k: v['type'] for k, v in TEMPLATE_PROFILES.items()}
RAPID_PROFILE_TO_PRGN = {k: v['prgnr'] for k, v in TEMPLATE_PROFILES.items()}

TEMP_PROFILE_TABLE = {}
PROFILE_CACHE_FILE = 'temp_profile_mapping.json'

WORK_NAMES = {
    '0101': 'Фреза 12 мм',
    '0201': 'Дренаж наружу вниз',
    '0301': 'Разметка T пластик',
    '0999': 'Фрез. под резину (рама/импост)',
    '1101': 'Дренаж фальца 45°',
    '1601': 'Дренаж фальца створки под 45°',
    '1331': 'Разметка T металл',
    '1801': 'Дренаж наружу',
    '1803': 'Вентиляция фальца (створка)',
    '1804': 'Фрез. под резину (створка)',
    '1901': 'Фрез. 3 отв. под ручку',
    '4401': 'Шуруповёрт',
    '4501': 'Сверление под крепёж',
}

# Перевод ориентации из BASE7 / ZUH30 в стандарт STURTZ (STABA п. 3.4: O, U, L, R, S, W)
LOC_TO_STURTZ = {'T': 'O', 'B': 'U', 'H': 'W', 'V': 'S', 'L': 'L', 'R': 'R'}
RU_ORIENT_TO_EN = {'В': 'T', 'Н': 'B', 'Л': 'L', 'П': 'R', 'V': 'V', 'H': 'H'}
LOCATION_MEANING = {
    'T': 'верх (O)', 'B': 'низ (U)', 'L': 'лево (L)', 'R': 'право (R)',
    'V': 'вертикальный (S)', 'H': 'горизонтальный (W)',
}

NEW_VER = 'Ver02.07-00'
S_CODE = '113292'

NOTE_TRIGGER_DN    = 'DN'
NOTE_TRIGGER_D25   = 'D25'
NOTE_TRIGGER_25D   = '25D'
NOTE_TRIGGER_2SIDE = '2х стор ручка'

# --- Параметры операций (в 0.1 мм, как в STURTZ / RAPID) ---
W4401_EDGE_BY_TYPE = {'рама': 1080, 'импост': 1080, 'створка': 1190}
W4401_EDGE_DEFAULT = 1080
W4401_MAX_STEP     = 3000
W4401_MIN_SPAN     = 1000
W4401_SHIFT        = 200
W4401_TOL          = 100
W4401_TAIL         = '00000'

W1901_TAIL_DEFAULT  = '00350'
W1901_TAIL_D25      = '00450'
W1901_HANDLE_OFFSET = 500

W0101_TAIL_FROM_0301 = '00000'
W0101_TAIL_FROM_1901 = '00600'

W0201_EDGE_RAMA     = 1900
W0201_EDGE_STVORKA  = 1950
W0201_EDGE_IMPOST   = 1850
W0201_TAIL_STD      = '00200'
W0201_TAIL_IMPOST   = '00100'
W0201_L_CENTER      = 11000
W0201_L_TWO         = 22000
W0201_GAP_THRESHOLD = 11000

W1101_EDGE     = 1100
W1101_OFFSET   = 750
W1101_L_CENTER = 11000
W1101_L_TWO    = 22000
W1101_TAIL     = '00200'

W1601_EDGE    = 1300
W1601_L_LIMIT = 11000
W1601_TAIL    = '00200'

W1801_TAIL      = '00200'
W_RUBBER_OFFSET = 340

W4501_BY_PROFILE = {
    '1012130010001': 550, '1012080010001': 550, '1012330010001': 577,
    '1032130010001': 720, '1032320010001': 730, '1032350010001': 700,
}
W4501_DEFAULT    = 600
W4501_TAIL       = '00000'
W4501_SKIP_TYPES = {'импост'}

# --- Маппинг STURTZ -> RAPID (MFC Evolution) ---
RAPID_W_COMMON = {
    '0201': '7000',
    '0301': '7030',
    '1331': '7018',
    '1801': '7002',
    '4401': '7020',
    '4501': '7020',
}

RAPID_W_BY_TYPE = {
    'рама':    {'0101': '7181', '1101': '7004', '0999': '7014', '0903': '7016'},
    'импост':  {'0101': '7181', '1101': '7004', '0999': '7014', '0903': '7016'},
    'створка': {'0101': '7182', '1601': '7004', '1804': '7015', '1803': '7017'},
}

RAPID_W1901_DEFAULT = ['7160', '7180']
RAPID_W1901_25D     = ['7165', '7180']
RAPID_W1901_2SIDE   = ['7165', '7166', '7180']

RAPID_BARCODE_START = '0000900901'
RAPID_BARCODE_FILE  = 'rapid_barcode.json'
RAPID_L5_DEFAULT    = '00540'
RAPID_L6_SUBTRACT   = 1400  # 140 мм в 0.1 мм


# ================== ТРАНСЛИТЕРАЦИЯ И УПРАВЛЕНИЕ ШТРИХ-КОДОМ RAPID ==================
TRANSLIT_TABLE = {
    'а':'a','б':'b','в':'v','г':'g','д':'d','е':'e','ё':'e','ж':'zh','з':'z',
    'и':'i','й':'j','к':'k','л':'l','м':'m','н':'n','о':'o','п':'p','р':'r',
    'с':'s','т':'t','у':'u','ф':'f','х':'h','ц':'c','ч':'ch','ш':'sh',
    'щ':'sch','ъ':'','ы':'y','ь':'','э':'e','ю':'ju','я':'ja',
    'А':'A','Б':'B','В':'V','Г':'G','Д':'D','Е':'E','Ё':'E','Ж':'Zh','З':'Z',
    'И':'I','Й':'J','К':'K','Л':'L','М':'M','Н':'N','О':'O','П':'P','Р':'R',
    'С':'S','Т':'T','У':'U','Ф':'F','Х':'H','Ц':'C','Ч':'Ch','Ш':'Sh',
    'Щ':'Sch','Ъ':'','Ы':'Y','Ь':'','Э':'E','Ю':'Ju','Я':'Ja',
}


def transliterate(text):
    if not text:
        return ''
    return ''.join(TRANSLIT_TABLE.get(ch, ch) for ch in str(text))


class BarcodeManager:
    def __init__(self, log_path=RAPID_BARCODE_FILE, initial_value=None):
        self.log_path = log_path
        if initial_value is not None and len(str(initial_value)) == 10 and str(initial_value).isdigit():
            self.value = str(initial_value)
        else:
            self.value = self._load()

    def _load(self):
        if os.path.isfile(self.log_path):
            try:
                with open(self.log_path, 'r', encoding='utf-8') as f:
                    v = str(json.load(f).get('last', RAPID_BARCODE_START))
                    if len(v) == 10 and v.isdigit():
                        return v
            except Exception:
                pass
        return RAPID_BARCODE_START

    def reload(self):
        self.value = self._load()
        return self.value

    def clone(self):
        """Создаёт независимую копию счётчика (для предпросмотра или атомарной выгрузки)."""
        return BarcodeManager(log_path=self.log_path, initial_value=self.value)

    def next(self):
        current = self.value
        try:
            self.value = f"{int(self.value) + 1:010d}"
        except ValueError:
            self.value = RAPID_BARCODE_START
        return current

    def save(self):
        try:
            with open(self.log_path, 'w', encoding='utf-8') as f:
                json.dump({'last': self.value}, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def reset(self):
        self.value = RAPID_BARCODE_START
        self.save()


# ================== ТАБЛИЦА СООТВЕТСТВИЯ ПРОФИЛЕЙ (MATART -> STURTZ / RAPID) ==================
def load_temp_profile_table(load_db=True):
    TEMP_PROFILE_TABLE.clear()
    BR_TO_PROFILE.clear()
    BR_TO_PROFILE.update(DEFAULT_BR_TO_PROFILE)

    # 1. Сначала загружаем локальный кэш JSON как резервный
    if os.path.isfile(PROFILE_CACHE_FILE):
        try:
            with open(PROFILE_CACHE_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                if isinstance(data, dict):
                    for k, v in data.items():
                        TEMP_PROFILE_TABLE[k] = v
                        if isinstance(v, dict) and v.get('template_code'):
                            tcode = v['template_code']
                            BR_TO_PROFILE[k] = tcode
                            if v.get('type'):
                                PROFILE_TYPES[tcode] = v['type']
                            if v.get('prgnr'):
                                RAPID_PROFILE_TO_PRGN[tcode] = v['prgnr']
        except Exception:
            pass

    if not load_db:
        return

    # 2. Загружаем актуальные соответствия из центральной таблицы БД CCALC.PROFILE_PARAMS
    conn = None
    try:
        conn = connect_db(SRC_DB)
        with conn.cursor(dictionary=True) as cur:
            cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'PROFILE_PARAMS'")
            if cur.fetchone():
                cur.execute(
                    f"SELECT `MATART`, `MATNAME`, `REF_PROFILE_CODE` "
                    f"FROM `{SRC_DB}`.`PROFILE_PARAMS` "
                    f"WHERE `REF_PROFILE_CODE` IS NOT NULL AND `REF_PROFILE_CODE` != ''"
                )
                for row in cur.fetchall():
                    art = clean_str(row.get('MATART'))
                    tcode = clean_str(row.get('REF_PROFILE_CODE')).split('|')[0].strip()
                    desc = clean_str(row.get('MATNAME'))
                    if art and tcode in TEMPLATE_PROFILES:
                        tpl = TEMPLATE_PROFILES[tcode]
                        TEMP_PROFILE_TABLE[art] = {
                            'template_code': tcode,
                            'template_name': tpl['name'],
                            'type': tpl['type'],
                            'prgnr': tpl['prgnr'],
                            'desc': desc,
                        }
                        BR_TO_PROFILE[art] = tcode
                        PROFILE_TYPES[tcode] = tpl['type']
                        RAPID_PROFILE_TO_PRGN[tcode] = tpl['prgnr']
    except Exception:
        pass
    finally:
        if conn:
            try:
                conn.close()
            except Exception:
                pass


def save_temp_profile_table():
    try:
        with open(PROFILE_CACHE_FILE, 'w', encoding='utf-8') as f:
            json.dump(TEMP_PROFILE_TABLE, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def register_profile_mapping(raw_article, template_code, desc='', save_disk=True, save_db=True):
    raw_article = str(raw_article).strip()
    template_code = str(template_code).split('|')[0].strip()
    tpl = TEMPLATE_PROFILES.get(template_code, {})
    ptype = tpl.get('type', PROFILE_TYPES.get(template_code, 'рама'))
    prgnr = tpl.get('prgnr', RAPID_PROFILE_TO_PRGN.get(template_code, '716000'))
    tname = tpl.get('name', f"Шаблон {template_code}")
    ref_display = f"{template_code} | {tname}"

    TEMP_PROFILE_TABLE[raw_article] = {
        'template_code': template_code,
        'template_name': tname,
        'type': ptype,
        'prgnr': prgnr,
        'desc': desc,
    }
    BR_TO_PROFILE[raw_article] = template_code
    PROFILE_TYPES[template_code] = ptype
    RAPID_PROFILE_TO_PRGN[template_code] = prgnr

    # Записываем соответствие эталонному профилю в MySQL только если save_db=True
    if save_db:
        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor() as cur:
                cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'PROFILE_PARAMS'")
                if cur.fetchone():
                    cur.execute(f"""
                        INSERT INTO `{SRC_DB}`.`PROFILE_PARAMS`
                            (`MATART`, `MATNAME`, `REF_PROFILE_CODE`, `REF_PROFILE_DISPLAY`)
                        VALUES (%s, %s, %s, %s)
                        ON DUPLICATE KEY UPDATE
                            `REF_PROFILE_CODE` = VALUES(`REF_PROFILE_CODE`),
                            `REF_PROFILE_DISPLAY` = VALUES(`REF_PROFILE_DISPLAY`),
                            `MATNAME` = IF(`MATNAME` IS NULL OR `MATNAME` = '', VALUES(`MATNAME`), `MATNAME`)
                    """, (raw_article, desc, template_code, ref_display))
                    conn.commit()
        except Exception:
            pass
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

    if save_disk:
        save_temp_profile_table()


def delete_profile_mapping(raw_article, save_disk=True, save_db=True):
    """Удаляет пользовательскую привязку артикула из памяти, локального JSON и БД PROFILE_PARAMS."""
    raw_article = str(raw_article or '').strip()
    if not raw_article:
        return

    TEMP_PROFILE_TABLE.pop(raw_article, None)
    if raw_article in DEFAULT_BR_TO_PROFILE:
        BR_TO_PROFILE[raw_article] = DEFAULT_BR_TO_PROFILE[raw_article]
    else:
        BR_TO_PROFILE.pop(raw_article, None)

    if save_db:
        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor() as cur:
                cur.execute(f"SHOW TABLES FROM `{SRC_DB}` LIKE 'PROFILE_PARAMS'")
                if cur.fetchone():
                    cur.execute(
                        f"UPDATE `{SRC_DB}`.`PROFILE_PARAMS` "
                        f"SET `REF_PROFILE_CODE` = '', `REF_PROFILE_DISPLAY` = '' "
                        f"WHERE `MATART` = %s",
                        (raw_article,)
                    )
                    conn.commit()
        except Exception:
            pass
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

    if save_disk:
        save_temp_profile_table()


def suggest_template_for_article(raw_article, desc='', ptype_int=None):
    s = f"{raw_article} {desc}".lower()
    is_70 = any(x in s for x in ('70', 'r70', 'дезайт', 'делайт', 'грацио', 'интелио', '76', '80'))

    if 'штульп' in s or 'shtulp' in s or 'b21314' in s:
        return '1042130010001'
    if ptype_int == 2 or 'створк' in s or 'stvorka' in s:
        return '1032320010001' if is_70 else '1032130010001'
    if ptype_int == 3 or 'импост' in s or 'impost' in s:
        return '1022140010001' if is_70 else '1021030010001'
    return '1012080010001' if is_70 else '1012130010001'


def resolve_profile_code(raw_code, matname='', ptype_int=1):
    raw_code = str(raw_code or '').strip()
    if raw_code in TEMP_PROFILE_TABLE:
        return TEMP_PROFILE_TABLE[raw_code]['template_code']
    if raw_code in BR_TO_PROFILE:
        return BR_TO_PROFILE[raw_code]
    return suggest_template_for_article(raw_code, matname, ptype_int)


# ================== МАТЕМАТИКА ОПЕРАЦИЙ STURTZ / RAPID ==================
def get_w4401_edge(pt):
    return W4401_EDGE_BY_TYPE.get(pt, W4401_EDGE_DEFAULT)


def compute_w4401_positions(L, edge):
    if L is None or L < 2 * edge:
        return []
    span = L - 2 * edge
    if span < W4401_MIN_SPAN:
        return [L // 2]
    N = max(1, (span + W4401_MAX_STEP - 1) // W4401_MAX_STEP)
    step = span / N
    return [int(round(edge + i * step)) for i in range(N + 1)]


def compute_w4401_with_handle(L, w1901_pos, edge):
    if L is None or L < 2 * edge:
        return []
    left_end = w1901_pos - W1901_HANDLE_OFFSET
    right_beg = w1901_pos + W1901_HANDLE_OFFSET
    right_end = L - edge
    result = []
    if left_end > edge:
        span = left_end - edge
        N = max(1, (span + W4401_MAX_STEP - 1) // W4401_MAX_STEP)
        step = span / N
        for i in range(N + 1):
            result.append(int(round(edge + i * step)))
    elif edge <= left_end:
        result.append(edge)
    if right_end > right_beg:
        span = right_end - right_beg
        N = max(1, (span + W4401_MAX_STEP - 1) // W4401_MAX_STEP)
        step = span / N
        for i in range(N + 1):
            result.append(int(round(right_beg + i * step)))
    elif right_beg <= right_end:
        result.append(right_beg)
    return sorted(set(p for p in result if edge <= p <= right_end))


def filter_w4401_handle(positions, w1901_pos):
    if w1901_pos is None:
        return positions
    zs = w1901_pos - W1901_HANDLE_OFFSET
    ze = w1901_pos + W1901_HANDLE_OFFSET
    return [p for p in positions if not (zs < p < ze)]


def apply_w0301_shift(positions, w0301_positions, L=None, w1901_pos=None, edge=0):
    if not w0301_positions:
        return positions
    zs = (w1901_pos - W1901_HANDLE_OFFSET) if w1901_pos is not None else None
    ze = (w1901_pos + W1901_HANDLE_OFFSET) if w1901_pos is not None else None

    def _is_valid(cand):
        if L is not None:
            min_p = max(1, edge) if edge else 1
            max_p = min(L - 1, L - edge) if edge else (L - 1)
            if not (min_p <= cand <= max_p):
                return False
        if zs is not None and (zs < cand < ze):
            return False
        if any(abs(cand - q) <= W4401_TOL for q in w0301_positions):
            return False
        return True

    out = []
    for p in positions:
        if not any(abs(p - q) <= W4401_TOL for q in w0301_positions):
            out.append(p)
            continue
        if _is_valid(p + W4401_SHIFT):
            out.append(p + W4401_SHIFT)
        elif _is_valid(p - W4401_SHIFT):
            out.append(p - W4401_SHIFT)
    return sorted(set(out))


def compute_w0201_rama(L, w0301_positions):
    if L is None or L < 2 * W0201_EDGE_RAMA:
        return []
    positions = [W0201_EDGE_RAMA, L - W0201_EDGE_RAMA]
    if w0301_positions:
        sorted_w = sorted(w0301_positions)
        for p in sorted_w:
            positions.append(p)
        for i in range(len(sorted_w) - 1):
            if sorted_w[i + 1] - sorted_w[i] > W0201_GAP_THRESHOLD:
                positions.append((sorted_w[i] + sorted_w[i + 1]) // 2)
    else:
        if L > W0201_L_TWO:
            span = L - 2 * W0201_EDGE_RAMA
            positions.append(W0201_EDGE_RAMA + span // 3)
            positions.append(W0201_EDGE_RAMA + 2 * span // 3)
        elif L > W0201_L_CENTER:
            positions.append(L // 2)
    return sorted(set(p for p in positions if 0 < p < L))


def compute_w0201_stvorka(L):
    if L is None or L < 2 * W0201_EDGE_STVORKA:
        return []
    return [W0201_EDGE_STVORKA, L - W0201_EDGE_STVORKA]


def compute_w0201_impost(L):
    if L is None or L < 2 * W0201_EDGE_IMPOST:
        return []
    return [W0201_EDGE_IMPOST, L - W0201_EDGE_IMPOST]


def compute_w1101_positions(L, w0301_positions):
    if L is None or L < 2 * W1101_EDGE:
        return []
    positions = [W1101_EDGE, L - W1101_EDGE]
    if w0301_positions:
        for p in w0301_positions:
            positions.append(p - W1101_OFFSET)
            positions.append(p + W1101_OFFSET)
    else:
        if L > W1101_L_TWO:
            span = L - 2 * W1101_EDGE
            positions.append(W1101_EDGE + span // 3)
            positions.append(W1101_EDGE + 2 * span // 3)
        elif L > W1101_L_CENTER:
            positions.append(L // 2)
    return sorted(set(p for p in positions if 0 < p < L))


def compute_w1601_positions(L):
    if L is None or L < 2 * W1601_EDGE:
        return []
    positions = [W1601_EDGE, L - W1601_EDGE]
    if L > W1601_L_LIMIT:
        positions.append(L // 2)
    return sorted(set(positions))


def collect_works_for_part(profile_code, profile_type, L_10, location, w_source, note_DN, note_D25, add_w4501):
    """
    Генерирует полный список работ для детали:
    0101, 0201, 0301, 0999, 1101, 1601, 1801, 1804, 1901, 4401, 4501.
    Все координаты L_10 и pos — в десятых долях миллиметра (0.1 мм).
    """
    L = int(L_10) if L_10 else None
    w0301_positions = []
    w1901_position = None
    existing = {k: set() for k in ('0999', '1101', '0201', '1601', '1801', '1804')}

    for w in w_source:
        mw = re.match(r'W0301/00/(\d+)/', w)
        if mw:
            p_val = int(mw.group(1))
            if not L or 0 < p_val < L:
                w0301_positions.append(p_val)
        mw = re.match(r'W1901/00/(\d+)/', w)
        if mw and w1901_position is None:
            p_val = int(mw.group(1))
            if not L or 0 < p_val < L:
                w1901_position = p_val
        for code in existing:
            mw = re.match(rf'W{code}/00/(\d+)/', w)
            if mw:
                existing[code].add(int(mw.group(1)))

    w_items = []

    for w in w_source:
        m1901_mod = re.match(r'W1901/00/(\d+)/', w)
        if m1901_mod:
            pos = int(m1901_mod.group(1))
            if L and pos >= L:
                continue
            tail = W1901_TAIL_D25 if note_D25 else W1901_TAIL_DEFAULT
            w = f"W1901/00/{pos:05d}/{tail}"

        mw = re.match(r'W(\d+)/00/(\d+)/', w)
        if mw:
            pos = int(mw.group(2))
            if L and pos >= L:
                continue
            w_items.append((pos, mw.group(1), w))

        m0301 = re.match(r'W0301/00/(\d+)/', w)
        if m0301:
            pos = int(m0301.group(1))
            if not L or pos < L:
                w_items.append((pos, '0101', f"W0101/00/{pos:05d}/{W0101_TAIL_FROM_0301}"))
        m1901 = re.match(r'W1901/00/(\d+)/', w)
        if m1901:
            pos = int(m1901.group(1))
            if not L or pos < L:
                w_items.append((pos, '0101', f"W0101/00/{pos:05d}/{W0101_TAIL_FROM_1901}"))

    # W4501 (Сверление под крепёж)
    if add_w4501 and L and profile_type not in W4501_SKIP_TYPES:
        pos = W4501_BY_PROFILE.get(profile_code, W4501_DEFAULT)
        if pos < L:
            w_items.append((pos, '4501', f"W4501/00/{pos:05d}/{W4501_TAIL}"))

    # W1101 (Дренаж фальца 45° — рама B и импост H)
    if L and ((profile_type == 'рама' and location == 'B')
              or (profile_type == 'импост' and location == 'H')):
        for p in compute_w1101_positions(L, w0301_positions):
            if 0 < p < L and p not in existing['1101']:
                w_items.append((p, '1101', f"W1101/00/{p:05d}/{W1101_TAIL}"))
                existing['1101'].add(p)

    # W0201 / W1801 (Дренаж наружу вниз / наружу)
    if L:
        if profile_type == 'рама' and location == 'B':
            positions = compute_w0201_rama(L, w0301_positions)
            if note_DN:
                for p in positions:
                    if p not in existing['1801']:
                        w_items.append((p, '1801', f"W1801/00/{p:05d}/{W1801_TAIL}"))
                        existing['1801'].add(p)
            else:
                for p in positions:
                    if p not in existing['0201']:
                        w_items.append((p, '0201', f"W0201/00/{p:05d}/{W0201_TAIL_STD}"))
                        existing['0201'].add(p)
        elif profile_type == 'створка' and location in ('T', 'B'):
            for p in compute_w0201_stvorka(L):
                if p not in existing['0201']:
                    w_items.append((p, '0201', f"W0201/00/{p:05d}/{W0201_TAIL_STD}"))
                    existing['0201'].add(p)
        elif profile_type == 'импост' and location == 'V':
            for p in compute_w0201_impost(L):
                if p not in existing['0201']:
                    w_items.append((p, '0201', f"W0201/00/{p:05d}/{W0201_TAIL_IMPOST}"))
                    existing['0201'].add(p)
        elif profile_type == 'импост' and location == 'H':
            for p in compute_w0201_impost(L):
                if p not in existing['1801']:
                    w_items.append((p, '1801', f"W1801/00/{p:05d}/{W1801_TAIL}"))
                    existing['1801'].add(p)

    # W1601 (Дренаж фальца створки под 45° — створка T/B)
    if L and profile_type == 'створка' and location in ('T', 'B'):
        for p in compute_w1601_positions(L):
            if p not in existing['1601']:
                w_items.append((p, '1601', f"W1601/00/{p:05d}/{W1601_TAIL}"))
                existing['1601'].add(p)

    # W0999 / W1804 (Фрезеровка под резину вокруг импоста W0301 ± 34.0 мм)
    if L and w0301_positions:
        for p in w0301_positions:
            for delta in (-W_RUBBER_OFFSET, W_RUBBER_OFFSET):
                new_p = p + delta
                if not (0 < new_p < L):
                    continue
                if profile_type in ('рама', 'импост'):
                    if new_p not in existing['0999']:
                        w_items.append((new_p, '0999', f"W0999/00/{new_p:05d}/00000"))
                        existing['0999'].add(new_p)
                elif profile_type == 'створка':
                    if new_p not in existing['1804']:
                        w_items.append((new_p, '1804', f"W1804/00/{new_p:05d}/00000"))
                        existing['1804'].add(new_p)

    # W4401 (Шуруповёрт крепления армирования)
    edge = get_w4401_edge(profile_type)
    if L and profile_type != 'штульп':
        if w1901_position is not None:
            positions = compute_w4401_with_handle(L, w1901_position, edge)
        else:
            positions = compute_w4401_positions(L, edge)
        positions = filter_w4401_handle(positions, w1901_position)
        positions = apply_w0301_shift(
            positions, w0301_positions, L=L, w1901_pos=w1901_position, edge=edge
        )
        positions = filter_w4401_handle(positions, w1901_position)
        for p in positions:
            if 0 < p < L:
                w_items.append((p, '4401', f"W4401/00/{p:05d}/{W4401_TAIL}"))

    return w_items, w0301_positions, w1901_position


# ================== СТРОИТЕЛИ ФОРМАТОВ STURTZ (.sob / .soe) И RAPID (.ubz) ==================
def build_ksn(stab, length_10, profile_code, description, storage="000000"):
    pcode = str(profile_code)[:13]
    desc = str(description)[:20]
    stor = str(storage)[:6]
    return (f"KSN{int(stab) % 1000:03d}L{int(length_10):05d}T{pcode:<13}"
            f"B{desc:<20}O{stor:<6}")


def build_ktn(part, cart, comp, order, pos, elem, location_stz,
              profile_code, description, length_10,
              g_val, d_val, s_val, w_val, i_val):
    pcode = str(profile_code)[:13]
    desc = str(description)[:20]
    ord_8 = str(order)[:8]
    pos_9 = str(pos)[:9]
    g_8 = str(g_val)[:8]
    i_18 = str(i_val)[:18]
    return (f"KTN{int(part) % 10000:04d}C{int(cart) % 1000:03d}F{int(comp) % 1000:03d}"
            f"K{ord_8:<8}P{pos_9:<9}E{int(elem) % 1000:03d}"
            f"U{str(location_stz)[:1]}T{pcode:<13}B{desc:<20}L{int(length_10):05d}"
            f"G{g_8:<8}D{d_val}S{s_val}W{w_val}I{i_18:<18}S      Z")


def build_s(length_10):
    return f"S   /{S_CODE:<11}/{int(length_10):05d}"


def build_krl(rem_10, is_scrap=False):
    a_flag = 2 if is_scrap else 1
    return f"KRL{int(rem_10):05d}A{a_flag}D0"


def compute_i(order, cart, comp, elem):
    try:
        comp_digit = str(int(comp) % 10)
    except (ValueError, TypeError):
        comp_digit = '0'
    try:
        cart_3 = f"{int(cart) % 1000:03d}"
    except (ValueError, TypeError):
        cart_3 = '001'
    try:
        elem_3 = f"{int(elem) % 1000:03d}"
    except (ValueError, TypeError):
        elem_3 = '000'
    return f"{str(order):<8}"[:8] + comp_digit + cart_3 + "001" + elem_3


def build_ednt(part_num, text):
    return f"EDNT{int(part_num) % 10000:04d}T{text[:84]}"


def build_ednr(stab_num, text):
    return f"EDNR{int(stab_num) % 1000:03d}T{text[:84]}"


def build_p_row(job, batch, prgnr, count=1):
    job_num = re.sub(r'\D', '', str(job))[-6:].zfill(6)
    return f"P{job_num}{int(batch) % 10000:04d}{str(prgnr)[:10]:<10}{int(count) % 1000:03d}"


def build_n_row(packet, barcode, cut_code, l_fields):
    head = f"N{int(packet) % 1000:03d}C{str(barcode)[:10]:<10}Z001A01{cut_code}0"
    return head + ''.join(l_fields)


def build_l_op(opcode, positions):
    if not positions:
        return ''
    sorted_pos = sorted(set(int(round(p)) for p in positions))
    out_chunks = []
    for i in range(0, len(sorted_pos), 9):
        chunk = sorted_pos[i:i + 9]
        n = len(chunk)
        s = f"L{opcode}{n:1d}" + "".join(f"L{p:05d}" for p in chunk)
        out_chunks.append(s)
    return "".join(out_chunks)


def angle_code(a1, a2):
    return {(45, 45): '00', (90, 45): '01', (45, 90): '02', (90, 90): '03'}.get((int(a1), int(a2)), '00')


def steel_code(articolo):
    if not articolo:
        return '00000'
    digits = re.sub(r'\D', '', str(articolo))
    if not digits:
        return '00000'
    return digits[:5].ljust(5, '0')


def st_to_rapid_opcodes(st_code, profile_type, note_25D, note_2side):
    if st_code == '1901':
        if note_2side:
            return RAPID_W1901_2SIDE
        elif note_25D:
            return RAPID_W1901_25D
        else:
            return RAPID_W1901_DEFAULT

    if st_code in RAPID_W_COMMON:
        return [RAPID_W_COMMON[st_code]]

    if profile_type in RAPID_W_BY_TYPE:
        if st_code in RAPID_W_BY_TYPE[profile_type]:
            return [RAPID_W_BY_TYPE[profile_type][st_code]]

    return None


# ================== ЗАГРУЗКА СОХРАНЕННОГО РАСКРОЯ ИЗ БД И ОБОГАЩЕНИЕ ИЗ BASE7/BASE4 ==================
def fetch_raskroi_data_for_cnc(raskroi_num):
    """
    Читает сохраненный раскрой № raskroi_num из CCALC.RASKROI и подтягивает из CCALC.BASE7 и BASE4:
      - Ориентацию (ORIENT, ORIENT2) для определения стороны обработки (T, B, L, R, V, H)
        с точным ключом (ZAKNUM, BARCODE) / (ZAKNUM, KONNUM, ELEMID)
      - Артикул армирования (из соседней строки BASE7 того же контура OBJID с ELEMID + 1)
      - Примечание конструктора PRIMPROIZV из BASE4 (для триггеров DN, D25, 25D, 2х стор ручка)
    """
    load_temp_profile_table(load_db=True)
    conn = connect_db(SRC_DB)
    try:
        with conn.cursor(dictionary=True) as cur:
            cur.execute(
                f"SELECT * FROM `{SRC_DB}`.`RASKROI` WHERE `RASKROI_NUM` = %s ORDER BY `BAR_INDEX`, `id`",
                (int(raskroi_num),)
            )
            rask_rows = cur.fetchall()
            if not rask_rows:
                return [], {}

            zaknums = sorted({str(r['ZAKNUM']).strip() for r in rask_rows if r.get('ZAKNUM')})
            b7_by_barcode = {}
            b7_by_kon_el = {}
            b7_by_el = {}
            steel_by_obj = {}
            notes_by_zak_kon_id = {}
            notes_by_zak_kon = {}

            if zaknums:
                ph = ", ".join(["%s"] * len(zaknums))
                cur.execute(f"""
                    SELECT
                        b7.ZAKNUM, b7.ZAKID, b7.KONNUM, b7.KONID, b7.KONNAME,
                        b7.ELEMID, b7.OBJID, b7.RAMAID, b7.PROFILTYPE,
                        b7.MATART, b7.MATNAME, b7.MATCOLOR, b7.CODE_DETAL,
                        b7.LENGTH, b7.ORIENT, b7.ORIENT2, b7.BARCODE
                    FROM `{SRC_DB}`.`BASE7` b7
                    WHERE b7.ZAKNUM IN ({ph})
                    ORDER BY b7.ZAKNUM, b7.KONNUM, b7.ELEMID
                """, tuple(zaknums))
                for b7 in cur.fetchall():
                    zk = clean_str(b7.get('ZAKNUM'))
                    kon = b7.get('KONNUM')
                    el = b7.get('ELEMID')
                    obj = b7.get('OBJID')
                    bc = clean_str(b7.get('BARCODE'))
                    pt = clean_str(b7.get('PROFILTYPE'))
                    if pt in ('1', '2', '3'):
                        if bc:
                            b7_by_barcode[(zk, bc)] = b7
                        b7_by_kon_el[(zk, kon, el)] = b7
                        b7_by_el.setdefault((zk, el), b7)
                    else:
                        mname = clean_str(b7.get('MATNAME')).lower()
                        mart = clean_str(b7.get('MATART'))
                        if 'арм' in mname or re.match(r'^\d{5,6}', mart):
                            steel_by_obj[(zk, kon, obj, el)] = {
                                'steel_art': mart,
                                'steel_len': float(b7.get('LENGTH') or 0.0)
                            }

                try:
                    cur.execute(f"""
                        SELECT ZAKNUM, KONNUM, KONID, MAX(PRIMPROIZV) AS PRIM
                        FROM `{SRC_DB}`.`BASE4`
                        WHERE ZAKNUM IN ({ph})
                        GROUP BY ZAKNUM, KONNUM, KONID
                    """, tuple(zaknums))
                    for b4 in cur.fetchall():
                        zk = clean_str(b4.get('ZAKNUM'))
                        prim = clean_str(b4.get('PRIM'))
                        if not prim:
                            continue
                        k_num = b4.get('KONNUM')
                        k_id = b4.get('KONID')
                        notes_by_zak_kon_id[(zk, k_num, k_id)] = prim
                        prev = notes_by_zak_kon.get((zk, k_num), '')
                        if prim not in prev:
                            notes_by_zak_kon[(zk, k_num)] = f"{prev} {prim}".strip() if prev else prim
                except Exception:
                    pass

            unknown_profiles = {}
            for r in rask_rows:
                zk = clean_str(r.get('ZAKNUM'))
                kon = r.get('KONNUM')
                el = r.get('ELEMID')
                bc = clean_str(r.get('BARCODE'))
                b7 = (
                    (b7_by_barcode.get((zk, bc)) if bc else None)
                    or b7_by_kon_el.get((zk, kon, el))
                    or b7_by_el.get((zk, el))
                    or {}
                )

                orient_ru = clean_str(b7.get('ORIENT'))
                orient2 = clean_str(b7.get('ORIENT2'))
                code_det = clean_str(r.get('CODE_DETAL'))
                if not orient_ru and code_det:
                    last_tok = code_det.split()[-1].upper()
                    if last_tok in ('В', 'Н', 'Л', 'П'):
                        orient_ru = last_tok

                ptype = int(r.get('PROFILTYPE') or 1)
                if ptype in (1, 2):
                    loc_en = RU_ORIENT_TO_EN.get(orient_ru, 'L' if orient2 == 'V' else 'T')
                else:
                    loc_en = 'H' if orient2 == 'H' else 'V'

                r['LOCATION_EN'] = loc_en

                st_info = (
                    steel_by_obj.get((zk, kon, r.get('OBJID'), (el + 1) if el is not None else None))
                    or {'steel_art': S_CODE, 'steel_len': max(0.0, float(r.get('PART_LENGTH') or 0) - 106.0)}
                )
                r['STEEL_ART'] = st_info['steel_art']
                r['STEEL_LEN'] = st_info['steel_len']
                r['PRIMPROIZV'] = (
                    notes_by_zak_kon_id.get((zk, kon, r.get('KONID')))
                    or notes_by_zak_kon.get((zk, kon), '')
                )

                raw_art = clean_str(r.get('MATART'))
                if raw_art and raw_art not in BR_TO_PROFILE and raw_art not in TEMP_PROFILE_TABLE:
                    inf = unknown_profiles.setdefault(
                        raw_art,
                        {'desc': clean_str(r.get('MATNAME')), 'ptype': ptype, 'ksn': 0, 'ktn': 0}
                    )
                    inf['ktn'] += 1

            return rask_rows, unknown_profiles
    finally:
        conn.close()


# ================== ГЕНЕРАЦИЯ ДАННЫХ ДЛЯ STURTZ И RAPID ИЗ СТРОК RASKROI ==================
def generate_cnc_from_raskroi_rows(rask_rows, raskroi_num, mode='STURTZ', order_note='',
                                   user_order_key='', add_w4501=False, barcode_mgr=None,
                                   save_barcode=True, log=print):
    """
    На основании строк сохраненного раскроя (из таблицы CCALC.RASKROI):
      - Разворачивает парные хлысты (BAR_MULTIPLIER == 2) в 2 последовательных физических хлыста KSN.
      - Вычисляет все технологические операции (0101, 0201, 0301, 0999, 1101, 1601, 1801, 1804, 1901, 4401, 4501).
      - Для режима STURTZ возвращает (sob_text, soe_text, debug_parts).
      - Для режима RAPID возвращает (ubz_text, '', debug_parts).
      - Флаг save_barcode=False отключает сохранение счетчика штрих-кодов на диск (для предпросмотра).
    """
    bars_map = {}
    for r in rask_rows:
        b_idx = int(r.get('BAR_INDEX') or 1)
        bars_map.setdefault(b_idx, []).append(r)

    physical_bars = []
    for b_idx in sorted(bars_map.keys()):
        b_rows = bars_map[b_idx]
        mult = int(b_rows[0].get('BAR_MULTIPLIER') or 1)
        if mult == 2 and len(b_rows) >= 2 and len(b_rows) % 2 == 0:
            bar_a_rows = [b_rows[i] for i in range(0, len(b_rows), 2)]
            bar_b_rows = [b_rows[i + 1] for i in range(0, len(b_rows), 2)]
            physical_bars.append(bar_a_rows)
            physical_bars.append(bar_b_rows)
        else:
            physical_bars.append(b_rows)

    out_sob = [NEW_VER]
    soe_lines = []
    rapid_parts = []
    debug_parts = []

    stab_counter = 0
    part_counter = 0

    for phys_bar_rows in physical_bars:
        if not phys_bar_rows:
            continue
        stab_counter += 1
        first_r = phys_bar_rows[0]
        raw_art = clean_str(first_r.get('MATART'))
        matname = clean_str(first_r.get('MATNAME'))
        matcolor = clean_str(first_r.get('MATCOLOR'))
        ptype_int = int(first_r.get('PROFILTYPE') or 1)

        profile_code = resolve_profile_code(raw_art, matname, ptype_int)
        profile_type = PROFILE_TYPES.get(profile_code, {1: 'рама', 2: 'створка', 3: 'импост'}.get(ptype_int, 'рама'))

        bar_len_mm = float(first_r.get('BAR_LENGTH') or 6000.0)
        bar_len_10 = int(round(bar_len_mm * 10))
        rem_mm = float(first_r.get('REM_MM') or 0.0)
        rem_10 = int(round(rem_mm * 10))
        is_scrap = bool(first_r.get('IS_SCRAP'))

        desc_translit = transliterate(f"{raw_art[:10]} {matcolor or 'bel'}").strip().ljust(20)[:20]

        ksn_line = build_ksn(stab_counter, bar_len_10, profile_code, desc_translit, storage="000000")
        out_sob.append(ksn_line)

        for f_idx, r in enumerate(phys_bar_rows, start=1):
            part_counter += 1
            zk = clean_str(r.get('ZAKNUM'))
            kon_num = int(r.get('KONNUM') or 1)
            r_ptype = int(r.get('PROFILTYPE') or 1)
            r_art = clean_str(r.get('MATART'))
            r_name = clean_str(r.get('MATNAME'))
            r_color = clean_str(r.get('MATCOLOR'))

            p_code = resolve_profile_code(r_art, r_name, r_ptype)
            p_type = PROFILE_TYPES.get(p_code, {1: 'рама', 2: 'створка', 3: 'импост'}.get(r_ptype, 'рама'))
            if 'штульп' in r_name.lower():
                p_type = 'штульп'

            part_len_mm = float(r.get('PART_LENGTH') or 0.0)
            L_10 = int(round(part_len_mm * 10))
            ang_l = int(r.get('ANGLE_L') or 45)
            ang_r = int(r.get('ANGLE_R') or 45)
            loc_en = r.get('LOCATION_EN', 'L')
            loc_stz = LOC_TO_STURTZ.get(loc_en, 'L')

            combined_note = f"{order_note} {r.get('PRIMPROIZV', '')}".strip()
            note_DN    = NOTE_TRIGGER_DN in combined_note
            note_D25   = NOTE_TRIGGER_D25 in combined_note
            note_25D   = NOTE_TRIGGER_25D in combined_note
            note_2side = NOTE_TRIGGER_2SIDE in combined_note

            w_source = []
            if r.get('WORKS_JSON'):
                try:
                    w_data = json.loads(r['WORKS_JSON'])
                    for w301 in w_data.get('W0301', []):
                        if w301.get('sob_code'):
                            w_source.append(w301['sob_code'])
                        elif w301.get('pos_mm') is not None:
                            p10 = int(round(float(w301['pos_mm']) * 10))
                            w_source.append(f"W0301/00/{p10:05d}/00000")
                    w1901 = w_data.get('1901')
                    if isinstance(w1901, dict) and w1901.get('pos_mm') is not None:
                        p10 = int(round(float(w1901['pos_mm']) * 10))
                        tail = W1901_TAIL_D25 if note_D25 else W1901_TAIL_DEFAULT
                        w_source.append(f"W1901/00/{p10:05d}/{tail}")
                except Exception:
                    pass

            w_items, _, _ = collect_works_for_part(
                p_code, p_type, L_10, loc_en, w_source, note_DN, note_D25, add_w4501
            )

            order_8 = re.sub(r'[^A-Za-z0-9-]', '', user_order_key or zk or f"R{raskroi_num}")[:8].ljust(8)
            det_num_match = re.search(r'\.(\d+)', clean_str(r.get('CODE_DETAL')))
            det_seq = int(det_num_match.group(1)) if det_num_match else (part_counter % 999)
            pos_9 = f"{kon_num % 1000:03d}{det_seq % 1000:03d}001"
            elem_code = {1: 100, 2: 1, 3: 300}.get(r_ptype, 100)
            g_str = f"{ang_l * 10:04d}{ang_r * 10:04d}"
            cart_str = "001"
            comp_str = f"{f_idx % 1000:03d}"
            i_str = compute_i(order_8, cart_str, comp_str, elem_code)

            p_desc = transliterate(f"{r_art[:10]} {r_color or 'bel'}").strip().ljust(20)[:20]

            ktn_out = build_ktn(
                part_counter, cart_str, comp_str, order_8, pos_9, elem_code,
                loc_stz, p_code, p_desc, L_10, g_str, '1', '0', '0', i_str
            )
            w_items_sorted = sorted(w_items, key=lambda x: (x[0], x[1]))
            w_lines_out = [w_line for _, _, w_line in w_items_sorted]

            steel_len_10 = int(round(float(r.get('STEEL_LEN') or max(0.0, part_len_mm - 106.0)) * 10))
            s_out = build_s(steel_len_10 if steel_len_10 > 0 else L_10)

            out_sob.append(ktn_out)
            out_sob.extend(w_lines_out)
            out_sob.append(s_out)

            code_det_str = clean_str(r.get('CODE_DETAL'))
            soe_lines.append(build_ednt(part_counter, transliterate(f"{zk}#{code_det_str}#L:{part_len_mm:.0f}")))
            soe_lines.append(build_ednt(part_counter, transliterate(f"{r_art}#{r_name[:22]}#{r_color}#ST:{r.get('STEEL_ART', '')}")))

            ops_by_code = {}
            works_by_code_debug = {}
            for pos10, st_code, wline in w_items_sorted:
                m_tail = re.match(rf'W{st_code}/00/\d+/(\d+)', wline)
                tail_str = m_tail.group(1) if m_tail else '00000'
                rapid_opcodes = st_to_rapid_opcodes(st_code, p_type, note_25D, note_2side)
                if rapid_opcodes:
                    for opc in rapid_opcodes:
                        ops_by_code.setdefault(opc, []).append(pos10)
                if st_code not in works_by_code_debug:
                    works_by_code_debug[st_code] = {
                        'tail': tail_str,
                        'rapid': rapid_opcodes or [],
                        'positions': []
                    }
                works_by_code_debug[st_code]['positions'].append(pos10 / 10.0)

            cut_c = angle_code(ang_l, ang_r)
            l4_steel = steel_code(r.get('STEEL_ART', ''))
            prgnr = RAPID_PROFILE_TO_PRGN.get(p_code, '716000')

            rapid_parts.append({
                'part_num': part_counter,
                'zaknum': zk,
                'code_detal': code_det_str,
                'profile_code': p_code,
                'profile_type': p_type,
                'raw_art': r_art,
                'prgnr': prgnr,
                'length_10': L_10,
                'length_mm': part_len_mm,
                'location': loc_en,
                'angles': (ang_l, ang_r),
                'cut_code': cut_c,
                'l4': l4_steel,
                'ops_by_code': ops_by_code,
                'works_debug': works_by_code_debug,
                'ksn_stab': f"{stab_counter:03d}",
                'ksn_length_mm': bar_len_mm,
                'ksn_profile_code': p_code,
                'sob_block': [ktn_out] + w_lines_out + [s_out],
            })

            if mode == 'STURTZ':
                debug_parts.append({
                    'ktn_num': part_counter,
                    'zaknum': zk,
                    'code_detal': code_det_str,
                    'profile_code': p_code,
                    'raw_art': r_art,
                    'profile_type': p_type,
                    'location': loc_en,
                    'length_mm': part_len_mm,
                    'angles': (ang_l, ang_r),
                    'cut_code': cut_c,
                    'works': [
                        {
                            'code': sc,
                            'name': WORK_NAMES.get(sc, '?'),
                            'tail': inf['tail'],
                            'rapid_opcodes': inf['rapid'],
                            'positions_mm': sorted(inf['positions']),
                            'code_label': f"W{sc}"
                        }
                        for sc, inf in works_by_code_debug.items()
                    ],
                    'sob_block': [ktn_out] + w_lines_out + [s_out],
                    'ksn_stab': f"{stab_counter:03d}",
                    'ksn_length_mm': bar_len_mm,
                    'ksn_profile_code': p_code,
                })

        out_sob.append(build_krl(rem_10, is_scrap=is_scrap))
        if not is_scrap and rem_mm > 0:
            soe_lines.append(build_ednr(stab_counter, transliterate(f"KRL:{rem_mm:.0f}mm#{raw_art}")))
            soe_lines.append(build_ednr(stab_counter, transliterate(matcolor or 'bel')))

    if mode == 'STURTZ':
        sob_text = "\r\n".join(out_sob) + "\r\n"
        soe_text = "\r\n".join(soe_lines) + "\r\n" if soe_lines else ""
        log(f"STURTZ: сформировано хлыстов KSN={stab_counter}, деталей KTN={part_counter}")
        return sob_text, soe_text, debug_parts

    rapid_parts.sort(key=lambda p: (p['prgnr'], p.get('location', '')))
    ubz_lines = []
    batch = 0
    job_num = re.sub(r'\D', '', str(user_order_key or raskroi_num or '1'))[-6:].zfill(6) or '000001'

    for prgnr in sorted(set(p['prgnr'] for p in rapid_parts)):
        batch += 1
        group = [p for p in rapid_parts if p['prgnr'] == prgnr]
        p_row_str = build_p_row(job_num, batch, prgnr, 1)
        ubz_lines.append(p_row_str)

        for pkt, part in enumerate(group, start=1):
            barcode = barcode_mgr.next() if barcode_mgr else f"{pkt:010d}"
            L1 = part['length_10']
            L4 = part['l4']
            # ВНИМАНИЕ: L6 вычисляется в целых мм (сверить с паспортом контроллера RAPID: мм или 0.1 мм)
            L6_val = max(0, (L1 // 10) - (RAPID_L6_SUBTRACT // 10)) if L1 else 0
            a1, a2 = part['angles']
            L11 = f"{a1 * 100:05d}"
            L12 = f"{a2 * 100:05d}"

            l_fields = [
                f"L{L1:05d}",
                "L00000",
                "L00000",
                f"L{L4:0>5}",
                f"L{RAPID_L5_DEFAULT}",
                f"L{L6_val:05d}",
                "L00000",
                "L00000",
                "L00000",
                "L00000",
                f"L{L11}",
                f"L{L12}",
                "L00000",
                "L00000",
            ]

            for opcode in sorted(part['ops_by_code'].keys()):
                l_fields.append(build_l_op(opcode, part['ops_by_code'][opcode]))

            n_row_str = build_n_row(pkt, barcode, part['cut_code'], l_fields)
            ubz_lines.append(n_row_str)

            debug_parts.append({
                'ktn_num': part['part_num'],
                'zaknum': part['zaknum'],
                'code_detal': part['code_detal'],
                'profile_code': part['profile_code'],
                'raw_art': part['raw_art'],
                'profile_type': part['profile_type'],
                'location': part['location'],
                'length_mm': part['length_mm'],
                'angles': part['angles'],
                'cut_code': part['cut_code'],
                'works': [
                    {
                        'code': sc,
                        'name': WORK_NAMES.get(sc, '?'),
                        'tail': inf['tail'],
                        'rapid_opcodes': inf['rapid'],
                        'positions_mm': sorted(inf['positions']),
                        'code_label': f"W{sc}"
                    }
                    for sc, inf in part['works_debug'].items()
                ],
                'sob_block': [p_row_str, n_row_str],
                'ksn_stab': part['ksn_stab'],
                'ksn_length_mm': part['ksn_length_mm'],
                'ksn_profile_code': part['ksn_profile_code'],
                'rapid_extras': {
                    'prgnr': prgnr,
                    'barcode': barcode,
                    'cut_code': part['cut_code'],
                    'steel': L4,
                },
            })

    if barcode_mgr and save_barcode:
        barcode_mgr.save()

    ubz_text = "\r\n".join(ubz_lines) + "\r\n"
    log(f"RAPID: сформировано программ P={batch}, заготовок N={len(rapid_parts)}")
    return ubz_text, "", debug_parts