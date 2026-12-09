# -*- coding: utf-8 -*-
"""
Модуль 9: jpg_extractor.py (Версия 2.7)
Безопасное потоковое извлечение эскизов JPG из base4.dbt:
  - Чтение base4.dbt по смещению блока через seek() без загрузки всего файла в ОЗУ.
  - Поиск старта JPEG (FF D8 FF) строго внутри своего 512-байтового блока
    (исключает подмену эскизом из следующего блока).
  - Полноценный парсер сегментов JPEG (обходит встроенные EXIF-миниатюры
    и не обрезает файл на первом попавшемся FF D9).
"""

import os
import logging
from dbfread import DBF

# --- НАСТРОЙКА ПУТЕЙ ---
SOURCE_DIR = r"\\sp-roshan-03\Ccalc6.80\Data"
OUTPUT_DIR = r"\\Synas\work\ПВХ\JPG"

dbf_file = os.path.join(SOURCE_DIR, "base4.dbf")
dbt_file = os.path.join(SOURCE_DIR, "base4.dbt")

DBT_BLOCK_SIZE = 512
MAX_JPG_SIZE = 20 * 1024 * 1024  # 20 МБ — защита от битых потоков
CHUNK_SIZE = 65536
# -----------------------

log = logging.getLogger('sync')


def sanitize_filename(name):
    """Очистка имени файла от запрещенных символов ОС."""
    for ch in '<>:"/\\|?*':
        name = name.replace(ch, '_')
    return ' '.join(name.split())


def decode_dbf_value(val):
    """Принудительное декодирование значения в кодировку DOS (cp866)."""
    if not val:
        return ""
    if isinstance(val, bytes):
        return val.replace(b'\x00', b'').decode('cp866', errors='ignore').strip()
    return str(val).replace('\x00', '').strip()


def _extract_jpeg_stream(f, start_pos, file_size, max_size=MAX_JPG_SIZE):
    """
    Читает валидный JPEG начиная с start_pos, корректно перепрыгивая через
    сегменты APPn/EXIF/DQT/DHT/COM по их длине и проходя сжатые данные SOS
    с учётом байт-стаффинга FF 00 и маркеров перезапуска RST0..RST7.
    Возвращает bytes готового JPEG или None, если структура повреждена.
    """
    limit = min(max_size, file_size - start_pos)
    if limit < 4:
        return None

    f.seek(start_pos)
    buf = bytearray()

    def ensure(need_len):
        while len(buf) < need_len and len(buf) < limit:
            to_read = min(CHUNK_SIZE, limit - len(buf))
            chunk = f.read(to_read)
            if not chunk:
                break
            buf.extend(chunk)
        return len(buf) >= need_len

    # Проверяем маркер начала изображения SOI (FF D8)
    if not ensure(2) or buf[0] != 0xFF or buf[1] != 0xD8:
        return None

    pos = 2
    while pos < limit:
        if not ensure(pos + 2):
            return None
        if buf[pos] != 0xFF:
            return None

        # Пропускаем возможные заполняющие байты 0xFF
        while buf[pos] == 0xFF:
            pos += 1
            if not ensure(pos + 1):
                return None

        marker = buf[pos]
        pos += 1

        # EOI (FF D9) — настоящий конец изображения
        if marker == 0xD9:
            return bytes(buf[:pos])

        if marker == 0x00:
            return None

        # Маркеры без поля длины (TEM, RST0..RST7, SOI)
        if marker == 0x01 or (0xD0 <= marker <= 0xD8):
            continue

        # Маркер с 2-байтной длиной сегмента (big-endian, включает сами 2 байта длины)
        if not ensure(pos + 2):
            return None
        seg_len = (buf[pos] << 8) | buf[pos + 1]
        if seg_len < 2:
            return None
        pos += seg_len
        if pos > limit or not ensure(pos):
            return None

        # После заголовка SOS (0xDA) идут энтропийно-сжатые данные скана
        if marker == 0xDA:
            while True:
                ff_idx = buf.find(b'\xff', pos)
                while ff_idx == -1:
                    if len(buf) >= limit:
                        return None
                    prev_len = len(buf)
                    if not ensure(prev_len + 1):
                        return None
                    ff_idx = buf.find(b'\xff', prev_len)

                scan_pos = ff_idx
                while True:
                    if not ensure(scan_pos + 2):
                        return None
                    nxt = buf[scan_pos + 1]
                    if nxt == 0xFF:
                        scan_pos += 1
                        continue
                    break

                # FF 00 (байт-стаффинг) и FF D0..D7 (маркеры перезапуска) — часть данных скана
                if nxt == 0x00 or (0xD0 <= nxt <= 0xD7):
                    pos = scan_pos + 2
                    continue

                # Найден реальный маркер после скана (EOI или следующий сегмент прогрессивного JPEG)
                pos = scan_pos
                break

    return None


def extract_jpgs():
    """Основная функция извлечения JPG, транслирующая ход работы в логгер."""
    log.info('=' * 60)
    log.info('▶ ВЫГРУЗКА ИЗОБРАЖЕНИЙ (JPG) ИЗ BASE4.DBT')

    if not os.path.exists(dbf_file) or not os.path.exists(dbt_file):
        log.error(f"❌ Ошибка: файлы не найдены в {SOURCE_DIR}")
        return

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    log.info("   Чтение базы данных DBF (cp866)...")

    try:
        table = DBF(
            dbf_file,
            encoding='cp866',
            raw=True,
            load=True,
            ignore_missing_memofile=True
        )
    except Exception as e:
        log.error(f"❌ Ошибка чтения DBF: {e}")
        return

    picture_field = next((f.name for f in table.fields if 'PICT' in f.name.upper()), None)
    if not picture_field:
        log.error("❌ Поле PICTURE не найдено!")
        return

    zaknum_field = next((f.name for f in table.fields if f.name.upper() == 'ZAKNUM'), None)
    konid_field = next((f.name for f in table.fields if f.name.upper() == 'KONID'), None)

    records_data = []
    seen_records = set()

    for record in table.records:
        raw_pict = record.get(picture_field)
        if not raw_pict:
            continue

        try:
            if isinstance(raw_pict, bytes):
                s = raw_pict.replace(b'\x00', b'').decode('ascii', errors='ignore').strip()
            else:
                s = str(raw_pict).replace('\x00', '').strip()
            if not s.isdigit():
                continue
            block_num = int(s)
        except Exception:
            continue

        if block_num <= 0:
            continue

        parts = []
        if zaknum_field:
            s_val = decode_dbf_value(record.get(zaknum_field))
            if s_val:
                parts.append(s_val)

        if konid_field:
            s_val = decode_dbf_value(record.get(konid_field))
            if s_val:
                parts.append(f"({s_val})")

        base_name = " ".join(parts) if parts else f"image_{block_num}"
        base_name = sanitize_filename(base_name) or f"image_{block_num}"

        rec_key = (block_num, base_name)
        if rec_key not in seen_records:
            seen_records.add(rec_key)
            records_data.append(rec_key)

    if not records_data:
        log.info("   Нет валидных записей с изображениями.")
        return

    log.info(f"   Найдено записей с графикой: {len(records_data)}")

    try:
        dbt_size = os.path.getsize(dbt_file)
    except Exception as e:
        log.error(f"❌ Не удалось получить размер DBT: {e}")
        return

    log.info(f"   Размер DBT: {dbt_size:,} байт (потоковое чтение по блокам)")

    saved = 0
    skipped = 0
    start_marker = b'\xff\xd8\xff'

    try:
        with open(dbt_file, 'rb') as f_dbt:
            for block_num, base_name in records_data:
                offset = block_num * DBT_BLOCK_SIZE
                if offset >= dbt_size:
                    log.warning(
                        f"   [-] Пропуск '{base_name}': смещение блока {block_num} "
                        f"({offset:,}) превышает размер DBT ({dbt_size:,})"
                    )
                    skipped += 1
                    continue

                # Ищем старт JPEG строго в пределах заголовка/первого блока этой записи
                f_dbt.seek(offset)
                block_head = f_dbt.read(DBT_BLOCK_SIZE)
                rel_start = block_head.find(start_marker)

                if rel_start == -1:
                    log.warning(
                        f"   [-] JPG маркер не найден в блоке {block_num} для '{base_name}' — пропуск"
                    )
                    skipped += 1
                    continue

                jpg_start_abs = offset + rel_start
                jpeg_data = _extract_jpeg_stream(f_dbt, jpg_start_abs, dbt_size)

                if not jpeg_data:
                    log.warning(
                        f"   [-] Повреждённый или незавершённый JPG для '{base_name}' (блок {block_num})"
                    )
                    skipped += 1
                    continue

                fname = f"{base_name}.jpg"
                fpath = os.path.join(OUTPUT_DIR, fname)

                try:
                    with open(fpath, 'wb') as out_f:
                        out_f.write(jpeg_data)
                    saved += 1
                    log.info(f"   [+] Сохранён {fname} ({len(jpeg_data):,} байт)")
                except Exception as write_err:
                    skipped += 1
                    log.error(f"   ❌ Не удалось сохранить {fname}: {write_err}")
    except Exception as e:
        log.error(f"❌ Ошибка чтения DBT: {e}")
        return

    log.info(
        f"✅ Готово. Извлечено JPG: {saved}, пропущено/ошибок: {skipped} -> {OUTPUT_DIR}"
    )