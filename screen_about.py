# -*- coding: utf-8 -*-
"""
Модуль 10: screen_about.py (Версия 8.1 — Рабочая сборка)
Экран «О программе».
Отображает текущую версию ERP, описание логики по блокам (модулям)
и историю изменений (Changelog).
  - Умная синхронизация системных записей APP_LOGS через столбец `sync_key`
    с буферизованным курсором (без перезаписи ручных записей).
  - Автоматическая очистка устаревших системных `DOC`-записей из `CCALC.LOG`
    (например, удалённого модуля `jpg_extractor.py`).
  - Разделённый вид Changelog: однострочная таблица (без наложения строк)
    + нижняя панель полного многострочного описания выбранной записи.
  - Ручное добавление, редактирование и удаление записей с поддержкой буфера обмена
    и валидацией формата даты.
"""

import re
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import date, datetime
from config_db import connect_db, SRC_DB

CURRENT_VERSION = "8.1"

# ==============================================================================
# ЦЕНТРАЛЬНЫЙ РЕЕСТР ДОКУМЕНТАЦИИ И ИСТОРИИ ИЗМЕНЕНИЙ
# Системные записи синхронизируются с MySQL по `sync_key` и не мешают ручным записям
# ==============================================================================
APP_LOGS = [
    # --- АРХИТЕКТУРА И ЛОГИКА (DOC) ---
    ("2026-12-13", "Архитектура", "Модуль 1: config_db.py", "Настройки подключения к MySQL/MariaDB с переключением профилей Офис / Ноутбук (local_settings.json), константы раскроя, парсинг дат и углов, подсказки ToolTip и генерация 6 квадратиков статуса.", "DOC"),
    ("2026-11-19", "Архитектура", "Модуль 2: cutting_engine.py", "Математика раскроя. 3 алгоритма укладки: FFD, BFD и оптимизированный Точный (минимум неликвида, DFS). Подготовка W0301/1901 из геометрии.", "DOC"),
    ("2026-12-12", "Архитектура", "Модуль 3: screen_raskroy.py", "Визуальный интерфейс «Раскрой» (v5.9). Быстрая загрузка данных в одном соединении MySQL, сводная таблица хлыстов, параметры профиля (PROFILE_PARAMS), автопривязка номера раскроя к номеру сводной (RASKROI_NUM = сводная), сохранение под GET_LOCK и уведомление других ПК через sync_bus.", "DOC"),
    ("2026-12-14", "Архитектура", "Модуль 4: main_erp.py", "Главное окно программы (v8.1). Подключены разделы «Учет» и «ЗП» (после «ЦЕХ»). Авторизация, роутер вкладок с правами доступа, меню «⚙ Настройки ▾» (среда, ограничения по датам, точность вывода чисел в erp_settings.json, смена/редактор пользователей). Информационный экран «Заказы» (без дублирующих столбцов «№ Раскроя»): точный клик по 1-му квадрату, каскадные фильтры по шапке (включая фильтр по 6 статусам), точный подсчёт «Издел» по BASE7 как в ЗП, выровненная итоговая строка, всплывающее окно «Добавление данных», многопользовательский опрос ERP_SYNC_STATE (12 сек) и диалог конфликтов редактирования в стиле MS Access.", "DOC"),
    ("2026-11-19", "Архитектура", "Модуль 5: cnc_engine.py", "Движок ЧПУ. Расчет технологических отступов, водоотливов и генерация файлов выгрузки (.sob, .soe, .ubz). Управляемая синхронизация шаблонов (load_db/save_db).", "DOC"),
    ("2026-11-19", "Архитектура", "Модуль 6: screen_cnc.py", "Визуальный интерфейс «ЧПУ». Предпросмотр машинного кода, отрисовка дорожек операций на графической схеме, безопасный учёт штрих-кодов RAPID.", "DOC"),
    ("2026-12-12", "Архитектура", "Модуль 7: screen_migration.py", "Интерфейс «Добавление данных» (v6.0). Компактное всплывающее окно MigrationDialog поверх экрана «Заказы» для синхронизации Access и DBF в фоновом потоке с живым логом, защитой от закрытия во время работы и автообновлением списка заказов (выгрузка растровых JPG удалена).", "DOC"),
    ("2026-12-12", "Архитектура", "Модуль 8: migration_engine.py", "Парсер MS Access (2010.mdb, УЧЕТ.mdb — полный отказ от СПИСАНИЕ 2007.mdb) и бинарных DBF (v3.1). Обновление LIST11 напрямую из 2010.mdb [Лист1] под GET_LOCK с проверкой свежести, перенос новых заказов из BASE1 в LIST1 с заявка = 999, сохранение флага NOM.PACET при обновлении УЧЕТ.mdb, синхронизация workshop.CCALC по ZAKNUM (индекс idx_ccalc_zaknum) и уведомления sync_bus.", "DOC"),
    ("2026-12-14", "Архитектура", "Модуль 10: screen_about.py", "Окно «О программе» (v8.1). Документация всех активных модулей ERP и история версий из CCALC.LOG с автоочисткой устаревших системных DOC-записей, многострочным просмотром, ручным вводом и синхронизацией по sync_key.", "DOC"),
    ("2026-11-26", "Архитектура", "Модуль 11: screen_workshop.py", "Экран «ЦЕХ». Анализ WORKER_TIME и DETAL_TIME, укрупнённые заголовки вкладок, кнопка «Обновить из ACCESS». Вкладка «Заказы»: отображение всех заказов из LIST1, имеющих изделия (включая без фиксаций на рабочих местах), столбцы «Дата отгрузки» и «МАШИНА» (Отливы) из CCALC.LIST11, фильтрация двойным кликом и просмотр плитки эскизов конструкций по ПКМ.", "DOC"),
    ("2026-12-11", "Архитектура", "Модуль 12: nakl_raskroy.py", "Движок термоэтикеток 100×35 мм (NAKL6.2-ERP) на MySQL. Чистая векторная генерация эскизов из BASE7/BASE8/BASE3/BASE6, резервная загрузка из CCALC.BASE7/BASE4/BASE8, попарная сортировка В-Н-Л-П в режиме «по группам», вывод даты отгрузки и номера машины из CCALC.LIST11 в правом нижнем углу поверх эскиза, прямая GDI-печать со сдвигами X/Y, редактор label_layout.json.", "DOC"),
    ("2026-11-25", "Архитектура", "Модуль 13: screen_shop_tasks.py", "Экран раздела «Задания в цех». Левый реестр 4 печатных форм: «1 — Этикетки раскрой» (термопринтер), «2 — Дистанция (Список)», «3 — Наклейки на СП (12/А4)», «4 — Раскрой стекла (А4)» с кнопкой выгрузки ЧПУ «📤 На стол ЧПУ», раздельной памятью принтеров (термо/A4) и сортировкой по заказу/Арфе.", "DOC"),
    ("2026-12-12", "Архитектура", "Модуль 14: construction_preview.py", "Векторный рендерер конструкций ПВХ (v2.3) из BASE7/BASE8/BASE4/BASE3/BASE6/BASE10: всплывающая плитка квадратных эскизов заказа с адресом объекта и цветной заливкой рамы/створки/импоста по цвету профиля, крупный чертёж со штапиками, масштабируемыми ручками/замком и размерами импостов/штульпов; для заказов без оконных эскизов — автоанализ и таблицы москитных сеток (BASE10 с размерами пиления), подоконников/отливов/доборок/штапиков (BASE7), стеклопакетов (BASE6) и комплектующих (BASE3).", "DOC"),
    ("2026-11-25", "Архитектура", "Модуль 15: glass_db.py", "Слой БД для раскроя стекла и сэндвича: справочники CCALC.GLASS_MATERIALS (13 материалов, включая 4z зеркало, S24, S32, split_by_color) и CCALC.GLASS_FORMULAS, привязка 1-к-1 к CCALC.RASKROI, распределение по 2 арфам × 60 мест, таблицы выгрузки GLASS_RASKROI_JOBS/SHEETS/ITEMS/SPACERS под GET_LOCK.", "DOC"),
    ("2026-11-25", "Архитектура", "Модуль 16: glass_engine.py", "Движок 2D гильотинного раскроя стекла и сэндвича (авторезка + ручная ломка): 8 алгоритмов оптимизации (X-Y-Z траверсы, рюкзак по полосам, гильотинное дерево Best-Fit, GRASP мультистарт, DP полки, глобальный Best-Fit, чистый 2-стадийный X-Y, LNS перепаковка), торцевание, min_waste, вращение и расчёт чистых/общих отходов.", "DOC"),
    ("2026-11-25", "Архитектура", "Модуль 17: screen_raskroy_glass.py", "Экран раздела «Раскрой стекла». Привязка к раскрою профиля (RASKROI), строка ИТОГО с кол-вом СП и м², адреса 2 арф × 60 мест, кнопка «💾 Сохранить раскрой» с фиксацией способов, визуальный редактор формул, редактор параметров, живая таблица сравнения 8 способов и карты на Canvas.", "DOC"),
    ("2026-11-25", "Архитектура", "Модуль 18: glass_print_forms.py", "Векторные печатные формы A4 для ч/б лазерного принтера (1-битный монохром GDI без серой подложки): Дистанция (книжная A4, SHPROSS->Ш, L/H Bold, Арфа), Наклейки на СП (1 столбец × 12/А4, высота 23.5 мм, Заказ и L/H +30%, К) и Карты раскроя стекла (адаптивный текст на всех стеклах, (С) для среднего, штриховка отходов).", "DOC"),
    ("2026-11-25", "Архитектура", "Модуль 19: glass_cnc_export.py", "Модуль выгрузки карт раскроя на стол ЧПУ в формате Optima / Bottero HEX ([P1H...R7D50R57D0X...Y...Z...W...Q...]): реконструкция 5-уровневого гильотинного дерева, объединение повторов (H2-4), обратная верификация деталей перед записью и диалог предпросмотра.", "DOC"),
    ("2026-12-14", "Архитектура", "Модуль 20: auth_users.py", "Система авторизации и разграничения прав пользователей (v7.0, таблица CCALC.ERP_USERS, 7 стартовых ролей с актуальными разделами включая «Учет» и «ЗП», автомиграция прав существующих пользователей при обновлении, SHA-256 хеширование с солью, окно входа LoginDialog, редактор пользователей UsersAdminDialog только для Администратора и универсальный режим «Только просмотр»).", "DOC"),
    ("2026-12-13", "Архитектура", "Модуль 21: svod_engine.py", "Движок модуля «Сводная» (v1.2): таблица CCALC.SVOD, столбец NOM.PACET, очередь 999 с защитой от перехвата заказов (GET_LOCK + SvodConflictError), суммирование материалов из BASE3 по ключу MATART (SUM(KOLVO)) с делением по NOM.е_и на Длинномер (м/п., м.кв.) и Штучку, 6 цеховых/складских ведомостей (Длинномер, Штучка, Пакетики, М/С из BASE10 с вычетами 64/50 мм, Дверные петли по правилу ЗП, Штапик), ч/б PDF A4 и экспорт в Excel.", "DOC"),
    ("2026-12-13", "Архитектура", "Модуль 22: screen_svodnaya.py", "Экран раздела «Сводная» (v1.2). Единая таблица заказов SvodOrdersTable (19 колонок как в «Заказы», сортировки ЛКМ, каскадные фильтры ПКМ, закреплённая строка итогов) на вкладках «Очередь (999)» и «Состав сводной», 6 вкладок ведомостей с печатью A4/PDF/Excel, редактор пакетиков NOM.PACET (без лимита строк, фильтр MATNAME на «*») и переход в Раскрой с автоподстановкой номера сводной.", "DOC"),
    ("2026-12-12", "Архитектура", "Модуль 23: sync_bus.py", "Шина многопользовательской синхронизации и блокировок через MySQL (CCALC.ERP_SYNC_STATE): учёт ревизий и авторов изменений по областям ORDERS/SVOD/RASKROI/LIST11/NOM, идентификация рабочей станции CLIENT_ID, серверная проверка свежести (is_area_fresh по NOW()) и обёртки GET_LOCK/RELEASE_LOCK.", "DOC"),
    ("2026-12-14", "Архитектура", "Модуль 24: zp_engine.py", "Движок расчёта заработной платы (v1.6): таблицы CCALC.ZP и CCALC.ZP_RULES, подсчёт изделий/рам/створок/импостов/армирования/фурнитуры/стеклопакетов, разделение оконных и дверных М/С (BASE10), переделки и нестандарт ПВХ/СП в штуках (BASE3.KOLVO), выгрузка в Excel с разбивкой «# белый» / «Цветной».", "DOC"),
    ("2026-12-14", "Архитектура", "Модуль 25: screen_zp.py", "Экран расчёта ЗП (v1.6): интегрирован в верхнее меню ERP после раздела «ЦЕХ». Расчёт показателей по периоду (LIST11) или списку заказов из Excel с отчётом расхождений, присвоение номера расчёта «ЗП №», редактор правил CCALC.ZP_RULES, ручная правка переделок/нестандарта (с блокировкой в режиме только просмотра) и закреплённая строка итогов.", "DOC"),
    ("2026-12-13", "Архитектура", "Модуль 26: uchet_engine.py", "Движок складского учёта материалов (v1.0): таблицы ACC_WAREHOUSES, ACC_LOCATIONS (ячейки/ТСД), ACC_COUNTERPARTIES, ACC_DOCS, ACC_DOC_ITEMS, ACC_INVENTORY_CUTOFF (точка инвентаризации), ACC_REMNANTS (склад деловых обрезков длинномера), ACC_DOC_FILES (архив сканов накладных + SHA-256), SUPPLIER_NOM_MAP (словарь 1С/поставщиков), ACC_TSD_TASKS. Миграция истории за 2026 год из УЧЕТ.mdb/Excel, оборотная ведомость остатков, отчёт «Что и когда», проверка наличия и списание Сводной в цех (9-№ / 0).", "DOC"),
    ("2026-12-13", "Архитектура", "Модуль 27: screen_uchet.py", "Экран раздела «Учет» (v1.0): вкладки «Накладные» (журнал + состав + прикрепление сканов/PDF + списание Сводной), «Остатки» (оборотная ведомость с подсчётом сумм и подсветкой дефицита), «Что и когда» (хронология движений по артикулу), «Склад обрезков» (штрих-коды REM-XXXXXX) и «Ячейки / ТСД / 1С» (адресное хранение и импорт/экспорт Excel для 1С).", "DOC"),

    # --- ИСТОРИЯ ИЗМЕНЕНИЙ (CHANGELOG) ---
    ("2026-11-09", "2.4", "migration_engine", "Реализовано быстрое бинарное чтение DBF. Мягкое обновление LIST1 через ON DUPLICATE KEY UPDATE.", "CHANGELOG"),
    ("2026-11-17", "5.0", "screen_raskroy", "Полный переход интерфейса на MySQL. Реализована таблица управления профилями PROFILE_PARAMS.", "CHANGELOG"),
    ("2026-11-18", "5.1", "main_erp", "Подключена вкладка 'Добавление данных', добавлен виджет логгера для синхронизации.", "CHANGELOG"),
    ("2026-11-18", "5.2", "jpg_extractor", "Модуль распаковки base4.dbt. Изображения извлекаются по маркерам байтов (ZAKNUM и KONID).", "CHANGELOG"),
    ("2026-11-18", "5.3", "main_erp", "Номера раскроя, статусы и заявка читаются и пишутся исключительно в LIST1. LIST11 перезаписывается.", "CHANGELOG"),
    ("2026-11-18", "5.4", "screen_raskroy", "Кодировка DBF cp866. Фильтр 'Производитель != ав/алюминий'. Авто-параллельный рез для белого. Масштаб хлыста -30%.", "CHANGELOG"),
    ("2026-11-18", "5.5", "main_erp / config_db", "Добавлен 6-й кликабельный квадратик статуса «Проверен» (чтение/запись в LIST1.списан). Обновлена легенда статусов (1..6).", "CHANGELOG"),
    ("2026-11-18", "5.5", "screen_about", "Добавлен раздел «О программе» (таблица LOG), ручной ввод изменений и вставка из буфера обмена.", "CHANGELOG"),
    ("2026-11-19", "5.6", "screen_about", "Исправлена перезапись нескольких ручных записей (переход на sync_key). Добавлена панель полного многострочного описания без наложения строк.", "CHANGELOG"),
    ("2026-11-19", "5.7", "screen_raskroy / cnc_engine / cutting_engine", "Оптимизация скорости открытия раздела «Раскрой»: убрана лавина переподключений к MySQL при чтении PROFILE_PARAMS (флаги load_db/save_db), коррелированный подзапрос к BASE4 заменен на выборку по индексированному ZAKNUM в одном соединении, кэшированы DDL-проверки, ускорен перебор DFS в алгоритме минимума неликвида.", "CHANGELOG"),
    ("2026-11-19", "5.7", "screen_workshop / main_erp", "Добавлен модуль «ЦЕХ» (размещен после «ЧПУ»): на вкладке «Заказы» добавлены столбцы «Дата отгрузки» (из LIST11.`Дата отгрузки`) и «МАШИНА» (из LIST11.`Отливы`), реализована фильтрация двойным кликом по «Заказ», «Дата отгрузки» и «МАШИНА».", "CHANGELOG"),
    ("2026-11-19", "5.8", "Все модули (аудит)", "Исправлены критичные ошибки: убраны двойные CRLF и сгорание штрих-кодов RAPID при превью ЧПУ, устранена коллизия ключей BASE7, добавлены защита LIST1 и независимая дельта DBF при миграции, потоковый парсер JPEG для base4.dbt, корректный пересчёт сохранённого раскроя с GET_LOCK, перевод screen_workshop на mysql.connector (autocommit), закрытие соединений MySQL в try/finally и потокобезопасный логгер.", "CHANGELOG"),
    ("2026-11-20", "5.9", "Задания в цех / nakl_raskroy / construction_preview", "Интегрирован раздел «Задания в цех» (screen_shop_tasks.py) с левым реестром печатных форм, панелью навигации/печати/PDF и областью предпросмотра. Модуль NAKL4.10 переработан в nakl_raskroy.py на MySQL. Добавлен модуль construction_preview.py — векторная отрисовка конструкций из BASE7/BASE8/BASE4/BASE3.", "CHANGELOG"),
    ("2026-11-20", "6.0", "nakl_raskroy / screen_shop_tasks [РАБОЧАЯ]", "Полностью удалено использование растровых JPG-эскизов и всех их настроек из отрисовки этикеток. Реализована прямая векторная отрисовка эскизов в PDF из CCALC.BASE7/BASE8/BASE3/BASE6 (подсветка текущей детали, сплошные линии открывания, ручки, петли, заполнение СП/сэндвич) и прямая GDI-печать на HPRT LPG4 с калибровкой сдвига по X/Y.", "CHANGELOG"),
    ("2026-11-20", "6.1", "construction_preview / main_erp [РАБОЧАЯ]", "Зафиксирована рабочая сборка v6.1:\n• В окне «Выбор» (main_erp.py) добавлен просмотр всех конструкций заказа по ПКМ на строке заказа (OrderConstructionsPopup): горизонтальная плитка квадратных эскизов 228×228 с переносом в несколько рядов, прокруткой и открытием крупного чертежа по двойному клику.\n• На больших чертежах (construction_preview.py v1.9) добавлены размеры до осевых линий рамных импостов и штульпов от нижнего левого угла каждого изделия (RAMAID), створочных импостов — от наружного края створки, а для составных конструкций — размеры до начала следующей рамы по X и Y с упаковкой по ярусам (без прорисовки осевых линий).\n• Улучшена графика петель: оконные петли в крайних углах створки, удвоенная высота и 1-px просвет по центру; на мини-эскизах ширина вертикальных оконных петель уменьшена в 1.5 раза.\n• На больших чертежах для СП и сэндвича выводится 3 строки из BASE6 (полное название пакета, цвет, габариты L × H).\n• Убрано отдельное подкрашивание импостов; на больших чертежах профили заливаются бледным цветом по BASE7.MATCOLOR / BASE4.COLOR (белый чистый #ffffff, золотой дуб — пастельно-коричневый с желтизной #e3c18a), не-белые сэндвич-панели окрашиваются в цвет профиля.", "CHANGELOG"),
    ("2026-11-22", "6.2", "glass_db / glass_engine / screen_raskroy_glass / main_erp", "Интегрирован раздел «Раскрой стекла» (расположен в верхнем меню после «Раскроя»):\n• Источник данных — CCALC.BASE6 по заказам, участвующим в раскрое профиля (CCALC.RASKROI), с автоподстановкой номера раскроя с экрана «Выбор».\n• Созданы справочники CCALC.GLASS_MATERIALS (13 материалов: 4, 4i, 4S, 4m, 4k, 4t, 4z зеркало, 6, 6i, 6S, 6t, белый сэндвич S24 и S32, редактируемый формат листа 3210×2250 мм) и CCALC.GLASS_FORMULAS (импорт «формулы SP.xlsx» с исправлением опечаток + модальное окно разбивки новых формул SPNAME).\n• Реализованы правила производства: математическое округление размеров L/H до целого, авто-исключение формул на '-z-' и с 'факт', раздельный раскрой мультифункциональных стекол (4S, 6S) по цветам из BASE6.COLORNAME, пропуск небелого сэндвича, свободное вращение деталей.\n• Внедрены 8 способов 2D гильотинного раскроя под авторезку и ручную ломку (X-Y-Z траверсы, рюкзак по полосам, гильотинное дерево Best-Fit, GRASP мультистарт, DP полки, глобальный Best-Fit, чистый 2-стадийный X-Y, LNS перепаковка).\n• Добавлены живая таблица сравнения способов в процессе раскроя с выводом чистых отходов (без деловых остатков) и общих отходов (с деловыми остатками), переключение карты кликом по способу и печать HTML-отчета.", "CHANGELOG"),
    ("2026-11-25", "6.8", "Стекло / Печать A4 / ЧПУ стекла / ЦЕХ / Роли [РАБОЧАЯ]", "Зафиксирована рабочая сборка v6.8:\n• Раскрой стекла (glass_db.py, screen_raskroy_glass.py): добавлена адресация хранения на 2 арфах × 60 мест (А1-01..А2-60), вывод кол-ва СП и их квадратуры (м²) в строку ИТОГО, кнопка «💾 Сохранить раскрой» с фиксацией способов в CCALC.RASKROI и выгрузкой таблиц GLASS_RASKROI_JOBS/SHEETS/ITEMS/SPACERS, а также полноценный табличный редактор формул «Редактирование формул».\n• Задания в цех (screen_shop_tasks.py, glass_print_forms.py): добавлены 3 печатные формы A4 в чистом 1-битном монохроме (без серой подложки на ч/б лазерном принтере) с раздельной памятью термопринтера и A4-принтера:\n  — «2 — Дистанция (Список)» (книжная A4, все СП без ограничений, без сэндвича, солар->S, энерго->i, BASE6.SHPROSS->Ш, L/H 9.5pt Bold, столбец Арфа, сортировка по заказу/Арфе);\n  — «3 — Наклейки на СП (12/А4)» (1 столбец × 12 шт/А4, высота этикетки 23.5 мм на торец СП, Конструкции->К, Заказ и L/H крупнее на 30%, сортировка по заказу/Арфе);\n  — «4 — Раскрой стекла (А4)» (книжная A4 с чертежом, штриховкой отходов, адаптивным текстом на всех стеклах, пометкой (С) для среднего стекла и перечнем заготовок внизу).\n• Выгрузка на стол ЧПУ стекла (glass_cnc_export.py): реализована генерация и обратная верификация файлов в формате Optima / Bottero HEX ([P1H...R7D50R57D0X...Y...Z...W...Q...], объединение повторов H2-4), кнопка «📤 На стол ЧПУ» размещена в «Задания в цех → Раскрой стекла».\n• Надежный поиск арф: корректная подстановка номеров арф для обычных СП в раскроях, содержащих -z- и факт (с ROUND_HALF_UP и допуском ±1 мм).\n• ЦЕХ (screen_workshop.py): добавлен просмотр плитки эскизов конструкций заказа по ПКМ на вкладке «Заказы» (OrderConstructionsPopup).\n• Права пользователей (auth_users.py, main_erp.py): добавлена авторизация при входе (CCALC.ERP_USERS, 7 ролей из «роли.xlsx» с пустыми стартовыми паролями, SHA-256 с солью), редактор пользователей (только для Администратора), скрытие недоступных разделов, смена пользователя и режим «Только просмотр».", "CHANGELOG"),
    ("2026-11-26", "7.1", "Выбор / ЦЕХ / Эскизы / Миграция [РАБОЧАЯ]", "Зафиксирована рабочая сборка v7.1:\n• Векторные чертежи (construction_preview.py v2.1): штапики (PROFILTYPE=5), масштабируемые оконные/дверные ручки (~120 мм) и замок, отключение размеров шпросов, адрес объекта в плитке эскизов.\n• Экран «Выбор» (main_erp.py v7.1): столбцы «Констр», «Издел», «Вес», «1К», «2К», «ШП», «Пл. пак.», закреплённая строка «СУММА», кнопка «📥 Обновить из ACCESS».\n• Миграция (migration_engine.py v2.8): общий каталог Access \\\\sp-roshan-03\\ROLL\\ROLL и принудительное обновление «Дата отгрузки» / «Заявка».\n• Экран «ЦЕХ» (screen_workshop.py): вывод всех заказов с изделиями, укрупнённые вкладки и кнопка обновления из Access.", "CHANGELOG"),
    ("2026-12-11", "7.2", "Миграция / Этикетки / Эскизы [РАБОЧАЯ]", "Зафиксирована рабочая сборка v7.2:\n• Из проекта полностью удалён модуль выгрузки растровых эскизов jpg_extractor.py.\n• Миграция (migration_engine.py v2.10): проверка новизны заказов для workshop.CCALC переведена с DETAL (BARCODE) на ZAKNUM с добавлением индекса idx_ccalc_zaknum — исправлен пропуск переименованных заказов с «-».\n• Этикетки (nakl_raskroy.py v6.2 / NAKL6.2-ERP): резервная загрузка из CCALC.BASE7/BASE4/BASE8, попарная сортировка В→Н→Л→П по экземплярам в режиме «по группам», вывод даты отгрузки и номера машины из CCALC.LIST11 поверх эскиза.\n• Предпросмотр конструкций (construction_preview.py v2.2): заливка рамы, створки и импоста на мини-эскизах в цвет профиля, как на больших чертежах.", "CHANGELOG"),
    ("2026-12-12", "7.4", "Сводная / Миграция / Раскрой", "Создан и подключён модуль «Сводная» (svod_engine.py, screen_svodnaya.py):\n• Полный отказ от СПИСАНИЕ 2007.mdb: LIST11 обновляется напрямую из 2010.mdb [Лист1] (вручную и фоном каждые 20 мин), новые заказы из BASE1 получают в LIST1 заявку = 999.\n• В CCALC.NOM добавлен столбец PACET (да/нет) с защитой от затирания при обновлении из УЧЕТ.mdb.\n• Реализована таблица CCALC.SVOD с агрегацией BASE3.KOLVO по MATART, делением по NOM.е_и на Длинномер и Штучку, 6 цеховых/складских ведомостей с ч/б PDF A4 и выгрузкой в Excel.\n• В screen_raskroy.py (v5.8) номер раскроя автоматически привязан к номеру сводной (RASKROI_NUM = сводная).", "CHANGELOG"),
    ("2026-12-12", "7.6", "Заказы / Настройки / Миграция", "Переработан интерфейс главного окна (main_erp.py v7.5–7.6, screen_migration.py v6.0):\n• Раздел «Выбор» переименован в «Заказы» (информационный экран с точечной коррекцией статуса и заявки), удалён дублирующий столбец «№ Раскроя», убрана лишняя строка пользователя и легенды.\n• Добавлено меню «⚙ Настройки ▾» (начальные настройки среды, ограничения по датам отгрузки/заявки, точность вывода чисел в erp_settings.json, смена пользователя и управление пользователями).\n• Раздел «Добавление данных» перенесён в кнопку на панели «Заказы» и открывается в компактном всплывающем окне MigrationDialog.\n• Исправлен точный клик по 1-му квадрату статуса и точное выравнивание итоговой строки под столбцами.", "CHANGELOG"),
    ("2026-12-12", "7.7", "Многопользовательский режим (sync_bus)", "Внедрена многопользовательская синхронизация в стиле MS Access (sync_bus.py v1.0, main_erp.py v7.7, svod_engine.py v1.1, screen_svodnaya.py v1.1, migration_engine.py v3.1, screen_raskroy.py v5.9):\n• Таблица ревизий CCALC.ERP_SYNC_STATE и фоновый опрос изменений других ПК каждые 12 секунд с автообновлением экранов «Заказы» и «Сводная» (с сохранением выделения и прокрутки).\n• Оптимистичная защита и диалог конфликта при одновременной правке «Заявки» и клике по 1-му квадрату.\n• Защита очереди 999 от перехвата заказов (SvodConflictError внутри GET_LOCK).\n• Серверная координация 20-минутного обновления LIST11 из 2010.mdb (только один ПК читает Access, остальные берут данные из MySQL).", "CHANGELOG"),
    ("2026-12-13", "7.9", "Заказы / Сводная / Эскизы [РАБОЧАЯ]", "Зафиксирована рабочая сборка v7.9:\n• Окно «Заказы» (main_erp.py v7.8–7.9): добавлен фильтр по 6 статусам в заголовке колонки «Статус» (ПКМ — быстрые пресеты Проверенные/Непроверенные и настройка по каждому квадрату); исправлен подсчёт столбца «Издел» 1-в-1 по логике движка ЗП (только рамы PROFILTYPE=1 или створки без рамы PROFILTYPE=2, без СП, отливов, доборок и М/С).\n• Окно «Сводная» (svod_engine.py v1.2, screen_svodnaya.py v1.2): вкладки «Очередь (999)» и «Состав сводной» переведены на единую таблицу SvodOrdersTable (19 колонок как в «Заказы» без Статус/Заявка/Производитель, сортировки ЛКМ, каскадные фильтры ПКМ, итоговая строка); в настройке пакетиков NOM.PACET снят лимит в 1500 строк и включён фильтр наименований, начинающихся с «*».\n• Предпросмотр конструкций (construction_preview.py v2.3): для заказов без оконных эскизов добавлен автоанализ BASE10/BASE7/BASE6/BASE3 с табличным выводом москитных сеток (с габаритами и размерами пиления), подоконников, отливов, доборок, штапиков и стеклопакетов.\n• Репозиторий Git: добавлен .gitignore под структуру ERP и актуализирована документация модулей в screen_about.py.", "CHANGELOG"),
    ("2026-12-13", "8.0", "Учет / Сводная / Главная [РАБОЧАЯ]", "Реализован базовый модуль «Учет» (Этап 1) с заложенной архитектурой WMS / ТСД / 1С / сканы / склад обрезков:\n• Созданы модули uchet_engine.py (v1.0) и screen_uchet.py (v1.0), область UCHET добавлена в sync_bus.py (v1.1).\n• В главном меню main_erp.py (v8.0) и auth_users.py (v6.9) заглушки «Наличие из 1С» и «Выгрузка в 1С» заменены на единый активный раздел «Учет» с сохранением прав всех ролей.\n• Реализован импорт истории за 2026 год (с 01.01.2026) из УЧЕТ.mdb (или Excel-выгрузок): *ПРИХОД накладные, *ПРИХОД и даты инвентар.\n• Реализованы экран ввода/редактирования накладных с прикреплением сканов (ERP_SCANS + SHA-256), оборотная ведомость «Остатки» (Начало/Приход/Расход/Остаток в кол-ве и рублях от даты инвентаризации), отчёт «Что и когда», вкладка «Склад обрезков» (ACC_REMNANTS) и вкладка «Ячейки / ТСД / 1С».\n• В screen_svodnaya.py (v1.3) подключены кнопки «📦 Проверить наличие» (загружает остатки из Учета, подсвечивает дефицит, ставит этап [3] Наличие) и «✅ Списать в цех» (проводит накладную 9-№ / 0 и ставит этап [4] Списан).", "CHANGELOG"),
    ("2026-12-14", "8.1", "ЗП / Пользователи / О программе [РАБОЧАЯ]", "Подключён модуль расчёта заработной платы и проверена таблица пользователей:\n• В главное меню main_erp.py (v8.1) после раздела «ЦЕХ» добавлен раздел «ЗП» (screen_zp.py v1.6, zp_engine.py v1.6) с автоподстановкой выделенных заказов из «Заказов» и защитой ручной правки в режиме только просмотра.\n• В auth_users.py (v7.0) раздел «ЗП» добавлен в ALL_SECTIONS и DEFAULT_USERS (доступ у ролей «Админ», «Учет», «Начальник Производства» и «Руководство» в режиме просмотра), исправлен сброс прав при создании нового пользователя («Заказы» вместо устаревшего «Выбор»), добавлена автомиграция существующей таблицы CCALC.ERP_USERS с переносом старых ключей и инициализацией права «ЗП».\n• Актуализирована документация модулей и история версий в screen_about.py (v8.1).", "CHANGELOG"),
]


class AboutFrame(ttk.Frame):
    def __init__(self, parent, on_back_to_vybor=None):
        super().__init__(parent)
        self.on_back_to_vybor = on_back_to_vybor
        self.changelog_by_id = {}
        self.last_sync_error = None

        self._build_ui()
        self._sync_and_reload()

    @staticmethod
    def _make_sync_key(entry_type, version, module_name):
        return f"SYS|{entry_type}|{version}|{module_name}"[:180]

    @staticmethod
    def _normalize_date(date_str):
        """Принимает ГГГГ-ММ-ДД, ДД.ММ.ГГГГ или ДД/ММ/ГГГГ и возвращает ГГГГ-ММ-ДД, либо None при ошибке."""
        s = str(date_str or "").strip()
        if not s:
            return None
        for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
            except ValueError:
                pass
        return None

    @staticmethod
    def _format_single_line_preview(text):
        """Превращает многострочное описание в аккуратную одну строку для ячейки Treeview."""
        raw = str(text or "").strip()
        if not raw:
            return ""
        lines = [re.sub(r"\s+", " ", ln).strip() for ln in raw.splitlines() if ln.strip()]
        if not lines:
            return ""
        if len(lines) == 1:
            return lines[0]
        return f"[{len(lines)} стр.] " + "  •  ".join(lines)

    def _sync_and_reload(self):
        self._ensure_and_sync_log_table()
        self._load_data_from_db()

    def _ensure_and_sync_log_table(self):
        """
        Создает/обновляет структуру таблицы LOG:
          - Использует буферизованный курсор (исключает Unread result found).
          - Удаляет старый составной индекс `idx_log_unique` перед обновлением данных.
          - Привязывает `sync_key` только для отсутствующих системных ключей (без конфликта с ручными записями).
          - Синхронизирует встроенные записи APP_LOGS без создания дублей.
        """
        self.last_sync_error = None
        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor(buffered=True) as cur:
                cur.execute(f"""
                    CREATE TABLE IF NOT EXISTS `{SRC_DB}`.`LOG` (
                        `id` INT AUTO_INCREMENT PRIMARY KEY,
                        `entry_date` DATE,
                        `version` VARCHAR(20),
                        `module_name` VARCHAR(100),
                        `description` TEXT,
                        `entry_type` ENUM('DOC', 'CHANGELOG') DEFAULT 'CHANGELOG',
                        `sync_key` VARCHAR(180) DEFAULT NULL
                    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
                """)

                cur.execute(f"SHOW COLUMNS FROM `{SRC_DB}`.`LOG` LIKE 'sync_key'")
                if not cur.fetchall():
                    cur.execute(
                        f"ALTER TABLE `{SRC_DB}`.`LOG` ADD COLUMN `sync_key` VARCHAR(180) DEFAULT NULL"
                    )

                cur.execute(f"SHOW INDEX FROM `{SRC_DB}`.`LOG` WHERE Key_name = 'idx_log_unique'")
                if cur.fetchall():
                    cur.execute(f"ALTER TABLE `{SRC_DB}`.`LOG` DROP INDEX `idx_log_unique`")

                cur.execute(f"SELECT `sync_key` FROM `{SRC_DB}`.`LOG` WHERE `sync_key` IS NOT NULL")
                existing_skeys = {r[0] for r in cur.fetchall()}

                for _d, v, m, _desc, etype in APP_LOGS:
                    skey = self._make_sync_key(etype, v, m)
                    if skey in existing_skeys:
                        continue
                    cur.execute(
                        f"UPDATE `{SRC_DB}`.`LOG` "
                        f"SET `sync_key` = %s "
                        f"WHERE `sync_key` IS NULL AND `entry_type` = %s AND `version` = %s AND `module_name` = %s "
                        f"ORDER BY `id` ASC LIMIT 1",
                        (skey, etype, v, m)
                    )
                    if cur.rowcount > 0:
                        existing_skeys.add(skey)

                cur.execute(f"""
                    DELETE t1 FROM `{SRC_DB}`.`LOG` t1
                    INNER JOIN `{SRC_DB}`.`LOG` t2
                    WHERE t1.id > t2.id
                      AND t1.sync_key IS NOT NULL
                      AND t1.sync_key = t2.sync_key;
                """)

                cur.execute(f"SHOW INDEX FROM `{SRC_DB}`.`LOG` WHERE Key_name = 'idx_log_sync_key'")
                if not cur.fetchall():
                    cur.execute(
                        f"ALTER TABLE `{SRC_DB}`.`LOG` ADD UNIQUE INDEX `idx_log_sync_key` (`sync_key`)"
                    )

                upsert_sql = f"""
                    INSERT INTO `{SRC_DB}`.`LOG`
                    (`entry_date`, `version`, `module_name`, `description`, `entry_type`, `sync_key`)
                    VALUES (%s, %s, %s, %s, %s, %s)
                    ON DUPLICATE KEY UPDATE
                        `entry_date` = VALUES(`entry_date`),
                        `description` = VALUES(`description`)
                """
                rows_with_keys = [
                    (d, v, m, desc, etype, self._make_sync_key(etype, v, m))
                    for d, v, m, desc, etype in APP_LOGS
                ]
                cur.executemany(upsert_sql, rows_with_keys)

                # Удаляем устаревшие системные DOC-записи (например, удалённый jpg_extractor.py),
                # не затрагивая ручные записи (sync_key IS NULL) и историю CHANGELOG
                active_doc_keys = [
                    self._make_sync_key(etype, v, m)
                    for _d, v, m, _desc, etype in APP_LOGS
                    if etype == "DOC"
                ]
                if active_doc_keys:
                    ph_doc = ", ".join(["%s"] * len(active_doc_keys))
                    cur.execute(
                        f"DELETE FROM `{SRC_DB}`.`LOG` "
                        f"WHERE `entry_type` = 'DOC' "
                        f"  AND `sync_key` LIKE 'SYS|DOC|%%' "
                        f"  AND `sync_key` NOT IN ({ph_doc})",
                        tuple(active_doc_keys),
                    )

                conn.commit()
        except Exception as e:
            self.last_sync_error = str(e)
            if conn:
                try:
                    conn.rollback()
                except Exception:
                    pass
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

    def _build_ui(self):
        top_bar = ttk.Frame(self, padding=(10, 8))
        top_bar.pack(side=tk.TOP, fill=tk.X)

        if self.on_back_to_vybor:
            ttk.Button(top_bar, text="← К Заказам", command=self.on_back_to_vybor).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(
            top_bar,
            text=f"Управление производством ERP — Версия {CURRENT_VERSION} (рабочая)",
            font=("Segoe UI", 12, "bold"),
            foreground="#1e293b"
        ).pack(side=tk.LEFT, padx=10)

        ttk.Button(top_bar, text="🔄 Обновить данные", command=self._sync_and_reload).pack(side=tk.RIGHT, padx=4)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(0, 6))

        self.tab_doc = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(self.tab_doc, text=" 📚 Логика и Архитектура (Модули) ")

        self.txt_doc = tk.Text(self.tab_doc, font=("Segoe UI", 10), wrap="word", bg="#f8fafc", padx=10, pady=10)
        sb_doc = ttk.Scrollbar(self.tab_doc, orient=tk.VERTICAL, command=self.txt_doc.yview)
        self.txt_doc.configure(yscrollcommand=sb_doc.set, state="disabled")

        self.txt_doc.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_doc.pack(side=tk.RIGHT, fill=tk.Y)

        self.txt_doc.tag_configure("header", font=("Segoe UI", 10, "bold"), foreground="#0f172a")
        self.txt_doc.tag_configure("body", font=("Segoe UI", 10), foreground="#334155")

        self.tab_changelog = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(self.tab_changelog, text=" ⏳ История изменений (Changelog) ")

        cl_top = ttk.Frame(self.tab_changelog)
        cl_top.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))

        ttk.Button(
            cl_top, text="➕ Добавить запись вручную",
            command=lambda: self._open_log_dialog(edit_row=None)
        ).pack(side=tk.LEFT)
        ttk.Button(
            cl_top, text="✏ Редактировать выбранную",
            command=self._edit_selected_log
        ).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(
            cl_top, text="🗑 Удалить выбранную",
            command=self._delete_selected_log
        ).pack(side=tk.LEFT, padx=(6, 0))

        ttk.Label(
            cl_top,
            text="💡 Нажмите на строку таблицы для просмотра полного многострочного описания внизу",
            foreground="#475569",
            font=("Segoe UI", 8, "italic")
        ).pack(side=tk.RIGHT, padx=4)

        paned = ttk.PanedWindow(self.tab_changelog, orient=tk.VERTICAL)
        paned.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        table_frame = ttk.Frame(paned)
        paned.add(table_frame, weight=3)

        cols = ("date", "version", "module", "desc")
        self.tree_log = ttk.Treeview(table_frame, columns=cols, show="headings", selectmode="browse")
        self.tree_log.heading("date", text="Дата")
        self.tree_log.heading("version", text="Версия")
        self.tree_log.heading("module", text="Затронутый модуль")
        self.tree_log.heading("desc", text="Краткое описание изменений")

        self.tree_log.column("date", width=95, minwidth=85, anchor=tk.CENTER, stretch=False)
        self.tree_log.column("version", width=75, minwidth=60, anchor=tk.CENTER, stretch=False)
        self.tree_log.column("module", width=220, minwidth=120, anchor=tk.W, stretch=False)
        self.tree_log.column("desc", width=700, minwidth=250, anchor=tk.W, stretch=True)

        sb_log_y = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree_log.yview)
        sb_log_x = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree_log.xview)
        self.tree_log.configure(yscrollcommand=sb_log_y.set, xscrollcommand=sb_log_x.set)

        sb_log_y.pack(side=tk.RIGHT, fill=tk.Y)
        sb_log_x.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.tree_log.tag_configure("even", background="#ffffff")
        self.tree_log.tag_configure("odd", background="#f8fafc")
        self.tree_log.tag_configure("manual", foreground="#1e3a8a")

        self.tree_log.bind("<<TreeviewSelect>>", self._on_changelog_select)
        self.tree_log.bind("<Double-1>", lambda _e: self._edit_selected_log())

        detail_frame = ttk.LabelFrame(paned, text=" Подробное описание выбранной записи ", padding=6)
        paned.add(detail_frame, weight=2)

        self.lbl_detail_meta = tk.Label(
            detail_frame,
            text="Выберите запись в таблице выше",
            bg="#e2e8f0",
            fg="#0f172a",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
            padx=8,
            pady=4
        )
        self.lbl_detail_meta.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))

        detail_text_box = ttk.Frame(detail_frame)
        detail_text_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.txt_log_detail = tk.Text(
            detail_text_box,
            font=("Segoe UI", 10),
            wrap="word",
            bg="#ffffff",
            fg="#0f172a",
            padx=10,
            pady=8,
            height=7,
            relief=tk.SOLID,
            borderwidth=1
        )
        sb_det = ttk.Scrollbar(detail_text_box, orient=tk.VERTICAL, command=self.txt_log_detail.yview)
        self.txt_log_detail.configure(yscrollcommand=sb_det.set, state="disabled")

        self.txt_log_detail.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_det.pack(side=tk.RIGHT, fill=tk.Y)

        self.lbl_sync_status = ttk.Label(
            self,
            text="",
            font=("Segoe UI", 8, "bold"),
            padding=(10, 4)
        )
        self.lbl_sync_status.pack(side=tk.BOTTOM, fill=tk.X)

    def _on_changelog_select(self, _event=None):
        sel = self.tree_log.selection()
        if not sel:
            self.lbl_detail_meta.configure(text="Выберите запись в таблице выше")
            self.txt_log_detail.configure(state="normal")
            self.txt_log_detail.delete("1.0", tk.END)
            self.txt_log_detail.configure(state="disabled")
            return

        row = self.changelog_by_id.get(sel[0])
        if not row:
            return

        d_str = str(row.get("entry_date") or "")
        ver = str(row.get("version") or "")
        mod = str(row.get("module_name") or "")
        kind = "Ручная запись" if not row.get("sync_key") else "Системная запись"

        self.lbl_detail_meta.configure(
            text=f"Дата: {d_str}   |   Версия: {ver}   |   Модуль: {mod}   |   Тип: {kind}"
        )

        self.txt_log_detail.configure(state="normal")
        self.txt_log_detail.delete("1.0", tk.END)
        self.txt_log_detail.insert("1.0", str(row.get("description") or ""))
        self.txt_log_detail.configure(state="disabled")

    def _edit_selected_log(self):
        sel = self.tree_log.selection()
        if not sel:
            messagebox.showinfo("Редактирование", "Сначала выберите запись в таблице истории изменений.")
            return
        row = self.changelog_by_id.get(sel[0])
        if not row:
            return

        if row.get("sync_key"):
            messagebox.showwarning(
                "Системная запись",
                "Встроенная системная запись синхронизируется из кода и перезаписывается при обновлении.\n"
                "Для своих заметок добавьте ручную запись кнопкой «➕ Добавить запись вручную»."
            )
            return

        self._open_log_dialog(edit_row=row)

    def _delete_selected_log(self):
        sel = self.tree_log.selection()
        if not sel:
            messagebox.showinfo("Удаление", "Сначала выберите запись в таблице истории изменений.")
            return
        row = self.changelog_by_id.get(sel[0])
        if not row:
            return

        if row.get("sync_key"):
            messagebox.showwarning(
                "Системная запись",
                "Встроенная системная запись синхронизируется из кода и не удаляется.\n"
                "Вы можете удалять любые записи, добавленные вручную."
            )
            return

        confirm = messagebox.askyesno(
            "Подтверждение удаления",
            f"Удалить запись от {row.get('entry_date')} (v{row.get('version')} — {row.get('module_name')})?"
        )
        if not confirm:
            return

        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor() as cur:
                cur.execute(f"DELETE FROM `{SRC_DB}`.`LOG` WHERE `id` = %s", (int(row["id"]),))
                conn.commit()
        except Exception as e:
            if conn:
                try:
                    conn.rollback()
                except Exception:
                    pass
            messagebox.showerror("Ошибка БД", f"Не удалось удалить запись:\n{e}")
            return
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

        self._load_data_from_db()

    def _open_log_dialog(self, edit_row=None):
        """Окно добавления или редактирования записи в Changelog с поддержкой буфера обмена."""
        is_edit = edit_row is not None
        dlg = tk.Toplevel(self)
        dlg.title("Редактировать запись" if is_edit else "Добавить изменения")
        dlg.geometry("660x450")
        dlg.minsize(540, 380)
        dlg.transient(self)
        dlg.grab_set()

        form = ttk.Frame(dlg, padding=15)
        form.pack(fill=tk.BOTH, expand=True)
        form.columnconfigure(1, weight=1)
        form.rowconfigure(4, weight=1)

        def _paste_into(widget):
            try:
                clip_text = dlg.clipboard_get()
            except tk.TclError:
                return
            if not clip_text:
                return
            try:
                widget.delete("sel.first", "sel.last")
            except tk.TclError:
                pass
            widget.insert(tk.INSERT, clip_text)
            if isinstance(widget, tk.Text):
                widget.see(tk.INSERT)

        def _select_all(widget):
            if isinstance(widget, tk.Text):
                widget.tag_add("sel", "1.0", "end-1c")
            else:
                try:
                    widget.selection_range(0, tk.END)
                except AttributeError:
                    widget.select_range(0, tk.END)

        def _on_ctrl_key(event):
            ks = event.keysym.lower()
            kc = event.keycode
            w = event.widget

            if ks in ("v", "cyrillic_em") or (ks == "??" and kc == 86):
                _paste_into(w)
                return "break"
            if ks in ("c", "cyrillic_es") or (ks == "??" and kc == 67):
                w.event_generate("<<Copy>>")
                return "break"
            if ks in ("x", "cyrillic_che") or (ks == "??" and kc == 88):
                w.event_generate("<<Cut>>")
                return "break"
            if ks in ("a", "cyrillic_ef") or (ks == "??" and kc == 65):
                _select_all(w)
                return "break"

        def _bind_clipboard_support(widget):
            widget.bind("<Control-KeyPress>", _on_ctrl_key)

            ctx_menu = tk.Menu(widget, tearoff=0)
            ctx_menu.add_command(label="Вставить", command=lambda: _paste_into(widget))
            ctx_menu.add_command(label="Копировать", command=lambda: widget.event_generate("<<Copy>>"))
            ctx_menu.add_command(label="Вырезать", command=lambda: widget.event_generate("<<Cut>>"))
            ctx_menu.add_separator()
            ctx_menu.add_command(label="Выделить всё", command=lambda: _select_all(widget))

            def _show_menu(event):
                widget.focus_set()
                try:
                    ctx_menu.tk_popup(event.x_root, event.y_root)
                finally:
                    ctx_menu.grab_release()

            widget.bind("<Button-3>", _show_menu)

        init_date = str(edit_row.get("entry_date") or "") if is_edit else date.today().strftime("%Y-%m-%d")
        init_ver = str(edit_row.get("version") or "") if is_edit else CURRENT_VERSION
        init_mod = str(edit_row.get("module_name") or "") if is_edit else ""
        init_desc = str(edit_row.get("description") or "") if is_edit else ""

        ttk.Label(form, text="Дата (ГГГГ-ММ-ДД):").grid(row=0, column=0, sticky=tk.W, pady=5, padx=(0, 8))
        var_date = tk.StringVar(value=init_date)
        ent_date = ttk.Entry(form, textvariable=var_date, width=20)
        ent_date.grid(row=0, column=1, sticky=tk.W, pady=5)

        ttk.Label(form, text="Версия (напр., 7.9):").grid(row=1, column=0, sticky=tk.W, pady=5, padx=(0, 8))
        var_version = tk.StringVar(value=init_ver)
        ent_ver = ttk.Entry(form, textvariable=var_version, width=20)
        ent_ver.grid(row=1, column=1, sticky=tk.W, pady=5)

        ttk.Label(form, text="Модуль (блок):").grid(row=2, column=0, sticky=tk.W, pady=5, padx=(0, 8))
        var_module = tk.StringVar(value=init_mod)
        ent_mod = ttk.Entry(form, textvariable=var_module, width=42)
        ent_mod.grid(row=2, column=1, sticky=tk.EW, pady=5)

        ttk.Label(form, text="Описание изменений:").grid(row=3, column=0, sticky=tk.W, pady=(8, 2), padx=(0, 8))
        desc_tools = ttk.Frame(form)
        desc_tools.grid(row=3, column=1, sticky=tk.EW, pady=(8, 2))

        txt_container = ttk.Frame(form)
        txt_container.grid(row=4, column=0, columnspan=2, sticky=tk.NSEW, pady=4)

        txt_desc = tk.Text(txt_container, width=56, height=10, font=("Segoe UI", 9), wrap="word")
        sb_desc = ttk.Scrollbar(txt_container, orient=tk.VERTICAL, command=txt_desc.yview)
        txt_desc.configure(yscrollcommand=sb_desc.set)
        txt_desc.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_desc.pack(side=tk.RIGHT, fill=tk.Y)

        if init_desc:
            txt_desc.insert("1.0", init_desc)

        def _paste_to_desc():
            txt_desc.focus_set()
            _paste_into(txt_desc)

        ttk.Button(desc_tools, text="📋 Вставить из буфера", command=_paste_to_desc).pack(side=tk.LEFT)
        ttk.Button(desc_tools, text="✕ Очистить", command=lambda: txt_desc.delete("1.0", tk.END)).pack(side=tk.LEFT, padx=6)

        for w in (ent_date, ent_ver, ent_mod, txt_desc):
            _bind_clipboard_support(w)

        def save_entry():
            raw_d = var_date.get().strip()
            d = self._normalize_date(raw_d)
            if not d:
                messagebox.showwarning(
                    "Некорректная дата",
                    f"Не удалось распознать дату «{raw_d}».\n"
                    f"Укажите дату в формате ГГГГ-ММ-ДД (например, 2026-12-13) или ДД.ММ.ГГГГ.",
                    parent=dlg
                )
                ent_date.focus_set()
                return

            v = var_version.get().strip()
            m = var_module.get().strip()
            desc = txt_desc.get("1.0", tk.END).strip()

            if not v or not m or not desc:
                messagebox.showwarning("Заполните поля", "Версия, Модуль и Описание обязательны.", parent=dlg)
                return

            conn = None
            try:
                conn = connect_db(SRC_DB)
                with conn.cursor() as cur:
                    if is_edit:
                        cur.execute(
                            f"UPDATE `{SRC_DB}`.`LOG` "
                            f"SET `entry_date` = %s, `version` = %s, `module_name` = %s, `description` = %s "
                            f"WHERE `id` = %s",
                            (d, v, m, desc, int(edit_row["id"]))
                        )
                        target_id = str(edit_row["id"])
                    else:
                        cur.execute(
                            f"INSERT INTO `{SRC_DB}`.`LOG` "
                            f"(`entry_date`, `version`, `module_name`, `description`, `entry_type`, `sync_key`) "
                            f"VALUES (%s, %s, %s, %s, 'CHANGELOG', NULL)",
                            (d, v, m, desc)
                        )
                        target_id = str(cur.lastrowid)
                    conn.commit()
            except Exception as e:
                if conn:
                    try:
                        conn.rollback()
                    except Exception:
                        pass
                messagebox.showerror("Ошибка", f"Не удалось сохранить запись:\n{e}", parent=dlg)
                return
            finally:
                if conn:
                    try:
                        conn.close()
                    except Exception:
                        pass

            self._load_data_from_db(select_id=target_id)
            dlg.destroy()

        btn_frame = ttk.Frame(form)
        btn_frame.grid(row=5, column=0, columnspan=2, sticky=tk.E, pady=(12, 0))
        ttk.Button(btn_frame, text="Отмена", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btn_frame, text="💾 Сохранить", command=save_entry).pack(side=tk.RIGHT)

    def _load_data_from_db(self, select_id=None):
        """Загрузка документации и логов из БД MySQL."""
        conn = None
        try:
            conn = connect_db(SRC_DB)
            with conn.cursor(dictionary=True, buffered=True) as cur:
                cur.execute(f"SELECT * FROM `{SRC_DB}`.`LOG` WHERE `entry_type` = 'DOC' ORDER BY `id` ASC")
                docs = cur.fetchall()

                cur.execute(
                    f"SELECT * FROM `{SRC_DB}`.`LOG` "
                    f"WHERE `entry_type` = 'CHANGELOG' "
                    f"ORDER BY `entry_date` DESC, `id` DESC"
                )
                changelogs = cur.fetchall()
        except Exception as e:
            messagebox.showerror("Ошибка чтения БД", f"Не удалось загрузить данные из таблицы LOG:\n{e}")
            return
        finally:
            if conn:
                try:
                    conn.close()
                except Exception:
                    pass

        self.txt_doc.configure(state="normal")
        self.txt_doc.delete("1.0", tk.END)
        self.txt_doc.insert(tk.END, "Описание архитектуры приложения по модулям:\n\n", "header")

        for d in docs:
            self.txt_doc.insert(tk.END, f"■ {d['module_name']}\n", "header")
            self.txt_doc.insert(tk.END, f"  {d['description']}\n\n", "body")

        self.txt_doc.configure(state="disabled")

        self.changelog_by_id.clear()
        self.tree_log.delete(*self.tree_log.get_children())

        for idx, log_row in enumerate(changelogs):
            row_id = str(log_row["id"])
            self.changelog_by_id[row_id] = log_row
            d_str = str(log_row["entry_date"]) if log_row.get("entry_date") else ""
            preview_desc = self._format_single_line_preview(log_row.get("description"))

            tags = ["even" if idx % 2 == 0 else "odd"]
            if not log_row.get("sync_key"):
                tags.append("manual")

            self.tree_log.insert(
                "", tk.END, iid=row_id, tags=tuple(tags),
                values=(
                    d_str,
                    log_row.get("version") or "",
                    log_row.get("module_name") or "",
                    preview_desc
                )
            )

        if self.last_sync_error:
            self.lbl_sync_status.configure(
                text=f"⚠ Ошибка синхронизации LOG: {self.last_sync_error}",
                foreground="#b91c1c"
            )
        else:
            self.lbl_sync_status.configure(
                text=f"✅ Синхронизировано с {SRC_DB}.LOG | Модулей: {len(docs)} | Записей в истории: {len(changelogs)}",
                foreground="#15803d"
            )

        children = self.tree_log.get_children()
        if children:
            target_iid = select_id if (select_id and self.tree_log.exists(select_id)) else children[0]
            self.tree_log.selection_set(target_iid)
            self.tree_log.see(target_iid)
        self._on_changelog_select()