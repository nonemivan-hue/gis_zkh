#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ГИС ЖКХ: учёт лицевых счетов (gis_zkh_app) — версия 1.0

Локальное веб-приложение для работы с выгрузками из ГИС ЖКХ:
загрузка файлов (.xlsx / .csv) с данными о лицевых счетах, хранение
в SQLite, просмотр, поиск, фильтрация и выгрузка в CSV.

Запуск:      python gis_zkh_app.py
Интерфейс:   http://127.0.0.1:8000

Зависимости: только стандартная библиотека Python.
Для чтения .xlsx используется openpyxl (опционально); при его отсутствии
файлы .xlsx не читаются — пользователь может сконвертировать их в .csv.
"""

import csv
import html
import io
import os
import re
import sqlite3
import sys
import traceback
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, urlencode, quote

# ============================ НАСТРОЙКИ =====================================

HOST = "127.0.0.1"          # адрес встроенного HTTP-сервера
PORT = 8000                 # порт HTTP-сервера (константа в начале файла)
DB_FILE = "gis_zkh.db"      # файл базы SQLite (в каталоге программы)
PAGE_SIZE = 50              # записей на страницу реестра
MAX_UPLOAD_MB = 50          # максимальный размер загружаемого файла
COMMIT_BATCH = 500          # размер пакета фиксации транзакции при импорте

# Каталог размещения файла программы — здесь же размещается база данных
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, DB_FILE)

# Листы шаблона импорта сведений о лицевых счетах (TYPE = LSv5)
SHEET_MAIN = "Основные сведения"
SHEET_ROOMS = "Помещения"

# Словарь соответствия заголовков столбцов файлов полям базы.
# Состав и порядок столбцов в выгрузках ГИС ЖКХ может меняться между
# версиями — сопоставление выполняется по названиям заголовков.
# При изменении состава импортируемых столбцов словарь обновляется здесь.
COLUMN_MAP = {
    # --- шаблон импорта «Основные сведения» (LSv5) ---
    "№ записи": "rec_no",
    "Номер ЛС (иной идентификатор потребителя)": "lsn",
    "Идентификатор ЖКУ": "izku",
    "Единый лицевой счет (ЕЛС)": "els",
    "Тип лицевого счета": "ltype",
    "Является нанимателем?": "tenant",
    "Лицевые счета на помещение(я) разделены?": "divided",
    "Фамилия": "fname",
    "Имя": "iname",
    "Отчество": "oname",
    "СНИЛС потребителя": "snils",
    "НЗА потребителя (для ФПИЮЛ)": "nza",
    "Общая площадь, кв. м": "area",
    "Количество проживающих": "persons",
    # --- шаблон импорта «Помещения» ---
    "№ записи лицевого счета": "room_rec_no",
    "Адрес помещения": "room_addr",
    ("Глобальный уникальный идентификатор дома по ФИАС / "
     "идентификационный код дома в ГИС ЖКХ"): "guid",
    "Идентификатор дома, помещения, комнаты, присвоенный ГИС ЖКХ": "gis_id",
    "Тип помещения/блок": "room_type",
    "Номер помещения": "room_no",
    # примечание: «Адрес помещения» (без «/ дома») относится к листу
    # «Помещения» -> room_addr; вариант из реестра — см. ниже «/ дома»
    # --- экспорт «Реестр лицевых счетов» (файл «Экспорт ЕЛС…») ---
    "Номер ЛС": "lsn",
    "Единый лицевой счет": "els",
    "Единый лицевой счет (ЕЛС)": "els",
    "Адрес помещения / дома": "address",
    "Организация": "org",
    "Поставщик информации": "org",
    "Управляющая организация": "org",
    "Статус ЛС": "status",
    "Статус лицевого счета": "status",
}

# Нормализация заголовка: регистр, «ё»->«е», схатие пробелов
def norm_header(s):
    s = str(s or "").replace("\u00a0", " ").strip().lower().replace("ё", "е")
    return re.sub(r"\s+", " ", s)

# Предварительно нормализованный словарь соответствия
NORM_MAP = {norm_header(k): v for k, v in COLUMN_MAP.items()}

# Дополнительные варианты написания заголовков (частые отличия выгрузок)
NORM_MAP.update({
    "номер лс (иной идентификатор потребителя)": "lsn",
    "номер лс (идентификатор потребителя)": "lsn",
    "номер лицевого счета": "lsn",
    "ельс": "els",
    "единый лицевой счёт (елс)": "els",
    "единый лицевой счет": "els",
    "идентификатор жку": "izku",
    "тип лс": "ltype",
    "статус лс": "status",
    "статус лицевого счёта": "status",
    "адрес": "address",
    "адрес дома": "house_addr",
    "адрес помещения / дома": "address",
    "организация (поставщик информации / управляющая организация)": "org",
    "наименование организации": "org",
    "общая площадь, кв.м": "area",
    "кол-во проживающих": "persons",
})

# Допустимые значения типа лицевого счета (справочник фильтра на странице)
LTYPE_VALUES = ["ЛС УО", "ЛС КР", "ЛС РСО", "ЛС РЦ", "ЛС ТКО", "ЛС ОГВ/ОМС"]

# Префикс «л/с №» в номере ЛС из выгрузки «Экспорт ЕЛС» — отсекается
LSN_PREFIX_RE = re.compile(r"^\s*(?:л\s*/?\s*с|лиц\.?\s*счет|лиц\.?\s*счёт)"
                           r"\s*[№no]{0,3}\s*[:.]?\s*", re.IGNORECASE)

# Столбцы таблицы accounts: имя -> DEFAULT при миграции схемы
ACCOUNT_COLUMNS = [
    ("lsn",         "TEXT DEFAULT ''"),
    ("ls",          "TEXT DEFAULT ''"),
    ("izku",        "TEXT DEFAULT ''"),
    ("address",     "TEXT DEFAULT ''"),
    ("org",         "TEXT DEFAULT ''"),
    ("ltype",       "TEXT DEFAULT ''"),
    ("status",      "TEXT DEFAULT ''"),
    ("source_file", "TEXT DEFAULT ''"),
    ("loaded_at",   "TEXT DEFAULT ''"),
]

# Колонки реестра/экспорта: (ключ записи, заголовок)
EXPORT_COLUMNS = [
    ("lsn",       "Номер ЛС"),
    ("ls",        "ЕЛС/ИЖКУ"),
    ("address",   "Адрес"),
    ("org",       "Организация"),
    ("ltype",     "Тип ЛС"),
    ("status",    "Статус"),
    ("source_file", "Файл"),
    ("loaded_at", "Дата загрузки"),
]

# ============================ БАЗА ДАННЫХ ===================================

def get_db():
    """Открытие соединения с базой (row_factory — dict-подобные строки)."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    # SQLite lower()/upper() не работают с кириллицей без ICU —
    # регистрируем Python-версии для поиска без учёта регистра.
    conn.create_function("lower", 1, lambda s: s.lower()
                         if isinstance(s, str) else s, deterministic=True)
    conn.create_function("upper", 1, lambda s: s.upper()
                         if isinstance(s, str) else s, deterministic=True)
    return conn


def migrate_db():
    """
    Миграция схемы без удаления базы (п. 3.2 ТЗ):
    - таблица создаётся, если отсутствует;
    - фактический список столбцов получается через PRAGMA table_info(accounts);
    - отсутствующие столбцы добавляются ALTER TABLE ... ADD COLUMN с DEFAULT;
    - индексы CREATE INDEX IF NOT EXISTS создаются только по реально
      существующим столбцам;
    - существующая база никогда не удаляется и не пересоздаётся.
    Вызывается до обращения любых обработчиков запросов к базе.
    """
    conn = get_db()
    try:
        with conn:  # явная транзакция
            conn.execute(
                "CREATE TABLE IF NOT EXISTS accounts ("
                "id INTEGER PRIMARY KEY AUTOINCREMENT)")
            cur = conn.execute("PRAGMA table_info(accounts)")
            existing = {r[1] for r in cur.fetchall()}
            for name, decl in ACCOUNT_COLUMNS:
                if name not in existing:
                    conn.execute(
                        "ALTER TABLE accounts ADD COLUMN %s %s" % (name, decl))
                    existing.add(name)
                    print("[миграция] добавлен столбец accounts.%s" % name)
            # Индексы — только по фактически существующим столбцам
            idx_defs = [
                ("idx_accounts_lsn", "lsn"),
                ("idx_accounts_org", "org"),
                ("idx_accounts_ltype", "ltype"),
                ("idx_accounts_status", "status"),
                ("idx_accounts_loaded", "loaded_at"),
            ]
            for idx_name, col in idx_defs:
                if col in existing:
                    conn.execute(
                        "CREATE INDEX IF NOT EXISTS %s ON accounts(%s)"
                        % (idx_name, col))
    finally:
        conn.close()


# ============================ УТИЛИТЫ ИМПОРТА ================================

def clean_value(v):
    """Строковое значение: None -> '', лишние пробелы удалены."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v)).strip()
    return str(v).strip()


def to_number(s):
    """Числа с запятой ('12,5') приводятся к числовому виду."""
    s = clean_value(s).replace(",", ".")
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def norm_lsn(s):
    """Номер ЛС: префикс «л/с №» отсекается, пробелы убираются."""
    s = clean_value(s)
    s = LSN_PREFIX_RE.sub("", s)
    return s.strip()


def detect_delimiter(header_line):
    """Разделитель CSV («;» или «,») определяется по строке заголовка."""
    if header_line.count(";") >= header_line.count(","):
        return ";"
    return ","


def read_csv_rows(raw_bytes):
    """
    Чтение CSV: UTF-8 с автоматическим fallback на Windows-1251.
    Возвращает (rows, encoding_used).
    """
    text = None
    enc = "utf-8-sig"
    try:
        text = raw_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw_bytes.decode("cp1251", errors="replace")
        enc = "windows-1251"
    delim = detect_delimiter(text.splitlines()[0] if text.splitlines() else "")
    reader = csv.reader(io.StringIO(text), delimiter=delim)
    return list(reader), enc


def read_xlsx_sheets(raw_bytes):
    """
    Чтение .xlsx через openpyxl. Возвращает dict: имя листа -> список строк.
    При отсутствии openpyxl — понятное сообщение пользователю.
    """
    try:
        import openpyxl
    except ImportError:
        raise RuntimeError(
            "Библиотека openpyxl не установлена: чтение .xlsx недоступно. "
            "Установите openpyxl или сохраните файл как .csv.")
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    sheets = {}
    for ws in wb.worksheets:
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(["" if c is None else str(c) for c in row])
        sheets[ws.title] = rows
    wb.close()
    return sheets


def map_headers(headers):
    """
    Сопоставление заголовков файла с полями по NORM_MAP.
    Возвращает (mapping: индекс -> поле, unknown: список незнакомых заголовков).
    Незнакомый заголовок не ломает разбор — столбец просто пропускается.
    """
    mapping = {}
    unknown = []
    for i, h in enumerate(headers):
        field = NORM_MAP.get(norm_header(h))
        if field:
            mapping[i] = field
        elif clean_value(h):
            unknown.append(clean_value(h))
    return mapping, unknown


def rows_to_dicts(rows):
    """Плоская таблица (список списков) -> список dict по полям NORM_MAP."""
    if not rows:
        return [], []
    mapping, unknown = map_headers(rows[0])
    out = []
    for r in rows[1:]:
        d = {}
        for i, field in mapping.items():
            if i < len(r):
                d[field] = clean_value(r[i])
        out.append(d)
    return out, unknown


# ============================ РАЗБОР ФАЙЛОВ ==================================

def build_records_from_flat(dicts, filename):
    """
    Плоская таблица (CSV или однолистовой XLSX): каждая строка — лицевой счёт.
    Адрес формируется из «адрес дома + номер помещения», если есть части.
    """
    records, skipped, errors = [], 0, []
    for idx, d in enumerate(dicts, start=2):  # строка 1 — заголовок
        lsn = norm_lsn(d.get("lsn", ""))
        els = clean_value(d.get("els", ""))
        izku = clean_value(d.get("izku", ""))
        address = clean_value(d.get("address", ""))
        if not address:
            parts = [clean_value(d.get("house_addr", "")),
                     clean_value(d.get("room_addr", ""))]
            room_no = clean_value(d.get("room_no", ""))
            if room_no:
                parts.append("пом. " + room_no)
            address = ", ".join(p for p in parts if p)
        # пустые строки и строки без номера ЛС и без адреса пропускаются
        if not lsn and not els and not address:
            skipped += 1
            continue
        if not lsn and not address:
            skipped += 1
            continue
        # ls: ЕЛС приоритетнее, иначе ИЖКУ, иначе номер ЛС
        ls = els or izku or lsn
        records.append({
            "lsn": lsn or els,
            "ls": ls,
            "izku": izku,
            "address": address,
            "org": clean_value(d.get("org", "")),
            "ltype": clean_value(d.get("ltype", "")),
            "status": clean_value(d.get("status", "")),
            "source_file": filename,
        })
    return records, skipped, errors


def build_records_from_template(sheets, filename):
    """
    Шаблон импорта LSv5: основная строка — лист «Основные сведения»,
    адрес и помещение — лист «Помещения» (связь по «№ записи»).
    Лист «Основания» не используется и пропускается.
    """
    main_rows = None
    rooms_rows = None
    for title, rows in sheets.items():
        t = norm_header(title)
        if main_rows is None and ("основные сведени" in t):
            main_rows = rows
        elif rooms_rows is None and ("помещени" in t):
            rooms_rows = rows
    if main_rows is None:
        # нет листа «Основные сведения» — трактуем первый лист как плоский
        first = next(iter(sheets.values()), [])
        dicts, unknown = rows_to_dicts(first)
        recs, skipped, errors = build_records_from_flat(dicts, filename)
        return recs, skipped, errors, unknown

    main_dicts, unknown_main = rows_to_dicts(main_rows)
    rooms_by_no = {}
    unknown_rooms = []
    if rooms_rows:
        room_dicts, unknown_rooms = rows_to_dicts(rooms_rows)
        for rd in room_dicts:
            key = clean_value(rd.get("room_rec_no", "")) or \
                  clean_value(rd.get("rec_no", ""))
            if key:
                rooms_by_no.setdefault(key, []).append(rd)

    records, skipped = [], 0
    all_unknown = list(unknown_main) + [
        u for u in unknown_rooms if u not in unknown_main]
    for md in main_dicts:
        rec_no = clean_value(md.get("rec_no", ""))
        lsn = norm_lsn(md.get("lsn", ""))
        els = clean_value(md.get("els", ""))
        izku = clean_value(md.get("izku", ""))
        # адрес: склейка адресов помещений (адрес дома + номер помещения)
        addr_parts = []
        for rd in rooms_by_no.get(rec_no, []):
            a = clean_value(rd.get("room_addr", ""))
            room_no = clean_value(rd.get("room_no", ""))
            if a and room_no:
                addr_parts.append("%s, пом. %s" % (a, room_no))
            elif a or room_no:
                addr_parts.append(a or ("пом. " + room_no))
        address = "; ".join(dict.fromkeys(addr_parts))
        if not lsn and not els and not address:
            skipped += 1
            continue
        if not lsn and not address:
            skipped += 1
            continue
        records.append({
            "lsn": lsn or els,
            "ls": els or izku or lsn,
            "izku": izku,
            "address": address,
            "org": clean_value(md.get("org", "")),
            "ltype": clean_value(md.get("ltype", "")),
            "status": clean_value(md.get("status", "")),
            "source_file": filename,
        })
    return records, skipped, [], all_unknown


def parse_upload(filename, raw_bytes):
    """
    Разбор загруженного файла. Возвращает dict-отчёт:
    records, total, loaded, updated, skipped, errors, warnings.
    Повторная загрузка файла с тем же номером ЛС обновляет запись
    (UPSERT по lsn + org), а не дублирует её.
    """
    ext = os.path.splitext(filename)[1].lower()
    warnings = []
    if ext == ".csv":
        rows, enc = read_csv_rows(raw_bytes)
        if enc != "utf-8-sig":
            warnings.append("Файл прочитан в кодировке Windows-1251.")
        dicts, unknown = rows_to_dicts(rows)
        records, skipped, errors = build_records_from_flat(dicts, filename)
    elif ext == ".xlsx":
        sheets = read_xlsx_sheets(raw_bytes)
        has_template = any(
            norm_header(t).startswith("основные сведени") for t in sheets)
        if has_template:
            (records, skipped, errors,
             unknown) = build_records_from_template(sheets, filename)
        else:  # плоская таблица в xlsx — берём первый лист
            first = next(iter(sheets.values()), [])
            dicts, unknown = rows_to_dicts(first)
            records, skipped, errors = build_records_from_flat(
                dicts, filename)
    else:
        raise ValueError("Неподдерживаемое расширение файла: %s "
                         "(допустимы .xlsx и .csv)" % ext)

    for u in unknown:
        warnings.append("Незнакомый заголовок столбца — столбец пропущен: "
                        "«%s»" % u)

    total = len(records) + skipped + len(errors)
    now = datetime.now().isoformat(timespec="seconds")
    loaded = updated = failed = 0
    conn = get_db()
    try:
        with conn:  # разбор и вставка — в одной транзакции (пакеты COMMIT)
            for i, rec in enumerate(records):
                try:
                    if rec["lsn"]:
                        cur = conn.execute(
                            "SELECT id FROM accounts WHERE lsn=? AND org=?",
                            (rec["lsn"], rec["org"]))
                        row = cur.fetchone()
                        if row:  # обновление существующей записи
                            conn.execute(
                                "UPDATE accounts SET ls=?, izku=?, address=?,"
                                " ltype=?, status=?, source_file=?,"
                                " loaded_at=? WHERE id=?",
                                (rec["ls"], rec["izku"], rec["address"],
                                 rec["ltype"], rec["status"],
                                 rec["source_file"], now, row["id"]))
                            updated += 1
                            continue
                    conn.execute(
                        "INSERT INTO accounts (lsn, ls, izku, address, org,"
                        " ltype, status, source_file, loaded_at)"
                        " VALUES (?,?,?,?,?,?,?,?,?)",
                        (rec["lsn"], rec["ls"], rec["izku"], rec["address"],
                         rec["org"], rec["ltype"], rec["status"],
                         rec["source_file"], now))
                    loaded += 1
                except Exception as e:
                    failed += 1
                    errors.append("Ошибка строки «%s»: %s"
                                  % (rec["lsn"] or rec["address"][:40], e))
                if (i + 1) % COMMIT_BATCH == 0:
                    conn.commit()  # длительные пакеты — с фиксацией
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return {
        "filename": filename,
        "total": total,
        "loaded": loaded,
        "updated": updated,
        "skipped": skipped,
        "errors": errors + (["Всего ошибок вставки: %d" % failed]
                            if failed else []),
        "error_count": failed,
        "warnings": warnings,
    }


# ============================ ЗАПРОСЫ К БАЗЕ =================================

FIELDS_SQL = ("id, lsn, ls, izku, address, org, ltype, status,"
              " source_file, loaded_at")


def build_where(q, org, ltype, status):
    clauses, params = [], []
    if q:
        clauses.append("(lower(lsn) LIKE ? OR lower(ls) LIKE ?"
                       " OR lower(address) LIKE ?)")
        qq = "%" + q.lower() + "%"
        params += [qq, qq, qq]
    if org:
        clauses.append("org = ?")
        params.append(org)
    if ltype:
        clauses.append("ltype = ?")
        params.append(ltype)
    if status:
        clauses.append("status = ?")
        params.append(status)
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return where, params


def query_accounts(q="", org="", ltype="", status="", page=1):
    where, params = build_where(q, org, ltype, status)
    conn = get_db()
    try:
        total = conn.execute(
            "SELECT COUNT(*) AS c FROM accounts " + where, params
        ).fetchone()["c"]
        pages = max(1, (total + PAGE_SIZE - 1) // PAGE_SIZE)
        page = max(1, min(page, pages))
        offset = (page - 1) * PAGE_SIZE
        rows = conn.execute(
            "SELECT %s FROM accounts %s ORDER BY lsn, id LIMIT ? OFFSET ?"
            % (FIELDS_SQL, where), params + [PAGE_SIZE, offset]
        ).fetchall()
    finally:
        conn.close()
    return [dict(r) for r in rows], total, pages, page


def distinct_values(field):
    """Уникальные значения столбца для раскрывающихся списков фильтров."""
    if field not in ("org", "ltype", "status"):
        return []
    conn = get_db()
    try:
        rows = conn.execute(
            "SELECT DISTINCT %s AS v FROM accounts WHERE %s <> ''"
            " ORDER BY v" % (field, field)).fetchall()
    except sqlite3.Error:
        rows = []
    finally:
        conn.close()
    return [r["v"] for r in rows]


def summary_stats():
    conn = get_db()
    try:
        total = conn.execute("SELECT COUNT(*) AS c FROM accounts"
                             ).fetchone()["c"]
        orgs = conn.execute("SELECT COUNT(DISTINCT org) AS c FROM accounts"
                            " WHERE org <> ''").fetchone()["c"]
        by_type = conn.execute(
            "SELECT CASE WHEN ltype='' THEN '(не указан)' ELSE ltype END"
            " AS t, COUNT(*) AS c FROM accounts GROUP BY ltype"
            " ORDER BY c DESC").fetchall()
        last = conn.execute("SELECT MAX(loaded_at) AS m FROM accounts"
                            ).fetchone()["m"] or ""
    finally:
        conn.close()
    return {"total": total, "orgs": orgs,
            "by_type": [(r["t"], r["c"]) for r in by_type], "last": last}


# ============================ HTML-ОФОРМЛЕНИЕ ================================

CSS = """
body{font-family:'Segoe UI',Arial,sans-serif;margin:0;background:#f4f6f9;
 color:#222}
nav{background:#1a4f8b;padding:10px 24px}
nav a{color:#fff;text-decoration:none;margin-right:18px;font-weight:600}
nav a:hover{text-decoration:underline}
nav .brand{margin-right:28px;color:#ffd76b}
.wrap{max-width:1280px;margin:18px auto;padding:0 16px}
h1{font-size:22px;color:#1a4f8b}
table.grid{border-collapse:collapse;width:100%;background:#fff;
 font-size:13px;box-shadow:0 1px 3px rgba(0,0,0,.15)}
table.grid th{background:#eaf0f7;border:1px solid #c9d6e5;padding:6px 8px;
 text-align:left;white-space:nowrap}
table.grid td{border:1px solid #d8e0ea;padding:5px 8px;vertical-align:top}
table.grid tr:nth-child(even) td{background:#f8fafc}
form.filters{background:#fff;padding:12px 14px;margin-bottom:14px;
 border:1px solid #d5dee8;border-radius:4px}
form.filters label{margin-right:14px;font-size:13px}
input[type=text],select{padding:5px 7px;border:1px solid #b8c4d2;
 border-radius:3px;font-size:13px;max-width:320px}
button,.btn{background:#1a4f8b;color:#fff;border:0;border-radius:3px;
 padding:7px 16px;font-size:13px;cursor:pointer;text-decoration:none;
 display:inline-block}
button:hover,.btn:hover{background:#2668ae}
.pager{margin:12px 0;font-size:13px}
.pager a,.pager span{display:inline-block;padding:4px 9px;margin-right:4px;
 border:1px solid #c4cfdb;background:#fff;border-radius:3px;
 text-decoration:none;color:#1a4f8b}
.pager span.cur{background:#1a4f8b;color:#fff;border-color:#1a4f8b}
.msg{padding:10px 14px;border-radius:4px;margin:10px 0;font-size:13px}
.msg.ok{background:#e4f4e4;border:1px solid #9fd29f}
.msg.err{background:#fdeaea;border:1px solid #e8a5a5}
.msg.warn{background:#fff7e0;border:1px solid #e8d49a}
.cards{display:flex;gap:14px;flex-wrap:wrap;margin:14px 0}
.card{background:#fff;border:1px solid #d5dee8;border-radius:6px;
 padding:14px 20px;min-width:170px;box-shadow:0 1px 3px rgba(0,0,0,.08)}
.card .num{font-size:30px;font-weight:700;color:#1a4f8b}
.card .lbl{font-size:12px;color:#667}
ul.errors li{font-size:13px;color:#a33}
.small{color:#667;font-size:12px}
"""


def e(x):
    return html.escape(str(x if x is not None else ""), quote=True)


def page(title, body):
    nav = (
        '<nav><span class="brand"><b>ГИС ЖКХ: учёт лицевых счетов</b></span>'
        '<a href="/">Главная</a>'
        '<a href="/accounts">Лицевые счета</a>'
        '<a href="/upload">Загрузка файлов</a>'
        '<a href="/export/accounts">Экспорт</a></nav>')
    return ("<!DOCTYPE html><html lang=\"ru\"><head><meta charset=\"utf-8\">"
            "<title>%s</title><style>%s</style></head><body>%s"
            "<div class=\"wrap\">%s</div></body></html>"
            % (e(title), CSS, nav, body))


def error_page(message, details=None):
    body = ("<h1>Ошибка</h1><div class=\"msg err\">%s</div>"
            "<p><a class=\"btn\" href=\"/accounts\">Вернуться в реестр"
            "</a></p>" % e(message))
    if details:
        body += ("<div class=\"small\"><pre>%s</pre></div>" % e(details))
    return page("Ошибка", body)


def filter_params(qs):
    return {
        "q": qs.get("q", [""])[0].strip(),
        "org": qs.get("org", [""])[0].strip(),
        "ltype": qs.get("ltype", [""])[0].strip(),
        "status": qs.get("status", [""])[0].strip(),
    }


def make_qs(**kw):
    """Корректное кодирование параметров фильтров в URL (quote/urlencode)."""
    pairs = {k: v for k, v in kw.items() if v}
    return urlencode(pairs, quote_via=quote)


# ============================ СТРАНИЦЫ =======================================

def render_index():
    st = summary_stats()
    last = st["last"]
    if last:
        try:
            last = datetime.fromisoformat(last).strftime("%d.%m.%Y %H:%M")
        except ValueError:
            pass
    else:
        last = "нет данных"
    cards = (
        '<div class="cards">'
        '<div class="card"><div class="num">%d</div>'
        '<div class="lbl">Лицевых счетов в базе</div></div>'
        '<div class="card"><div class="num">%d</div>'
        '<div class="lbl">Уникальных организаций</div></div>'
        '<div class="card"><div class="num">%s</div>'
        '<div class="lbl">Дата последней загрузки</div></div>'
        '</div>' % (st["total"], st["orgs"], e(last)))
    rows = "".join("<tr><td>%s</td><td>%d</td></tr>" % (e(t), c)
                   for t, c in st["by_type"]) or \
        "<tr><td colspan=\"2\">Нет данных</td></tr>"
    table = ("<h2 style=\"font-size:17px\">Распределение по типам ЛС</h2>"
             "<table class=\"grid\" style=\"max-width:480px\">"
             "<tr><th>Тип ЛС</th><th>Количество</th></tr>%s</table>" % rows)
    body = ("<h1>Главная</h1>%s%s"
            "<p class=\"small\">Программа работает локально, без подключения"
            " к интернету. База: %s.</p>"
            % (cards, table, e(os.path.basename(DB_PATH))))
    return page("Главная", body)


def render_accounts(qs):
    f = filter_params(qs)
    try:
        page_no = int(qs.get("pnum", ["1"])[0])
    except ValueError:
        page_no = 1
    rows, total, pages, page_no = query_accounts(
        f["q"], f["org"], f["ltype"], f["status"], page_no)

    def select(name, values, current):
        opts = ['<option value="">— все —</option>']
        for v in values:
            sel = " selected" if v == current else ""
            opts.append('<option value="%s"%s>%s</option>'
                        % (e(v), sel, e(v)))
        return "<label>%s:<br><select name=\"%s\">%s</select></label>" % (
            {"org": "Организация", "ltype": "Тип ЛС",
             "status": "Статус"}[name], name, "".join(opts))

    form = (
        '<form method="get" action="/accounts" class="filters">'
        '<label>Поиск (ЛС / ЕЛС / адрес):<br>'
        '<input type="text" name="q" value="%s" placeholder="подстрока">'
        '</label>'
        '%s%s%s'
        ' <button type="submit">Показать</button>'
        '</form>' % (e(f["q"]),
                     select("org", distinct_values("org"), f["org"]),
                     select("ltype", LTYPE_VALUES + [
                         v for v in distinct_values("ltype")
                         if v not in LTYPE_VALUES], f["ltype"]),
                     select("status", distinct_values("status"), f["status"])))

    if rows:
        head = "".join("<th>%s</th>" % e(t) for _, t in EXPORT_COLUMNS)
        body_rows = []
        for r in rows:
            cells = "".join("<td>%s</td>" % e(r.get(k, ""))
                            for k, _ in EXPORT_COLUMNS)
            body_rows.append("<tr>%s</tr>" % cells)
        table = ('<table class="grid"><thead><tr>%s</tr></thead><tbody>%s'
                 "</tbody></table>" % (head, "".join(body_rows)))
    else:
        table = ('<div class="msg warn">Записи не найдены. Измените условия'
                 " поиска или загрузите файл.</div>")

    base_args = {"q": f["q"], "org": f["org"], "ltype": f["ltype"],
                 "status": f["status"]}
    export_href = "/export/accounts?" + make_qs(**base_args)

    links = []
    for pnum in range(1, pages + 1):
        if pages > 11 and 2 < pnum < pages - 1 and abs(pnum - page_no) > 2:
            if links and links[-1] == "…":
                continue
            links.append("…")
            continue
        if pnum == page_no:
            links.append('<span class="cur">%d</span>' % pnum)
        else:
            links.append('<a href="/accounts?%s">%d</a>'
                         % (make_qs(pnum=pnum, **base_args), pnum))
    pager = ('<div class="pager">Страница %d из %d, всего записей: %d.'
             " %s</div>" % (page_no, pages, total, " ".join(links)))

    body = ("<h1>Реестр лицевых счетов</h1>%s%s%s"
            '<p><a class="btn" href="%s">Экспорт выборки в CSV</a></p>'
            % (form, table, pager, e(export_href)))
    return page("Лицевые счета", body)


def render_upload(qs):
    note = ""
    ok = qs.get("ok", [""])[0]
    if ok:
        note = ('<div class="msg ok">Файл «%s» обработан. <a href="%s">'
                "Перейти в реестр</a></div>"
                % (e(ok), "/accounts?" + make_qs(q=ok)))
    body = (
        "<h1>Загрузка файлов</h1>"
        "<p>Поддерживаются файлы ГИС ЖКХ: шаблон импорта сведений о лицевых"
        " счетах (TYPE&nbsp;=&nbsp;LSv5, листы «Основные сведения» и"
        " «Помещения»), выгрузка «Экспорт ЕЛС…» и плоские CSV."
        " Расширения: <b>.xlsx</b>, <b>.csv</b>. Максимальный размер:"
        " <b>%d МБ</b>. CSV: UTF-8 (fallback Windows-1251), разделитель"
        " «;» или «,». Повторная загрузка того же номера ЛС обновляет"
        " запись (UPSERT по lsn + org).</p>"
        '<form method="post" action="/upload" enctype="multipart/form-data">'
        '<input type="file" name="file" accept=".xlsx,.csv"> '
        '<button type="submit">Загрузить файл</button></form>%s'
        % (MAX_UPLOAD_MB, note))
    return page("Загрузка файлов", body)


def render_report(rep):
    def li(items):
        return "".join("<li>%s</li>" % e(x) for x in items)
    err_html = ""
    if rep["errors"]:
        err_html = ('<h3>Строки с ошибками (%d):</h3><ul class="errors">%s'
                    "</ul>" % (len(rep["errors"]), li(rep["errors"])))
    warn_html = ""
    if rep["warnings"]:
        warn_html = ('<div class="msg warn"><b>Предупреждения:</b>'
                     "<ul>%s</ul></div>" % li(rep["warnings"][:50]))
    body = (
        "<h1>Отчёт о загрузке файла «%s»</h1>"
        '<table class="grid" style="max-width:520px">'
        "<tr><th>Всего строк</th><td>%d</td></tr>"
        "<tr><th>Загружено (новых)</th><td>%d</td></tr>"
        "<tr><th>Обновлено</th><td>%d</td></tr>"
        "<tr><th>Пропущено</th><td>%d</td></tr>"
        "<tr><th>С ошибками</th><td>%d</td></tr>"
        "</table>%s%s"
        '<p><a class="btn" href="/accounts">Перейти в реестр</a> '
        '<a class="btn" href="/upload">Загрузить ещё файл</a></p>'
        % (e(rep["filename"]), rep["total"], rep["loaded"], rep["updated"],
           rep["skipped"], rep["error_count"], warn_html, err_html))
    return page("Отчёт о загрузке", body)


def render_export(qs):
    """CSV-экспорт выборки с теми же фильтрами, что и на странице реестра."""
    f = filter_params(qs)
    conn = get_db()
    try:
        where, params = build_where(f["q"], f["org"], f["ltype"], f["status"])
        rows = conn.execute(
            "SELECT %s FROM accounts %s ORDER BY lsn, id" % (FIELDS_SQL, where),
            params).fetchall()
    finally:
        conn.close()
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=";", lineterminator="\r\n")
    w.writerow([t for _, t in EXPORT_COLUMNS])
    for r in rows:
        w.writerow([r[k] for k, _ in EXPORT_COLUMNS])
    # UTF-8 с BOM — корректное открытие в MS Excel
    return ("\ufeff" + buf.getvalue()).encode("utf-8")


# ============================ HTTP-СЕРВЕР ====================================

class Handler(BaseHTTPRequestHandler):

    server_version = "GISZKH/1.0"

    def log_message(self, fmt, *args):
        sys.stderr.write("[%s] %s\n"
                         % (datetime.now().strftime("%H:%M:%S"),
                            fmt % args))

    def send_html(self, markup, code=200):
        data = markup.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type",
                         "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        try:
            parsed = urlparse(self.path)
            qs = parse_qs(parsed.query, keep_blank_values=True)
            path = parsed.path.rstrip("/") or "/"
            if path == "/":
                self.send_html(render_index())
            elif path == "/accounts":
                self.send_html(render_accounts(qs))
            elif path == "/upload":
                self.send_html(render_upload(qs))
            elif path == "/export/accounts":
                data = render_export(qs)
                fname = "exports_els_%s.csv" % \
                        datetime.now().strftime("%d.%m.%Y")
                self.send_response(200)
                self.send_header("Content-Type",
                                 "text/csv; charset=utf-8")
                self.send_header(
                    "Content-Disposition",
                    "attachment; filename*=UTF-8''" + quote(fname))
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            else:
                self.send_html(error_page("Страница не найдена (404): %s"
                                          % self.path), 404)
        except Exception:
            traceback.print_exc()
            self.send_html(error_page(
                "Внутренняя ошибка сервера при обработке запроса.",
                traceback.format_exc()), 500)

    # ---------- multipart/form-data ----------
    @staticmethod
    def parse_multipart(body, boundary):
        """Минимальный парсер multipart: возвращает (имя файла, содержимое)."""
        delim = b"--" + boundary
        parts = body.split(delim)
        for part in parts:
            part = part.strip(b"\r\n")
            if not part or part == b"--":
                continue
            if b"\r\n\r\n" not in part:
                continue
            header_blob, payload = part.split(b"\r\n\r\n", 1)
            headers = header_blob.decode("utf-8", "replace")
            m = re.search(r'name="([^"]*)"', headers)
            name = m.group(1) if m else ""
            m = re.search(r'filename="([^"]*)"', headers)
            fname = m.group(1) if m else ""
            if name == "file" and fname:
                return fname, payload
        return None, None

    def do_POST(self):
        try:
            parsed = urlparse(self.path)
            if parsed.path.rstrip("/") != "/upload":
                self.send_html(error_page("Неизвестный адрес POST-запроса."
                                          " (404)"), 404)
                return
            ctype = self.headers.get("Content-Type", "")
            m = re.search(r"boundary=(.+)$", ctype)
            if "multipart/form-data" not in ctype or not m:
                self.send_html(error_page(
                    "Ожидалась форма multipart/form-data."), 400)
                return
            boundary = m.group(1).strip().strip('"').encode()
            try:
                length = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                length = 0
            if length > (MAX_UPLOAD_MB + 2) * 1024 * 1024:
                self.send_html(error_page(
                    "Размер запроса превышает допустимый (%d МБ)."
                    % MAX_UPLOAD_MB), 413)
                return
            body = self.rfile.read(length)
            fname, payload = self.parse_multipart(body, boundary)
            if not fname:
                self.send_html(error_page("Файл не выбран."), 400)
                return
            fname = os.path.basename(fname.replace("\\", "/"))
            ext = os.path.splitext(fname)[1].lower()
            if ext not in (".xlsx", ".csv"):
                self.send_html(error_page(
                    "Недопустимое расширение файла «%s». Допустимы .xlsx"
                    " и .csv." % fname), 400)
                return
            if len(payload) > MAX_UPLOAD_MB * 1024 * 1024:
                self.send_html(error_page(
                    "Файл «%s» слишком большой: %.1f МБ (максимум %d МБ)."
                    % (fname, len(payload) / 1048576.0, MAX_UPLOAD_MB), 413))
                return
            if not payload:
                self.send_html(error_page("Файл «%s» пуст." % fname), 400)
                return
            rep = parse_upload(fname, payload)
            self.send_html(render_report(rep))
        except Exception as exc:
            traceback.print_exc()
            self.send_html(error_page(
                "Ошибка при загрузке файла: %s" % exc,
                traceback.format_exc()), 500)


# ============================ ТОЧКА ВХОДА ====================================

def main():
    migrate_db()  # миграция выполняется до обращения обработчиков к базе
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    print("ГИС ЖКХ: учёт лицевых счетов — сервер запущен:")
    print("  http://%s:%d" % (HOST, PORT))
    print("  База данных: %s" % DB_PATH)
    print("  Остановка: Ctrl+C")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nСервер остановлен (Ctrl+C). Данные сохранены в %s" % DB_FILE)
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
