#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Разбор «какой работы проведено» из файла или текста и привязка строк к студентам."""
from __future__ import annotations
import csv
import io
import re
from datetime import date, datetime

# --- Нормализация -----------------------------------------------------------------
_EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
_PHONE_RE = re.compile(r"\+?\d[\d\s()\-]{6,}\d")

def normalize_fio(value):
    text = str(value or "").replace("ё", "е").replace("Ё", "Е").casefold()
    text = re.sub(r"[^0-9a-zа-я]+", " ", text)
    return " ".join(text.split())

def normalize_institution(value):
    text = str(value or "").replace("ё", "е").replace("Ё", "Е")
    text = re.sub(r"(?<=[а-яеА-ЯЕa-zA-Z])(?=[А-ЯЁA-Z])", " ", text)
    text = text.casefold().replace("им.", "имени")
    text = re.sub(r"[«»\"'()\.,;:!?]", " ", text)
    return " ".join(text.split())

def digits_of(value):
    return re.sub(r"\D", "", str(value or ""))

def phone_key(value):
    digits = digits_of(value)
    return digits[-10:] if len(digits) >= 10 else ""

def emails_of(value):
    return [m.group(0).casefold() for m in _EMAIL_RE.finditer(str(value or ""))]

def phones_of(value):
    return [key for key in (phone_key(m.group(0)) for m in _PHONE_RE.finditer(str(value or ""))) if key]

def parse_date(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value).strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d.%m.%y", "%d/%m/%Y", "%d-%m-%Y",
                "%d.%m.%Y %H:%M", "%d.%m.%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    match = re.match(r"^(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{2,4})", text)
    if match:
        day, month, year = (int(part) for part in match.groups())
        if year < 100:
            year += 2000
        try:
            return date(year, month, day).isoformat()
        except ValueError:
            return None
    return None

# --- Колонки ----------------------------------------------------------------------
COLUMN_ALIASES = {
    "fio": (
        "фио", "ф.и.о.", "ф.и.о", "фио студента", "фамилия имя отчество",
        "студент", "обучающийся", "name",
    ),
    "action": (
        "какая работа проведена", "работа проведена", "работа с обучающимся",
        "что сделано", "что сделали", "действие", "действия", "комментарий",
        "примечание", "результат", "отметка о работе",
    ),
    "contacts": (
        "контакты", "контакт", "телефон", "тел.", "тел", "мобильный",
        "почта", "email", "e-mail", "e mail",
    ),
    "institution": (
        "учебное заведение", "заведение", "образовательная организация",
        "вуз", "ссуз", "колледж", "техникум",
    ),
    "date": (
        "дата работы", "дата выполнения", "дата контакта", "когда", "дата",
    ),
}
DATE_STOPWORDS = ("дата заполнения", "дата рождения", "дата анкетирования")

SERVICE_COLUMNS = (
    ("pkr_plan", (
        "реализуется индивидуальный план карьерного развития",
        "индивидуальный план карьерного развития (пкр)",
    )),
    ("pkr_any", (
        "получивший хотя бы один сервис из пкр",
        "хотя бы один сервис из пкр",
    )),
    ("pkr_full", (
        "полностью получивший сервисы из пкр",
        "полностью получивший сервис из пкр",
    )),
    ("internship", (
        "получивший сервис подбор стажировки",
        "подбор стажировки",
    )),
    ("practice", (
        "получивший сервис подбор практики",
        "подбор практики",
    )),
    ("target_education", (
        "получивший сервис целевое обучение",
        "целевое обучение",
    )),
)
SERVICE_KEYS = tuple(key for key, _ in SERVICE_COLUMNS)
SERVICE_TITLES = {
    "pkr_plan": "ПКР",
    "pkr_any": "хотя бы один сервис ПКР",
    "pkr_full": "все сервисы ПКР",
    "internship": "подбор стажировки",
    "practice": "подбор практики",
    "target_education": "целевое обучение",
}

def _norm_header(value):
    return re.sub(r"\s+", " ", str(value or "").strip().casefold()).replace("ё", "е")

def detect_columns(headers):
    normalized = [_norm_header(h) for h in headers]
    found = {}
    for field, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            for idx, header in enumerate(normalized):
                if idx in found.values():
                    continue
                if header == alias:
                    found[field] = idx
                    break
            if field in found:
                break
    for field, aliases in COLUMN_ALIASES.items():
        if field in found:
            continue
        for alias in aliases:
            if len(alias) < 6:
                continue
            for idx, header in enumerate(normalized):
                if idx in found.values():
                    continue
                if header.startswith(alias):
                    found[field] = idx
                    break
            if field in found:
                break
    date_idx = found.get("date")
    if date_idx is not None and normalized[date_idx].startswith(DATE_STOPWORDS):
        found.pop("date", None)
    return found

def _service_header_key(value):
    text = _norm_header(value)
    text = re.sub(r"[«»\"'(),.;:/\-]", " ", text)
    return " ".join(text.split())

def detect_service_columns(headers):
    normalized = [_service_header_key(h) for h in headers]
    found = {}
    for field, aliases in SERVICE_COLUMNS:
        for alias in aliases:
            key = _service_header_key(alias)
            if not key:
                continue
            for idx, header in enumerate(normalized):
                if not header or idx in found.values():
                    continue
                if header.startswith(key) or key in header:
                    found[field] = idx
                    break
            if field in found:
                break
    return found

def _text(value):
    return "" if value is None else str(value).strip()

def _row_from_values(values, columns, service_columns=None):
    def pick(field):
        idx = columns.get(field)
        if idx is None or idx >= len(values):
            return ""
        return _text(values[idx])
    services = {}
    for field, idx in (service_columns or {}).items():
        if idx < len(values):
            value = _text(values[idx])
            if value:
                services[field] = value
    return {
        "fio": pick("fio"),
        "action": pick("action"),
        "contacts": pick("contacts"),
        "institution": pick("institution"),
        "date": pick("date"),
        "services": services,
    }

def _looks_like_header(values, columns, service_columns=None):
    if not columns and not service_columns:
        return False
    hits = 0
    for field, idx in columns.items():
        if idx >= len(values):
            continue
        header = _norm_header(values[idx])
        if any(alias == header or header.startswith(alias) for alias in COLUMN_ALIASES[field]):
            hits += 1
    hits += len(service_columns or {})
    return hits >= 2

def rows_from_grid(grid, header_scan=5):
    rows = []
    header_row = None
    columns = {}
    service_columns = {}
    for offset, values in enumerate(grid[:header_scan]):
        candidate = detect_columns(values)
        candidate_services = detect_service_columns(values)
        if _looks_like_header(values, candidate, candidate_services):
            header_row = offset
            columns = candidate
            service_columns = candidate_services
            break
    if header_row is None:
        columns = {"fio": 0, "action": 1}
        header_row = -1
    for values in grid[header_row + 1:]:
        if values is None or all(_text(v) == "" for v in values):
            continue
        rows.append(_row_from_values(list(values), columns, service_columns))
    meta = {
        "columns": {field: idx + 1 for field, idx in columns.items()},
        "service_columns": {field: idx + 1 for field, idx in service_columns.items()},
        "header_row": header_row + 1 if header_row >= 0 else None,
        "rows_total": len(rows),
        "actions_filled": sum(1 for row in rows if row["action"]),
        "services_filled": sum(1 for row in rows if row.get("services")),
        "work_filled": sum(1 for row in rows if row["action"] or row.get("services")),
    }
    return rows, meta

# --- Файлы ------------------------------------------------------------------------
def rows_from_xlsx(data):
    import openpyxl
    source = io.BytesIO(data) if isinstance(data, (bytes, bytearray)) else data
    workbook = openpyxl.load_workbook(source, read_only=True, data_only=True)
    single_sheet = len(workbook.worksheets) == 1
    try:
        best = None
        collected = []
        metas = []
        for ws in workbook.worksheets:
            grid = [list(row) for row in ws.iter_rows(values_only=True)]
            rows, meta = rows_from_grid(grid)
            if not rows:
                continue
            usable = meta.get("work_filled") and (
                meta.get("header_row") is not None or single_sheet
            )
            if usable:
                collected.extend(rows)
                metas.append(dict(meta, sheet=ws.title))
            elif best is None:
                best = (rows, dict(meta, sheet=ws.title))
        if collected:
            meta = dict(metas[0])
            meta["sheet"] = ", ".join(m["sheet"] for m in metas)
            meta["sheets"] = [m["sheet"] for m in metas]
            meta["rows_total"] = len(collected)
            meta["actions_filled"] = sum(1 for row in collected if row["action"])
            meta["services_filled"] = sum(1 for row in collected if row.get("services"))
            meta["work_filled"] = sum(1 for row in collected if row["action"] or row.get("services"))
            return collected, meta
        if best is not None:
            return best
        return [], {"columns": {}, "service_columns": {}, "header_row": None,
                     "rows_total": 0, "actions_filled": 0, "services_filled": 0,
                     "work_filled": 0, "sheet": None}
    finally:
        workbook.close()

def rows_from_csv(data):
    text = data.decode("utf-8-sig", errors="replace") if isinstance(data, (bytes, bytearray)) else str(data)
    sample = text[:2000]
    delimiter = ";" if sample.count(";") > sample.count(",") else ","
    grid = [row for row in csv.reader(io.StringIO(text), delimiter=delimiter)]
    return rows_from_grid(grid)

SEPARATORS = ("\t", "|", ";")
INSTITUTION_MARKERS = (
    "бпоу", "апоу", "гбоу", "фгбоу", "техникум", "колледж", "училище",
    "университет", "институт", "академия", "лицей", "филиал",
)

def looks_like_institution(value):
    text = str(value or "").casefold()
    return any(marker in text for marker in INSTITUTION_MARKERS)

def rows_from_text(text):
    rows = []
    for raw_line in str(text or "").splitlines():
        line = raw_line.strip()
        if not line:
            continue
        parts = None
        for separator in SEPARATORS:
            if separator in line:
                parts = [part.strip() for part in line.split(separator)]
                break
        if parts is None:
            if ":" in line:
                left, right = line.split(":", 1)
                if 2 <= len(left.split()) <= 4:
                    parts = [left.strip(), right.strip()]
        if parts is None:
            continue
        parts = [part for part in parts if part]
        if len(parts) < 2:
            continue
        contacts, institution = "", ""
        for part in parts[1:-1]:
            if looks_like_institution(part):
                institution = f"{institution} {part}".strip()
            else:
                contacts = f"{contacts} {part}".strip()
        rows.append({
            "fio": parts[0],
            "contacts": contacts,
            "institution": institution,
            "action": parts[-1],
            "date": "",
            "services": {},
        })
    return rows

def parse_file(filename, data):
    name = str(filename or "").lower()
    if name.endswith((".xlsx", ".xlsm")):
        return rows_from_xlsx(data)
    if name.endswith(".csv"):
        return rows_from_csv(data)
    if name.endswith(".txt"):
        rows = rows_from_text(data.decode("utf-8-sig", errors="replace") if isinstance(data, (bytes, bytearray)) else data)
        return rows, {"columns": {}, "service_columns": {}, "header_row": None,
                      "rows_total": len(rows),
                      "actions_filled": sum(1 for row in rows if row["action"]),
                      "services_filled": 0,
                      "work_filled": sum(1 for row in rows if row["action"]),
                      "sheet": None}
    if name.endswith(".xls"):
        raise ValueError("Формат .xls не поддерживается: сохраните файл как .xlsx или .csv")
    raise ValueError("Поддерживаются файлы .xlsx, .xlsm, .csv и .txt")

# --- Привязка строк к анкетам -----------------------------------------------------
STATUS_TITLES = {
    "ok": "нашли студента",
    "ok_contacts": "нашли по контактам",
    "ok_short_fio": "нашли по короткому ФИО",
    "ok_institution": "нашли по заведению",
    "ambiguous": "однофамильцы — не угадываю",
    "not_found": "студент не найден",
    "empty_action": "работа не заполнена",
    "no_student": "не указано, о ком речь",
}

def build_index(candidates):
    index = {"by_fio": {}, "by_phone": {}, "by_email": {}}
    for candidate in candidates or []:
        key = normalize_fio(candidate.get("fio"))
        if key:
            index["by_fio"].setdefault(key, []).append(candidate)
        phone = phone_key(candidate.get("contacts"))
        if phone:
            index["by_phone"].setdefault(phone, []).append(candidate)
        for email in emails_of(candidate.get("contacts")):
            index["by_email"].setdefault(email, []).append(candidate)
    return index

def _short_fio_matches(index, key):
    if len(key.split()) < 2:
        return []
    hits = []
    for candidate_key, items in index["by_fio"].items():
        if candidate_key.startswith(key + " "):
            hits.extend(items)
    return hits

def _pick_by_institution(candidates, institution):
    if not institution:
        return []
    wanted = normalize_institution(institution)
    if not wanted:
        return []
    exact = [c for c in candidates if normalize_institution(c.get("institution")) == wanted]
    if len(exact) == 1:
        return exact
    soft = []
    for candidate in candidates:
        have = normalize_institution(candidate.get("institution"))
        if have and (wanted in have or have in wanted):
            soft.append(candidate)
    return soft if len(soft) == 1 else []

def match_rows(rows, candidates):
    index = build_index(candidates)
    matched = []
    for row in rows or []:
        item = dict(row)
        item.setdefault("contacts", "")
        item.setdefault("institution", "")
        item.setdefault("services", {})
        item["user_id"] = None
        item["matched_fio"] = ""
        item["matched_institution"] = ""
        action = _text(item.get("action"))
        services = item.get("services") or {}
        fio = _text(item.get("fio"))
        if not action and not services:
            item["status"] = "empty_action"
            matched.append(item)
            continue
        if not fio and not phone_key(item["contacts"]) and not emails_of(item["contacts"]):
            item["status"] = "no_student"
            matched.append(item)
            continue
        found = []
        how = "ok"
        key = normalize_fio(fio)
        if key:
            found = list(index["by_fio"].get(key) or [])
        if not found and key:
            short = _short_fio_matches(index, key)
            if short:
                found = short
                how = "ok_short_fio"
        if not found:
            phone = phone_key(item["contacts"])
            if phone:
                found = list(index["by_phone"].get(phone) or [])
            if found:
                how = "ok_contacts"
        if not found:
            for email in emails_of(item["contacts"]):
                found = list(index["by_email"].get(email) or [])
                if found:
                    how = "ok_contacts"
                    break
        if len(found) > 1:
            picked = _pick_by_institution(found, item["institution"])
            if picked:
                found = picked
                how = "ok_institution"
        if not found:
            item["status"] = "not_found"
        elif len(found) > 1:
            item["status"] = "ambiguous"
            item["candidates"] = [
                " — ".join(part for part in (c.get("fio"), c.get("institution")) if part)
                for c in found[:5]
            ]
        else:
            item["status"] = how
            item["user_id"] = found[0].get("user_id")
            item["matched_fio"] = found[0].get("fio") or ""
            item["matched_institution"] = found[0].get("institution") or ""
        matched.append(item)
    return matched

def count_statuses(rows):
    counts = {}
    for row in rows or []:
        status = row.get("status") or "unknown"
        counts[status] = counts.get(status, 0) + 1
    return counts

def ready_rows(rows):
    return [
        row for row in rows or []
        if str(row.get("status") or "").startswith("ok")
        and row.get("user_id")
        and (_text(row.get("action")) or row.get("services"))
    ]
