"""Counterparty and driver directory.

The seed is the «Контрагенты» and «Водители_и_ТС» sheets of the universal
template. Runtime edits live in a separate JSON file so the seed stays put.
"""

from __future__ import annotations

import json
import os
import threading
from copy import deepcopy
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

from .common import digits, fold, normalize_name_key, short_party_name

_LOCK = threading.Lock()

PACKAGE_ROOT = Path(__file__).resolve().parent.parent
SEED_PATH = PACKAGE_ROOT / "data" / "seed_directory.json"
TEMPLATE_PATH = PACKAGE_ROOT / "templates" / "UFZ_2027_universal_v2.xlsm"
DEFAULT_STORE_PATH = PACKAGE_ROOT / "data" / "directory_store.json"

COUNTERPARTY_COLUMNS = (
    ("A", "short_name"),
    ("B", "type"),
    ("C", "name"),
    ("D", "name_en"),
    ("E", "inn"),
    ("F", "kpp"),
    ("G", "ogrn"),
    ("H", "address"),
    ("I", "index"),
    ("J", "region_code"),
    ("K", "address_actual"),
    ("L", "phone"),
    ("M", "email"),
    ("N", "contact_person"),
    ("O", "edo_id"),
    ("P", "bank_account"),
    ("Q", "bank_name"),
    ("R", "bank_bik"),
    ("S", "bank_corr"),
    ("T", "signatory_fio"),
    ("U", "signatory_short"),
    ("V", "signatory_position"),
    ("W", "signatory_basis"),
    ("X", "note"),
    ("Y", "ati_code"),
)
DRIVER_COLUMNS = (
    ("A", "key"),
    ("B", "last_name"),
    ("C", "first_name"),
    ("D", "middle_name"),
    ("E", "phone"),
    ("F", "passport_series"),
    ("G", "passport_number"),
    ("H", "passport_issued_by"),
    ("I", "passport_issued_date"),
    ("J", "passport_dept_code"),
    ("K", "license_series"),
    ("L", "license_number"),
    ("M", "license_date"),
    ("N", "make"),
    ("O", "body_type"),
    ("P", "plate"),
    ("Q", "sts"),
    ("R", "ownership"),
    ("S", "capacity_t"),
    ("T", "volume_m3"),
    ("U", "trailer_make"),
    ("V", "trailer_plate"),
    ("W", "trailer_type"),
    ("X", "trailer_sts"),
    ("Y", "trailer_ownership"),
    ("Z", "note"),
)
DATE_FIELDS = {"passport_issued_date", "license_date"}
NUMBER_FIELDS = {"capacity_t", "volume_m3"}

# Warehouse contacts from a client order must not replace a legal contact.
TRIP_FIELDS = {"contact_person", "phone"}


def store_path() -> Path:
    """Directory file. ``EPD_DIRECTORY_PATH`` wins; otherwise a writable ``/data`` volume.

    The package file next to the code does not survive a container redeploy.
    ``/data`` is the volume that does. Tests point the env var at a temp file.
    """
    raw = (os.environ.get("EPD_DIRECTORY_PATH") or "").strip()
    if raw:
        return Path(raw)
    volume = Path("/data")
    if volume.is_dir() and os.access(volume, os.W_OK):
        return volume / "directory.json"
    return DEFAULT_STORE_PATH


def load_directory() -> dict:
    path = store_path()
    with _LOCK:
        if path.exists():
            return json.loads(path.read_text(encoding="utf-8"))
        return json.loads(SEED_PATH.read_text(encoding="utf-8"))


# Legal directory columns. A warehouse phone and a one-off contact are not among them.
UPDATE_FIELDS = frozenset({
    "name", "short_name", "type", "inn", "kpp", "ogrn", "address", "index",
    "edo_id", "signatory_fio", "signatory_position", "signatory_basis",
    "bank_name", "bank_bik", "bank_account", "bank_corr", "email",
    "contract_number", "contract_date", "ati_code",
})


def update_counterparty(directory: dict, inn: str, name: str, fields: dict) -> dict:
    """Write legal fields the user explicitly sent. Trip phone and contact are skipped."""
    skipped = []
    allowed = {}
    for key, value in (fields or {}).items():
        if key in TRIP_FIELDS or key not in UPDATE_FIELDS:
            skipped.append(key)
            continue
        text = clean(value)
        if text:
            allowed[key] = text
    raw_inn = clean(inn or allowed.get("inn"))
    target_inn = digits(raw_inn)
    parties = directory.setdefault("counterparties", [])
    found = None
    for item in parties:
        if target_inn and digits(item.get("inn")) == target_inn:
            found = item
            break
        if raw_inn and clean(item.get("inn")) == raw_inn:
            found = item
            break
    created = found is None
    if found is None:
        if not allowed.get("name") or not raw_inn:
            raise ValueError("Чтобы добавить контрагента, нужны наименование и ИНН.")
        found = {"inn": raw_inn, "name": allowed["name"]}
        parties.append(found)
    written = []
    for key, value in allowed.items():
        if key in TRIP_FIELDS:
            continue
        if clean(found.get(key)) != value:
            written.append(key)
        found[key] = value
    if raw_inn:
        found["inn"] = target_inn or raw_inn
    return {
        "updated": True,
        "created": created,
        "inn": found.get("inn") or "",
        "skipped": skipped,
        "written": written,
    }


def save_directory(data: dict) -> None:
    path = store_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(data, ensure_ascii=False, indent=2)
    with _LOCK:
        path.write_text(payload, encoding="utf-8")


def read_directory_workbook(path: str | Path | None = None) -> dict:
    workbook = load_workbook(path or TEMPLATE_PATH, data_only=False, read_only=True)
    try:
        return {
            "counterparties": _read_sheet(workbook["Контрагенты"], COUNTERPARTY_COLUMNS, "short_name"),
            "drivers": _read_sheet(workbook["Водители_и_ТС"], DRIVER_COLUMNS, "key"),
        }
    finally:
        workbook.close()


def match_party(record: dict, parties: list[dict]) -> tuple[dict | None, str]:
    inn = digits(record.get("inn"))
    kpp = digits(record.get("kpp"))
    if inn:
        hits = [item for item in parties if digits(item.get("inn")) == inn]
        if kpp:
            both = [item for item in hits if digits(item.get("kpp")) == kpp]
            if both:
                return both[0], "inn_kpp"
            empty_kpp = [item for item in hits if not digits(item.get("kpp"))]
            if len(empty_kpp) == 1:
                return empty_kpp[0], "inn"
            if hits and all(digits(item.get("kpp")) and digits(item.get("kpp")) != kpp for item in hits):
                hits = []
        if len(hits) == 1:
            return hits[0], "inn"
        if len(hits) > 1:
            return hits[0], "inn"
    target = normalize_name_key(record.get("name") or record.get("short_name") or "")
    if target:
        for item in parties:
            if inn and digits(item.get("inn")) and digits(item.get("inn")) != inn:
                continue
            if normalize_name_key(item.get("name") or "") == target or normalize_name_key(item.get("short_name") or "") == target:
                return item, "name"
    return None, ""


def match_driver(record: dict, drivers: list[dict]) -> tuple[dict | None, str]:
    from .common import normalize_plate

    plate, _warnings = normalize_plate(record.get("plate") or "")
    if plate:
        for item in drivers:
            other, _ignored = normalize_plate(item.get("plate") or "")
            if other and other == plate:
                return item, "plate"
    fio = _fio_key(record)
    if fio:
        for item in drivers:
            if _fio_key(item) != fio:
                continue
            other, _ignored = normalize_plate(item.get("plate") or "")
            if plate and other and other != plate:
                continue
            return item, "fio"
    return None, ""


def merge_record(existing: dict | None, incoming: dict, overwrite: set[str] | None = None) -> dict:
    """Fill empty fields. Existing non-empty values stay unless the logist edited them."""
    merged = dict(existing or {})
    force = overwrite or set()
    for key, value in incoming.items():
        if value in (None, ""):
            continue
        if key in {"note"} and merged.get(key) and key not in force:
            continue
        if merged.get(key) not in (None, "") and key not in force:
            continue
        merged[key] = value
    return merged


def ensure_short_name(record: dict, parties: list[dict]) -> str:
    current = clean(record.get("short_name"))
    taken = {clean(item.get("short_name")) for item in parties if item is not record}
    if current and current not in taken:
        return current
    base = short_party_name(record.get("name") or current or "Контрагент")
    if base not in taken:
        return base
    suffix = digits(record.get("inn"))
    candidate = f"{base} {suffix}".strip() if suffix else base
    number = 2
    while candidate in taken:
        candidate = f"{base} {number}"
        number += 1
    return candidate


def driver_key(record: dict) -> str:
    last = clean(record.get("last_name"))
    first = clean(record.get("first_name"))
    middle = clean(record.get("middle_name"))
    initials = ""
    if first:
        initials += first[:1] + "."
    if middle:
        initials += middle[:1] + "."
    base = f"{last} {initials}".strip()
    plate = clean(record.get("plate"))
    if plate:
        return f"{base} {plate}".strip()
    return base or clean(record.get("key")) or "Водитель"


def default_forwarder(parties: list[dict]) -> dict:
    """The operator's company, or nothing. Never the first directory row."""
    from ..company import party_from_profile

    return party_from_profile(parties)


def clean(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _fio_key(record: dict) -> str:
    parts = [fold(record.get("last_name") or ""), fold(record.get("first_name") or ""), fold(record.get("middle_name") or "")]
    text = " ".join(part for part in parts if part)
    return text


def _read_sheet(worksheet, columns, key_field: str) -> list[dict]:
    records = []
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        record = {}
        for index, (_letter, field) in enumerate(columns):
            if index >= len(row):
                continue
            value = _json_value(field, row[index])
            if value not in (None, ""):
                record[field] = value
        if record.get(key_field):
            records.append(record)
    return records


def _json_value(field: str, value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if field in NUMBER_FIELDS and isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return str(value)
    return str(value).strip()


def blank_directory() -> dict:
    return deepcopy(load_directory())
