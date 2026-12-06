"""Merge parsed intake into the directory and the EPD-SHEET value map."""

from __future__ import annotations

from copy import deepcopy
from datetime import date, datetime

from ..adapters.epd_sheet import (
    ETRN_REQUIRED_KEYS,
    EZZ_REQUIRED_KEYS,
    KEY_LABELS,
    KNOWN_KEYS,
    PE_REQUIRED_KEYS,
    document_check_keys,
)
from ..xsd_check import official_status
from .common import compact_edo, digits, edo_inn, fold, needs_ip_confirm, normalize_plate
from .directory import (
    COUNTERPARTY_COLUMNS,
    TRIP_FIELDS,
    clean,
    default_forwarder,
    driver_key,
    ensure_short_name,
    load_directory,
    match_driver,
    match_party,
    merge_record,
)
from .xlsm_fill import fill_template

_ROLES = ("client", "forwarder", "shipper", "consignee", "carrier")
_ROLE_LABELS = {
    "client": "Заказчик",
    "forwarder": "Экспедитор",
    "shipper": "Грузоотправитель",
    "consignee": "Грузополучатель",
    "carrier": "Перевозчик",
    "driver": "Водитель",
}
_PARTY_SUFFIXES = {
    "type", "name", "inn", "kpp", "ogrn", "address", "index", "region_code", "phone", "email",
    "contact_person", "edo_id", "signatory_fio", "signatory_position", "signatory_basis",
}
_DRIVER_FIELDS = (
    "last_name", "first_name", "middle_name", "phone",
    "passport_series", "passport_number", "passport_issued_by", "passport_issued_date",
    "license_series", "license_number", "license_date",
)
_VEHICLE_FIELDS = {
    "make": "vehicle.make",
    "body_type": "vehicle.body_type",
    "plate": "vehicle.plate",
    "ownership": "vehicle.ownership",
    "capacity_t": "vehicle.capacity_t",
    "volume_m3": "vehicle.volume_m3",
    "sts": "vehicle.sts",
}
_TRAILER_FIELDS = {
    "trailer_plate": "trailer.plate",
    "trailer_type": "trailer.type",
    "trailer_ownership": "trailer.ownership",
}
_DOCUMENTS = (
    ("pe1", "ПЭ", PE_REQUIRED_KEYS),
    ("ezz", "ЭЗЗ", EZZ_REQUIRED_KEYS),
    ("etrn", "ЭТрН", ETRN_REQUIRED_KEYS),
)


def prepare(payload: dict, directory: dict | None = None, *, use_profile: bool = True) -> dict:
    directory = deepcopy(directory if directory is not None else load_directory())
    warnings = list(payload.get("notices") or [])
    parties = directory.setdefault("counterparties", [])
    drivers = directory.setdefault("drivers", [])
    edited = payload.get("edited_fields") or {}
    incoming_parties = payload.get("parties") or {}

    resolved = {}
    matches = {}
    for role in _ROLES:
        incoming = dict(incoming_parties.get(role) or {})
        if role == "forwarder" and use_profile and not incoming.get("inn") and not incoming.get("name"):
            incoming = default_forwarder(parties)
        if role == "shipper" and not incoming.get("inn") and not incoming.get("name"):
            incoming = dict(incoming_parties.get("client") or resolved.get("client") or {})
            incoming.pop("short_name", None)
        _detach_mismatched_edo(role, incoming, warnings)
        if not incoming.get("name") and not incoming.get("inn"):
            matches[role] = _match_info("empty", "не указан", "", [])
            resolved[role] = {}
            continue
        found, how = match_party(incoming, parties)
        force = set(edited.get(role) or [])
        warnings.extend(_diff_warnings(role, found, incoming, force))
        if found is None:
            record = merge_record({}, incoming, force)
            record["short_name"] = ensure_short_name(record, parties)
            if not clean(record.get("note")):
                record["note"] = _origin_note(record)
            parties.append(record)
            matches[role] = _match_info("new", "новый — будет добавлен", "", [])
            matches[role]["short_name"] = record["short_name"]
        else:
            locked = [key for key, value in found.items() if clean(value)]
            merged = merge_record(found, incoming, force)
            merged["short_name"] = found.get("short_name") or ensure_short_name(merged, parties)
            found.clear()
            found.update(merged)
            record = found
            matches[role] = _match_info("found", "найден в справочнике", how, locked)
            matches[role]["short_name"] = record["short_name"]
        resolved[role] = record

    driver_in = dict(payload.get("driver") or {})
    if driver_in.get("plate"):
        plate, plate_warnings = normalize_plate(driver_in.get("plate") or "")
        driver_in["plate"] = plate
        for message in plate_warnings:
            if message not in warnings:
                warnings.append(message)
    driver_record = {}
    driver_match = _match_info("empty", "не указан", "", [])
    if driver_in.get("last_name") or driver_in.get("plate") or driver_in.get("key"):
        found, how = match_driver(driver_in, drivers)
        force = set(edited.get("driver") or [])
        warnings.extend(_diff_warnings("driver", found, driver_in, force))
        if found is None:
            driver_record = merge_record({}, driver_in, force)
            driver_record["key"] = clean(driver_record.get("key")) or driver_key(driver_record)
            if not clean(driver_record.get("note")):
                driver_record["note"] = "Добавлено из карточки водителя"
            drivers.append(driver_record)
            driver_match = _match_info("new", "новый — будет добавлен", "", [])
            driver_match["key"] = driver_record["key"]
        else:
            locked = [key for key, value in found.items() if clean(value)]
            merged = merge_record(found, driver_in, force)
            merged["key"] = found.get("key") or driver_key(merged)
            found.clear()
            found.update(merged)
            driver_record = found
            driver_match = _match_info("found", "найден в справочнике", how, locked)
            driver_match["key"] = driver_record["key"]

    values = {}
    shipment = dict(payload.get("shipment") or {})
    for key, value in shipment.items():
        if value not in (None, ""):
            values[key] = value
    values["doc.number"] = clean(payload.get("doc_number") or shipment.get("doc.number"))
    values["doc.date"] = clean(payload.get("doc_date") or shipment.get("doc.date") or payload.get("order_date"))
    if payload.get("client_rate") not in (None, ""):
        values["rate.amount"] = payload.get("client_rate")
    if payload.get("vat_percent") not in (None, ""):
        values["rate.vat_percent"] = payload.get("vat_percent")
    if payload.get("accompanying_documents") is not None:
        values["cargo.documents"] = payload.get("accompanying_documents") or ""
    for role in _ROLES:
        record = resolved.get(role) or {}
        values[f"sel.{role}"] = record.get("short_name") or ""
    values["sel.driver"] = driver_record.get("key") or ""

    projected = _project(values, resolved, driver_record)
    checks = _checks(projected, payload, resolved, driver_record)
    return {
        "warnings": warnings,
        "matches": matches,
        "driver_match": driver_match,
        "checks": checks,
        "missing": _missing(checks),
        "values": {key: _jsonable(value) for key, value in values.items()},
        "projected": {key: _jsonable(value) for key, value in projected.items() if _jsonable(value) not in ("", None)},
        "parties": {role: _public_party(record) for role, record in resolved.items()},
        "driver": _public_party(driver_record),
        "directory": directory,
        "carrier_rate": payload.get("carrier_rate"),
    }


def render_xlsm(payload: dict, directory: dict | None = None, *, use_profile: bool = True) -> tuple[dict, bytes]:
    prepared = prepare(payload, directory, use_profile=use_profile)
    parties, drivers = trip_records(prepared)
    blob = fill_template({
        "values": prepared["values"],
        "parties": parties,
        "drivers": drivers,
        "carrier_rate": prepared.get("carrier_rate"),
        "drop_texts": texts_outside_trip(prepared, parties, drivers),
    })
    return prepared, blob


def texts_outside_trip(prepared: dict, parties: list[dict], drivers: list[dict]) -> list[str]:
    keep = _record_texts(parties) | _record_texts(drivers) | _record_texts([prepared.get("values") or {}])
    foreign = []
    seen = set()
    pools = []
    directory = prepared.get("directory") or {}
    pools.append(directory.get("counterparties") or [])
    pools.append(directory.get("drivers") or [])
    try:
        from .directory import read_directory_workbook

        baked = read_directory_workbook()
        pools.append(baked.get("counterparties") or [])
        pools.append(baked.get("drivers") or [])
    except Exception:
        pass
    for pool in pools:
        for record in pool:
            if not isinstance(record, dict):
                continue
            for value in record.values():
                text = clean(value)
                if not text or text in keep or text in seen or len(text) < 4:
                    continue
                seen.add(text)
                foreign.append(text)
    return foreign


def _record_texts(records: list[dict]) -> set[str]:
    found = set()
    for record in records:
        for value in (record or {}).values():
            text = clean(value)
            if text:
                found.add(text)
    return found


def trip_records(prepared: dict) -> tuple[list[dict], list[dict]]:
    """Parties and the driver of this trip. The rest of the directory stays out of the file."""
    parties = []
    seen = set()
    for role in _ROLES:
        record = dict((prepared.get("parties") or {}).get(role) or {})
        if not clean(record.get("name")) and not clean(record.get("inn")) and not clean(record.get("short_name")):
            continue
        identity = clean(record.get("short_name")) or clean(record.get("inn")) or role
        if identity in seen:
            continue
        seen.add(identity)
        parties.append(record)
    driver = dict(prepared.get("driver") or {})
    drivers = []
    if clean(driver.get("last_name")) or clean(driver.get("plate")) or clean(driver.get("key")):
        drivers.append(driver)
    return parties, drivers


def _project(values: dict, parties: dict, driver: dict) -> dict:
    projected = {}
    for key, value in values.items():
        if key.startswith("sel."):
            continue
        if key in KNOWN_KEYS:
            projected[key] = value
    for role, record in parties.items():
        if not record:
            continue
        for _letter, field in COUNTERPARTY_COLUMNS:
            if field == "address_actual":
                target = "forwarder.address_egrul" if role == "forwarder" else ""
            elif field in _PARTY_SUFFIXES:
                target = f"{role}.{field}"
            else:
                target = ""
            if target in KNOWN_KEYS:
                projected[target] = record.get(field) or ""
    for field in _DRIVER_FIELDS:
        target = f"driver.{field}"
        if target in KNOWN_KEYS:
            projected[target] = driver.get(field) or ""
    for field, target in _VEHICLE_FIELDS.items():
        if target in KNOWN_KEYS:
            projected[target] = driver.get(field) or ""
    for field, target in _TRAILER_FIELDS.items():
        if target in KNOWN_KEYS:
            projected[target] = driver.get(field) or ""
    return projected


_CHECK_LABELS = {
    "cargo.weight_net_kg": "Нетто",
    "client.type": "Тип заказчика",
    "forwarder.type": "Тип экспедитора",
    "shipper.type": "Тип грузоотправителя",
    "consignee.type": "Тип грузополучателя",
    "carrier.type": "Тип перевозчика",
    "unload.address": "Адрес выгрузки",
    "unload.time_from": "Окно выгрузки",
    "contract.number": "Договор ТЭО",
    "contract.date": "Дата договора ТЭО",
    "client.signatory_fio": "Подписант",
}
_DRIVER_SOURCE_FIELDS = {
    "vehicle.make": "make",
    "vehicle.body_type": "body_type",
    "vehicle.plate": "plate",
    "vehicle.ownership": "ownership",
    "vehicle.capacity_t": "capacity_t",
    "vehicle.volume_m3": "volume_m3",
    "vehicle.sts": "sts",
    "trailer.plate": "trailer_plate",
    "trailer.type": "trailer_type",
    "trailer.ownership": "trailer_ownership",
}


def _checks(projected: dict, payload: dict, parties: dict, driver: dict) -> dict:
    result = {}
    for code, title, _keys in _DOCUMENTS:
        rows = []
        for key in document_check_keys(code):
            value = projected.get(key)
            filled = bool(clean(value))
            rows.append({
                "key": key,
                "label": _CHECK_LABELS.get(key, KEY_LABELS.get(key, key)),
                "state": "ok" if filled else "missing",
                "source": _field_source(key, value, payload, parties, driver),
            })
        for role, record in parties.items():
            if not needs_ip_confirm(
                (record or {}).get("name") or "",
                (record or {}).get("inn") or "",
                (record or {}).get("type") or "",
            ):
                continue
            key = f"{role}.type"
            rows.append({
                "key": key,
                "label": _CHECK_LABELS.get(key, "Тип"),
                "state": "confirm",
                "source": "подтвердите ИП",
            })
        if code == "pe1":
            window = _field_source("unload.time_from", projected.get("unload.time_from"), payload, parties, driver)
            if clean(projected.get("unload.time_from")) or clean(projected.get("unload.time_to")):
                rows.append({
                    "key": "unload.time_from",
                    "label": _CHECK_LABELS["unload.time_from"],
                    "state": "ok",
                    "source": window,
                })
        schema = official_status(code)
        if schema["available"]:
            rows.append({
                "key": "",
                "label": "Официальная схема",
                "state": "schema",
                "source": f"файл {schema['filename']} применяется при скачивании",
            })
        else:
            rows.append({
                "key": "",
                "label": "Официальная схема",
                "state": "schema",
                "source": f"файл {schema['filename']} не получен, это не проверка XSD",
            })
        blocking = [row for row in rows if row["state"] in {"missing", "confirm"}]
        if schema["available"]:
            blocking.append({"state": "schema"})
        result[code] = {"title": title, "ready": not blocking, "rows": rows}
    return result


def _missing(checks: dict) -> dict:
    result = {}
    for code, block in checks.items():
        fields = [
            {"key": row["key"], "label": row["label"]}
            for row in block["rows"]
            if row["state"] in {"missing", "confirm"} and row.get("key")
        ]
        result[code] = {"title": block["title"], "fields": fields, "ready": block["ready"]}
    return result


def _field_source(key: str, value, payload: dict, parties: dict, driver: dict) -> str:
    if not clean(value):
        return "не найдено в заявке"
    shipment = payload.get("shipment") or {}
    if clean(shipment.get(key)):
        return "взят из заявки"
    if key == "doc.number" and clean(payload.get("doc_number")):
        return "взят из заявки"
    if key == "doc.date" and clean(payload.get("doc_date")):
        return "взят из заявки"
    role, _, field = key.partition(".")
    if role == "driver" or key in _DRIVER_SOURCE_FIELDS:
        incoming = payload.get("driver") or {}
        incoming_field = _DRIVER_SOURCE_FIELDS.get(key, field)
        if clean(incoming.get(incoming_field)):
            return "взят из карточки водителя"
        return "из справочника"
    if role in _ROLES:
        incoming = (payload.get("parties") or {}).get(role) or {}
        if clean(incoming.get(field)):
            if role == "carrier":
                return "взят из карточки перевозчика"
            return "взят из заявки"
        if parties.get(role):
            return "из справочника"
    return "взят из заявки"


def _diff_warnings(role: str, existing: dict | None, incoming: dict, force: set[str]) -> list[str]:
    label = _ROLE_LABELS.get(role, role)
    warnings = []
    trip_role = role in {"shipper", "consignee"}
    if existing is None:
        if trip_role and clean(incoming.get("contact_person")):
            warnings.append(
                f"{label}: контакт из заявки складской, на этот рейс. "
                "В справочнике контакта не было, он записан — проверьте, что это не единственный контакт компании."
            )
        return warnings
    comparable = ("name", "address", "inn", "kpp", "ogrn", "edo_id", "bank_account", "phone", "contact_person")
    for field in comparable:
        old = clean(existing.get(field))
        new = clean(incoming.get(field))
        if not old or not new or fold(old) == fold(new) or field in force:
            continue
        if trip_role and field in TRIP_FIELDS:
            warnings.append(
                f"{label}: складской контакт из заявки не заменяет уже заполненное поле справочника."
            )
            continue
        warnings.append(
            f"{label}: поле «{field}» в справочнике уже заполнено и не перезаписано."
        )
    if trip_role and clean(incoming.get("contact_person")) and not clean(existing.get("contact_person")):
        warnings.append(
            f"{label}: складской контакт из заявки записан в пустое поле справочника. Проверьте его."
        )
    return warnings


def _detach_mismatched_edo(role: str, incoming: dict, warnings: list[str]) -> None:
    code = compact_edo(incoming.get("edo_id") or "")
    if not code:
        return
    embedded = edo_inn(code)
    inn = digits(incoming.get("inn"))
    if embedded and inn and embedded != inn:
        warnings.append(
            f"{_ROLE_LABELS.get(role, role)}: идентификатор ЭДО не записан, "
            f"ИНН в идентификаторе ({embedded}) не совпадает с ИНН {inn}."
        )
        incoming["edo_id"] = ""
    else:
        incoming["edo_id"] = code


def _origin_note(record: dict) -> str:
    ati = clean(record.get("ati_code"))
    base = "Добавлено из входящих документов"
    if ati:
        return f"{base}. Код АТИ: {ati}"
    return base


def _match_info(status: str, label: str, matched_by: str, locked: list) -> dict:
    return {
        "status": status,
        "label": label,
        "matched_by": matched_by,
        "locked_fields": list(locked),
    }


def _public_party(record: dict) -> dict:
    return {key: _jsonable(value) for key, value in (record or {}).items()}


def _jsonable(value):
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return value
