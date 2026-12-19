"""Build the trip card from the order, the carrier card, the driver card, and the directory.

The directory itself is not changed here. A trip edit stays on the trip.
"""

from __future__ import annotations

import re
from copy import deepcopy
from datetime import date, datetime

from ..adapters.epd_sheet import (
    ETRN_REQUIRED_KEYS,
    EZZ_REQUIRED_KEYS,
    KEY_LABELS,
    KNOWN_KEYS,
    PE_REQUIRED_KEYS,
    describe_key,
    document_check_keys,
)
from ..xsd_check import official_status
from .common import apply_edo_kpp, compact_edo, digits, edo_inn, fold, needs_ip_confirm, normalize_plate, parse_iso_date
from ..defaults import VEHICLE_RULE_KEYS, apply_to_values, rules_enabled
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
    "model": "vehicle.model",
    "vin": "vehicle.vin",
    "color": "vehicle.color",
    "body_type": "vehicle.body_type",
    "plate": "vehicle.plate",
    "ownership": "vehicle.ownership",
    "capacity_t": "vehicle.capacity_t",
    "volume_m3": "vehicle.volume_m3",
    "sts": "vehicle.sts",
    "kind": "vehicle.kind",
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
_SOURCE_DEFAULT = "значение по умолчанию"
_SOURCE_RULE = "правило компании для ТС"


def prepare(
    payload: dict,
    directory: dict | None = None,
    *,
    use_profile: bool = True,
    saved: dict | None = None,
) -> dict:
    directory = deepcopy(directory if directory is not None else load_directory())
    warnings = list(payload.get("notices") or [])
    parties = directory.setdefault("counterparties", [])
    drivers = directory.setdefault("drivers", [])
    edited = payload.get("edited_fields") or {}
    incoming_parties = payload.get("parties") or {}

    resolved = {}
    originals = {}
    matches = {}
    for role in _ROLES:
        incoming = dict(incoming_parties.get(role) or {})
        if role == "forwarder" and use_profile and not incoming.get("inn") and not incoming.get("name"):
            incoming = default_forwarder(parties)
        if role == "shipper" and not incoming.get("inn") and not incoming.get("name"):
            incoming = dict(incoming_parties.get("client") or resolved.get("client") or {})
            incoming.pop("short_name", None)
            if incoming.get("inn") or incoming.get("name"):
                note = "Грузоотправитель не указан — подставлен заказчик, проверьте"
                if note not in warnings:
                    warnings.append(note)
        _detach_mismatched_edo(role, incoming, warnings)
        apply_edo_kpp(incoming, warnings, label=_ROLE_LABELS.get(role, role))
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
            matches[role] = _match_info("new", "только в этом рейсе", "", [])
            matches[role]["short_name"] = record["short_name"]
        else:
            locked = [key for key, value in found.items() if clean(value)]
            record = merge_record(dict(found), incoming, force)
            record["short_name"] = found.get("short_name") or ensure_short_name(record, parties)
            _prefer_imported_conflicts(record, found, incoming)
            _overlay_trip_fields(record, incoming, role)
            matches[role] = _match_info("found", "найден в справочнике", how, locked)
            matches[role]["short_name"] = record["short_name"]
            originals[role] = dict(found)
        if role == "forwarder" and use_profile and record:
            _overlay_profile_record(record, force)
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
                driver_record["note"] = "Только в этом рейсе, из карточки водителя"
            driver_match = _match_info("new", "только в этом рейсе", "", [])
            driver_match["key"] = driver_record["key"]
        else:
            locked = [key for key, value in found.items() if clean(value)]
            driver_record = merge_record(dict(found), driver_in, force)
            driver_record["key"] = found.get("key") or driver_key(driver_record)
            originals["driver"] = dict(found)
            driver_match = _match_info("found", "найден в справочнике", how, locked)
            driver_match["key"] = driver_record["key"]

    values = {}
    shipment = dict(payload.get("shipment") or {})
    if "kind" not in driver_in and shipment.get("vehicle.kind") not in (None, ""):
        driver_record["kind"] = shipment["vehicle.kind"]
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
    client = resolved.get("client") or {}
    provided = payload.get("shipment") or {}
    if "contract.number" not in provided and not clean(values.get("contract.number")):
        if clean(client.get("contract_number")):
            values["contract.number"] = clean(client["contract_number"])
    order_contract_date = parse_iso_date(values.get("contract.date") or "")
    directory_contract_date = parse_iso_date(client.get("contract_date") or "")
    if order_contract_date and directory_contract_date and order_contract_date != directory_contract_date:
        note = (
            f"Дата договора ТЭО в заявке {order_contract_date.strftime('%d.%m.%Y')} "
            f"отличается от справочника {directory_contract_date.strftime('%d.%m.%Y')}. "
            "В УФЗ записана дата из заявки, проверьте."
        )
        if note not in warnings:
            warnings.append(note)
    if "contract.date" not in provided and not clean(values.get("contract.date")):
        if clean(client.get("contract_date")):
            values["contract.date"] = clean(client["contract_date"])
    for role in _ROLES:
        record = resolved.get(role) or {}
        values[f"sel.{role}"] = record.get("short_name") or ""
    values["sel.driver"] = driver_record.get("key") or ""

    projected = _project(values, resolved, driver_record)
    company = saved or {}
    rules = rules_enabled(company) if saved else False
    filled = apply_to_values(projected, company, vehicle_rules=rules)
    defaulted = set()
    ruled = set()
    for key, value in filled.items():
        if not clean(value) or clean(projected.get(key)):
            continue
        if key in VEHICLE_RULE_KEYS and not clean(company.get(key)):
            ruled.add(key)
        else:
            defaulted.add(key)
    projected = filled
    # Warn if ownership=1 is set while vehicle data mentions lease/rent (#46)
    if str(projected.get("vehicle.ownership") or "").strip() == "1":
        lease_blob = " ".join(
            clean(driver_record.get(k))
            for k in ("lease_name", "lease_number", "owner_name", "note")
        ) + " " + clean(projected.get("vehicle.lease_name"))
        if re.search(r"аренд|лизинг|субаренд", lease_blob, re.IGNORECASE):
            note = (
                "Для ТС указан тип владения «1» (собственность), но в данных ТС есть признаки аренды/лизинга. "
                "Проверьте «Тип владения ТС» и основание владения."
            )
            if note not in warnings:
                warnings.append(note)
    for field, target in _VEHICLE_FIELDS.items():
        if target in defaulted or target in ruled:
            driver_record[field] = projected[target]
    for role in _ROLES:
        record = resolved.get(role)
        if not record:
            continue
        for field in _PARTY_SUFFIXES:
            key = f"{role}.{field}"
            if key in defaulted or key in ruled:
                record[field] = projected[key]
    for key in defaulted | ruled:
        if not clean(values.get(key)):
            values[key] = projected[key]
    edited_keys = _edited_keys(payload, edited)
    checks = _checks(projected, payload, resolved, driver_record, edited_keys, defaulted, ruled)
    sources = _sources(projected, payload, resolved, driver_record, edited_keys, defaulted, ruled)
    decisions = _decisions(projected, payload, originals)
    return {
        "warnings": warnings,
        "matches": matches,
        "driver_match": driver_match,
        "checks": checks,
        "decisions": decisions,
        "sources": sources,
        "missing": _missing(checks),
        "values": {key: _jsonable(value) for key, value in values.items()},
        "projected": {key: _jsonable(value) for key, value in projected.items() if _jsonable(value) not in ("", None)},
        "parties": {role: _public_party(record) for role, record in resolved.items()},
        "driver": _public_party(driver_record),
        "directory": directory,
        "carrier_rate": payload.get("carrier_rate"),
    }


def render_xlsm(
    payload: dict,
    directory: dict | None = None,
    *,
    use_profile: bool = True,
    saved: dict | None = None,
    letter_profile: dict | None = None,
) -> tuple[dict, bytes]:
    prepared = prepare(payload, directory, use_profile=use_profile, saved=saved)
    parties, drivers = trip_records(prepared)
    blob = fill_template({
        "values": prepared["values"],
        "parties": parties,
        "drivers": drivers,
        "carrier_rate": prepared.get("carrier_rate"),
        "trip_literals": trip_contact_literals(prepared),
        "drop_texts": texts_outside_trip(prepared, parties, drivers),
        "letter_profile": letter_profile,
    })
    return prepared, blob


TRIP_CONTACT_KEYS = (
    "shipper.contact_person",
    "shipper.phone",
    "consignee.contact_person",
    "consignee.phone",
)


def trip_contact_literals(prepared: dict) -> dict:
    """Contact and phone of the shipper and the consignee as this trip's own values.

    «Контрагенты» holds one row per company. When the shipper is the client
    (same short name), the lookup by name would show the client's contact.
    The warehouse contact from the order goes to «ДАННЫЕ» as a literal instead.
    """
    literals = {}
    parties = prepared.get("parties") or {}
    for key in TRIP_CONTACT_KEYS:
        role, _, field = key.partition(".")
        value = clean((parties.get(role) or {}).get(field))
        if value:
            literals[key] = value
    return literals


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
    "vehicle.kind": "kind",
    "trailer.plate": "trailer_plate",
    "trailer.type": "trailer_type",
    "trailer.ownership": "trailer_ownership",
}


_CONFLICT_FIELDS = ("name", "kpp", "ogrn", "address", "edo_id")
_SOURCE_ORDER = "заявка"
_SOURCE_DIRECTORY = "справочник"
_SOURCE_CARRIER = "карточка перевозчика"
_SOURCE_DRIVER = "данные водителя"
_SOURCE_TYPED = "введено вручную"


def _prefer_imported_conflicts(record: dict, found: dict, incoming: dict) -> None:
    """When the import and the directory disagree, the trip keeps the imported value."""
    for field in _CONFLICT_FIELDS:
        old = clean(found.get(field))
        new = clean(incoming.get(field))
        if old and new and fold(old) != fold(new):
            record[field] = incoming[field]


def _overlay_profile_record(record: dict, force: set[str]) -> None:
    """Fill forwarder fields from the server company profile whenever the INN matches."""
    from ..company import company_profile

    profile = company_profile()
    if not profile:
        return
    profile_inn = digits(profile.get("inn"))
    if not profile_inn or profile_inn != digits(record.get("inn")):
        return
    for field in ("kpp", "ogrn", "ati_code", "signatory_fio", "signatory_position", "signatory_basis"):
        if field in force:
            continue
        value = clean(profile.get(field))
        if value:
            record[field] = value


def _overlay_trip_fields(record: dict, incoming: dict, role: str) -> None:
    """A warehouse phone stays on this trip and is not a directory field."""
    if role not in {"shipper", "consignee"}:
        return
    for field in TRIP_FIELDS:
        if clean(incoming.get(field)):
            record[field] = incoming[field]


def _edited_keys(payload: dict, edited: dict) -> set[str]:
    keys = set()
    for item in payload.get("edited_keys") or []:
        code = clean(item)
        if code:
            keys.add(code)
    for role, fields in (edited or {}).items():
        for field in fields or []:
            if role == "driver":
                inverse = {value: key for key, value in _DRIVER_SOURCE_FIELDS.items()}
                keys.add(inverse.get(field, f"driver.{field}"))
            else:
                keys.add(f"{role}.{field}")
    return keys


def _excerpt(payload: dict, key: str, fallback) -> str:
    provided = ((payload.get("excerpts") or {}).get(key) or "")
    text = clean(provided) or clean(fallback)
    text = " ".join(text.split())
    if len(text) > 160:
        text = text[:157].rstrip() + "…"
    return text


def _checks(
    projected: dict,
    payload: dict,
    parties: dict,
    driver: dict,
    edited_keys: set[str] | None = None,
    defaulted: set[str] | None = None,
    ruled: set[str] | None = None,
) -> dict:
    from ..company_rules import fill_check_values

    result = {}
    for code, title, _keys in _DOCUMENTS:
        view = fill_check_values(projected)
        rows = []
        for key in document_check_keys(code, view):
            value = view.get(key)
            filled = bool(clean(value))
            if filled and not clean(projected.get(key)):
                source = "правило компании"
            else:
                source = _field_source(key, value, payload, parties, driver, edited_keys, defaulted, ruled)
            place = describe_key(key, {key: _CHECK_LABELS.get(key, "")})
            rows.append({
                "key": key,
                "label": place["label"],
                "section": place["section"],
                "state": "ok" if filled else "missing",
                "source": source,
                "excerpt": _excerpt(payload, key, value),
            })
        for role, record in parties.items():
            if not needs_ip_confirm(
                (record or {}).get("name") or "",
                (record or {}).get("inn") or "",
                (record or {}).get("type") or "",
            ):
                continue
            key = f"{role}.type"
            place = describe_key(key, {key: _CHECK_LABELS.get(key, "Тип")})
            rows.append({
                "key": key,
                "label": place["label"],
                "section": place["section"],
                "state": "confirm",
                "source": "подтвердите ИП",
            })
        if code == "pe1":
            window = _field_source(
                "unload.time_from", projected.get("unload.time_from"), payload, parties, driver, edited_keys, defaulted, ruled
            )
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
        result[code] = {"title": title, "ready": not blocking, "rows": rows}
    return result


def _missing(checks: dict) -> dict:
    result = {}
    for code, block in checks.items():
        fields = [
            {"key": row["key"], "label": row["label"], "section": row.get("section") or ""}
            for row in block["rows"]
            if row["state"] in {"missing", "confirm"} and row.get("key")
        ]
        result[code] = {"title": block["title"], "fields": fields, "ready": block["ready"]}
    return result


def _field_source(
    key: str,
    value,
    payload: dict,
    parties: dict,
    driver: dict,
    edited_keys: set[str] | None = None,
    defaulted: set[str] | None = None,
    ruled: set[str] | None = None,
) -> str:
    if key in (edited_keys or set()) and clean(value):
        return _SOURCE_TYPED
    if key in (ruled or set()) and clean(value):
        return _SOURCE_RULE
    if key in (defaulted or set()) and clean(value):
        return _SOURCE_DEFAULT
    if not clean(value):
        return "не найдено в заявке"
    shipment = payload.get("shipment") or {}
    if clean(shipment.get(key)):
        return _SOURCE_ORDER
    if key == "doc.number" and clean(payload.get("doc_number")):
        return _SOURCE_ORDER
    if key == "doc.date" and clean(payload.get("doc_date") or payload.get("order_date")):
        return _SOURCE_ORDER
    if key == "rate.amount" and payload.get("client_rate") not in (None, ""):
        return _SOURCE_ORDER
    role, _, field = key.partition(".")
    if role == "driver" or key in _DRIVER_SOURCE_FIELDS:
        incoming = payload.get("driver") or {}
        incoming_field = _DRIVER_SOURCE_FIELDS.get(key, field)
        if clean(incoming.get(incoming_field)):
            return _SOURCE_DRIVER
        return _SOURCE_DIRECTORY
    if role in _ROLES:
        incoming = (payload.get("parties") or {}).get(role) or {}
        if clean(incoming.get(field)):
            if role == "carrier":
                return _SOURCE_CARRIER
            return _SOURCE_ORDER
        if parties.get(role):
            return _SOURCE_DIRECTORY
    return _SOURCE_ORDER


def _sources(
    projected: dict,
    payload: dict,
    parties: dict,
    driver: dict,
    edited_keys: set[str],
    defaulted: set[str] | None = None,
    ruled: set[str] | None = None,
) -> dict:
    found = {}
    for key, value in projected.items():
        if key.startswith("sel.") or key.startswith("meta."):
            continue
        found[key] = {
            "source": _field_source(key, value, payload, parties, driver, edited_keys, defaulted, ruled),
            "excerpt": _excerpt(payload, key, value),
        }
    return found


def _kg(value) -> str:
    try:
        number = float(str(value).replace(",", ".").replace(" ", ""))
    except (TypeError, ValueError):
        return clean(value)
    if number.is_integer():
        return str(int(number))
    return str(number)


def _decisions(projected: dict, payload: dict, originals: dict) -> list[dict]:
    """Only the places a person has to choose. Each item jumps to one field."""
    items = []
    shipment = payload.get("shipment") or {}
    warehouse = clean(shipment.get("unload.address") or projected.get("unload.address"))
    legal = clean((originals.get("consignee") or {}).get("address"))
    if warehouse and legal and fold(warehouse) != fold(legal):
        items.append({
            "key": "unload.address",
            "title": "Выгрузка — адрес склада из заявки",
            "detail": "Адрес склада из заявки и юридический адрес из справочника различаются. В рейс записан адрес склада.",
            "choices": [
                {"value": warehouse, "source": _SOURCE_ORDER},
                {"value": legal, "source": _SOURCE_DIRECTORY},
            ],
        })
    gross = projected.get("cargo.weight_gross_kg")
    if clean(gross) and not clean(projected.get("cargo.weight_net_kg")):
        items.append({
            "key": "cargo.weight_net_kg",
            "title": f"Брутто — {_kg(gross)} кг из заявки. Укажите нетто для ПЭ",
            "detail": "Нетто не копируется из брутто.",
            "choices": [],
        })
    incoming_parties = payload.get("parties") or {}
    for role, original in originals.items():
        if role == "driver" or not isinstance(original, dict):
            continue
        incoming = incoming_parties.get(role) or {}
        label = _ROLE_LABELS.get(role, role)
        incoming_source = _SOURCE_CARRIER if role == "carrier" else _SOURCE_ORDER
        for field in _CONFLICT_FIELDS:
            old = clean(original.get(field))
            new = clean(incoming.get(field))
            if not old or not new or fold(old) == fold(new):
                continue
            if field in TRIP_FIELDS:
                continue
            items.append({
                "key": f"{role}.{field}",
                "title": f"{label}: разные значения {field}",
                "detail": "Выберите значение для этого рейса. Справочник от этого не меняется.",
                "choices": [
                    {"value": new, "source": incoming_source},
                    {"value": old, "source": _SOURCE_DIRECTORY},
                ],
            })
    for role in ("shipper", "consignee"):
        original = originals.get(role) or {}
        incoming = incoming_parties.get(role) or {}
        for field in TRIP_FIELDS:
            old = clean(original.get(field))
            new = clean(incoming.get(field))
            if old and new and fold(old) != fold(new):
                label = _ROLE_LABELS.get(role, role)
                title = "Телефон" if field == "phone" else "Контакт"
                items.append({
                    "key": f"{role}.{field}",
                    "title": f"{label}: {title.lower()} из заявки, только для этого рейса",
                    "detail": "Этот номер не становится телефоном контрагента в справочнике.",
                    "choices": [
                        {"value": new, "source": _SOURCE_ORDER},
                        {"value": old, "source": _SOURCE_DIRECTORY},
                    ],
                })
    return items


def _diff_warnings(role: str, existing: dict | None, incoming: dict, force: set[str]) -> list[str]:
    label = _ROLE_LABELS.get(role, role)
    warnings = []
    trip_role = role in {"shipper", "consignee"}
    if existing is None:
        if trip_role and clean(incoming.get("contact_person")):
            warnings.append(
                f"{label}: контакт из заявки складской, только на этот рейс. "
                "В справочник он не записывается."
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
                f"{label}: складской контакт из заявки относится только к этому рейсу и не меняет справочник."
            )
            continue
        warnings.append(
            f"{label}: поле «{field}» в заявке и в справочнике различается. Для рейса взято значение из заявки."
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
