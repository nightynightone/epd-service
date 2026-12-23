"""Company defaults for fields that stay the same from trip to trip.

Saved values live in the directory JSON under ``defaults`` and survive a
redeploy when that file is on the data volume. They never include a party's
name, INN, KPP or other identity.

Four vehicle values are filled even when the company has not saved them,
because the ЭТрН and ЭЗЗ schemas require the attributes and the forwarder
does not know the carrier's vehicle: ownership «собственность» (code 1),
body type «грузовой», capacity from the cargo weight in tonnes, volume from
the cargo volume. A value typed on the trip wins, then a saved company
value, then these four.
"""

from __future__ import annotations

import re
from decimal import Decimal, ROUND_HALF_UP

from .fields import (
    AUTHORITY_LABELS,
    DOC_FUNC_LABELS,
    MASS_METHOD_LABELS,
    OWNER_MATCH_LABELS,
    OWNERSHIP_LABELS,
    REDIRECT_LABELS,
    SAME_AS_SHIPPER_LABELS,
    SIGNER_STATUS_LABELS,
    STATE_SYSTEM_LABELS,
    TRANSPORT_SIGN_LABELS,
    VEHICLE_KIND_LABELS,
    YES_NO_LABELS,
    field_place,
)
from .intake.directory import clean, load_directory, save_directory

# Identity is never a default. The whitelist is the guard.
DEFAULT_KEYS = (
    "forwarder.signatory_position",
    "shipper.signatory_position",
    "forwarder.signatory_basis",
    "forwarder.ati_code",
    "poa.number",
    "poa.date",
    "signer.authority",
    "signer.status",
    "vehicle.make",
    "vehicle.kind",
    "vehicle.ownership",
    "vehicle.lease_name",
    "vehicle.lease_number",
    "vehicle.lease_date",
    "vehicle.body_type",
    "vehicle.capacity_t",
    "vehicle.volume_m3",
    "address.country_code",
    "address.country_name",
    "contract.name",
    "doc.func",
    "doc.cargo_docs",
    "doc.operation",
    "doc.fact_title",
    "roles.notify_on_arrival",
    "roles.go_is_forwarder",
    "roles.loader_same_as_go",
    "roles.owner_same_as_go",
    "roles.redirect_party",
    "loader.position",
    "load.basis",
    "load.point_owner",
    "cargo.origin_country",
    "cargo.origin_country_name",
    "cargo.transport_sign",
    "cargo.dangerous",
    "cargo.restricted",
    "cargo.state_system",
    "cargo.has_packaging",
    "cargo.has_hs_code",
    "cargo.packaging",
    "cargo.package_code",
    "cargo.mass_method",
    "cargo.food_flag",
    "cargo.distributable",
    "cargo.divisible",
    "cargo.marking",
    "cargo.condition",
)

# Headings on the settings screen. Missing-field messages keep field_place().
_PANEL_SECTION = {
    "forwarder.signatory_position": "Экспедитор",
    "shipper.signatory_position": "Экспедитор",
    "forwarder.signatory_basis": "Экспедитор",
    "forwarder.ati_code": "Экспедитор",
    "poa.number": "Доверенность",
    "poa.date": "Доверенность",
    "signer.authority": "Подписант",
    "signer.status": "Подписант",
    "vehicle.make": "Водитель и ТС",
    "vehicle.kind": "Водитель и ТС",
    "vehicle.ownership": "Водитель и ТС",
    "vehicle.lease_name": "Водитель и ТС",
    "vehicle.lease_number": "Водитель и ТС",
    "vehicle.lease_date": "Водитель и ТС",
    "vehicle.body_type": "Водитель и ТС",
    "vehicle.capacity_t": "Водитель и ТС",
    "vehicle.volume_m3": "Водитель и ТС",
    "address.country_code": "Адрес",
    "address.country_name": "Адрес",
    "contract.name": "Договор",
    "doc.func": "Документ",
    "doc.cargo_docs": "Документ",
    "doc.operation": "Документ",
    "doc.fact_title": "Документ",
    "roles.notify_on_arrival": "Роли в перевозке",
    "roles.go_is_forwarder": "Роли в перевозке",
    "roles.loader_same_as_go": "Роли в перевозке",
    "roles.owner_same_as_go": "Роли в перевозке",
    "roles.redirect_party": "Роли в перевозке",
    "loader.position": "Погрузка",
    "load.basis": "Погрузка",
    "load.point_owner": "Погрузка",
    "cargo.origin_country": "Груз",
    "cargo.origin_country_name": "Груз",
    "cargo.transport_sign": "Груз",
    "cargo.dangerous": "Груз",
    "cargo.restricted": "Груз",
    "cargo.state_system": "Груз",
    "cargo.has_packaging": "Груз",
    "cargo.has_hs_code": "Груз",
    "cargo.packaging": "Груз",
    "cargo.package_code": "Груз",
    "cargo.mass_method": "Груз",
    "cargo.food_flag": "Груз",
    "cargo.distributable": "Груз",
    "cargo.divisible": "Груз",
    "cargo.marking": "Груз",
    "cargo.condition": "Груз",
}

_OPTION_LISTS = {
    "signer.authority": AUTHORITY_LABELS,
    "signer.status": SIGNER_STATUS_LABELS,
    "vehicle.kind": VEHICLE_KIND_LABELS,
    "vehicle.ownership": OWNERSHIP_LABELS,
    "doc.func": DOC_FUNC_LABELS,
    "doc.cargo_docs": YES_NO_LABELS,
    "roles.notify_on_arrival": YES_NO_LABELS,
    "roles.go_is_forwarder": {"0": "Не является экспедитором", "1": "Является экспедитором"},
    "roles.loader_same_as_go": SAME_AS_SHIPPER_LABELS,
    "roles.owner_same_as_go": OWNER_MATCH_LABELS,
    "roles.redirect_party": REDIRECT_LABELS,
    "cargo.transport_sign": TRANSPORT_SIGN_LABELS,
    "cargo.dangerous": YES_NO_LABELS,
    "cargo.restricted": YES_NO_LABELS,
    "cargo.state_system": STATE_SYSTEM_LABELS,
    "cargo.has_packaging": YES_NO_LABELS,
    "cargo.has_hs_code": YES_NO_LABELS,
    "cargo.mass_method": MASS_METHOD_LABELS,
    "cargo.distributable": YES_NO_LABELS,
    "cargo.divisible": YES_NO_LABELS,
}

_HINTS = {
    "vehicle.ownership": "Если пусто — собственность (код 1).",
    "vehicle.body_type": "Если пусто — «грузовой».",
    "vehicle.capacity_t": "Если пусто — масса груза в тоннах.",
    "vehicle.volume_m3": "Если пусто — объём груза, м³.",
    "vehicle.kind": "Код вида транспорта. Сам по себе не подставляется.",
    "forwarder.signatory_position": "Должность сотрудника, который подписывает и оформляет погрузку.",
    "shipper.signatory_position": "Должность подписанта грузоотправителя (для ЭЗЗ). Если пусто — берётся из должности экспедитора.",
    "forwarder.signatory_basis": "Основание полномочий этого сотрудника.",
    "forwarder.ati_code": "Код экспедитора в АТИ. Используется в Договоре-заявке, если в карточке экспедитора код АТИ не заполнен.",
    "load.basis": "Можно указать правило с подстановкой: «Поручение экспедитору № {doc.number} от {doc.date}».",
}

_KIND_WORDS = {code.casefold() for code in VEHICLE_KIND_LABELS}
_KIND_WORDS.update(label.casefold() for label in VEHICLE_KIND_LABELS.values())

OWNERSHIP_DEFAULT = "1"
BODY_DEFAULT = "грузовой"

_CARD_TEXT = {
    "vehicle.make": "vehicle_make",
    "vehicle.ownership": "vehicle_ownership",
    "vehicle.lease_name": "lease_doc_name",
    "vehicle.lease_number": "lease_doc_number",
    "vehicle.body_type": "vehicle_body_type",
    "vehicle.kind": "vehicle_kind",
    "address.country_code": "address_country_code",
    "address.country_name": "address_country_name",
    "contract.name": "contract_name",
    "doc.func": "doc_func",
    "doc.cargo_docs": "cargo_docs",
    "doc.operation": "operation_text",
    "doc.fact_title": "fact_title",
    "signer.authority": "signer_authority",
    "signer.status": "signer_status",
    "cargo.transport_sign": "transport_sign",
    "roles.redirect_party": "redirect_party",
    "roles.loader_same_as_go": "loader_same_as_go",
    "roles.owner_same_as_go": "owner_same_as_go",
}
_CARD_BOOL = {
    "roles.notify_on_arrival": "notify_on_arrival",
    "roles.go_is_forwarder": "go_is_forwarder",
}
_CARGO_TEXT = {
    "cargo.packaging": "packaging",
    "cargo.package_code": "package_code",
    "cargo.mass_method": "mass_method",
    "cargo.food_flag": "food_flag",
    "cargo.distributable": "distributable",
    "cargo.divisible": "divisible",
    "cargo.marking": "marking",
    "cargo.condition": "condition",
    "cargo.origin_country": "country_code",
    "cargo.origin_country_name": "origin_country_name",
    "cargo.dangerous": "dangerous",
    "cargo.restricted": "restricted",
    "cargo.state_system": "state_system",
    "cargo.has_packaging": "has_packaging",
    "cargo.has_hs_code": "has_hs_code",
}


def _filled(value) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def _text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def tonnes_from_kg(value) -> str:
    """Cargo weight in kilograms as tonnes with two decimal places."""
    match = re.search(r"\d+(?:[.,]\d+)?", _text(value).replace(" ", "").replace("\u00a0", ""))
    if not match:
        return ""
    kg = Decimal(match.group(0).replace(",", "."))
    if kg <= 0:
        return ""
    tonnes = (kg / Decimal("1000")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    rendered = format(tonnes, "f").rstrip("0").rstrip(".")
    if not rendered or rendered in {"0", "-0"}:
        return ""
    return rendered


def _body_default(kind) -> str:
    """«грузовой», unless the kind cell already holds a body description."""
    text = _text(kind)
    if text and text.casefold() not in _KIND_WORDS:
        return text
    return BODY_DEFAULT


def _stored_keys() -> tuple[str, ...]:
    return DEFAULT_KEYS + (VEHICLE_RULES_KEY,)


def load_company_defaults() -> dict:
    raw = load_directory().get("defaults") or {}
    saved = {}
    if not isinstance(raw, dict):
        return saved
    for key in _stored_keys():
        text = clean(raw.get(key))
        if key == VEHICLE_RULES_KEY:
            if text in {"1", "да", "yes", "true"}:
                saved[key] = "1"
            continue
        if text:
            saved[key] = text
    return saved


def save_company_defaults(
    incoming: dict | None,
    *,
    mode: str = "replace",
    overwrite: bool = True,
) -> dict:
    """Store whitelisted values.

    In 'replace' mode (default), an empty value forgets that key.
    In 'merge' mode, missing or empty values never erase existing keys, and
    existing keys are only overwritten when overwrite=True.
    """
    directory = load_directory()
    current = dict(directory.get("defaults") or {})
    allowed = set(_stored_keys())
    is_merge = (mode or "replace").strip().lower() == "merge"
    for key, value in (incoming or {}).items():
        if key not in allowed:
            continue
        text = clean(value)
        if key == VEHICLE_RULES_KEY:
            if text in {"1", "да", "yes", "true"}:
                if overwrite or key not in current:
                    current[key] = "1"
            elif not is_merge:
                current.pop(key, None)
            continue
        if text:
            if not is_merge or overwrite or not clean(current.get(key)):
                current[key] = text
        elif not is_merge:
            current.pop(key, None)
    directory["defaults"] = {key: current[key] for key in _stored_keys() if key in current}
    save_directory(directory)
    return load_company_defaults()


def field_catalog() -> list[dict]:
    from .adapters.epd_sheet import KEY_LABELS

    catalog = []
    for key in DEFAULT_KEYS:
        options = _OPTION_LISTS.get(key) or {}
        section, label = field_place(key, KEY_LABELS.get(key, "Код АТИ экспедитора" if key == "forwarder.ati_code" else key))
        section = _PANEL_SECTION.get(key, section)
        catalog.append({
            "key": key,
            "section": section,
            "label": label,
            "options": [[code, caption] for code, caption in options.items()],
            "hint": _HINTS.get(key, ""),
        })
    return catalog


def public_defaults() -> dict:
    saved = load_company_defaults()
    visible = {key: value for key, value in saved.items() if key != VEHICLE_RULES_KEY}
    return {
        "saved": visible,
        "vehicle_rules": rules_enabled(saved),
        "fields": field_catalog(),
    }


VEHICLE_RULES_KEY = "vehicle.rules"
VEHICLE_RULE_KEYS = (
    "vehicle.ownership",
    "vehicle.body_type",
    "vehicle.capacity_t",
    "vehicle.volume_m3",
)


def rules_enabled(saved: dict | None) -> bool:
    """The four vehicle rules are off until the company stores this switch as «1»."""
    return clean((saved or {}).get(VEHICLE_RULES_KEY)) in {"1", "да", "yes", "true"}


def apply_to_values(
    values: dict | None,
    saved: dict | None = None,
    *,
    vehicle_rules: bool = False,
) -> dict:
    """Fill empty keys from an explicit company dict.

    This function does not read the directory. The caller decides whether the
    request is allowed to see company settings, and whether the vehicle switch
    is on. With the switch off, empty vehicle characteristics stay empty.
    """
    out = dict(values or {})
    stored = {
        key: clean(value)
        for key, value in (saved or {}).items()
        if key in DEFAULT_KEYS and clean(value)
    }
    for key in DEFAULT_KEYS:
        if not _filled(out.get(key)) and stored.get(key):
            out[key] = stored[key]
    # Reconcile shipper.signatory_position and forwarder.signatory_position (#46)
    if not _filled(out.get("shipper.signatory_position")) and _filled(out.get("forwarder.signatory_position")):
        out["shipper.signatory_position"] = out["forwarder.signatory_position"]
    elif not _filled(out.get("forwarder.signatory_position")) and _filled(out.get("shipper.signatory_position")):
        out["forwarder.signatory_position"] = out["shipper.signatory_position"]
    if _filled(out.get("load.basis")):
        out["load.basis"] = format_load_basis(str(out["load.basis"]), out)
    if not vehicle_rules:
        return out
    if not _filled(out.get("vehicle.ownership")):
        out["vehicle.ownership"] = OWNERSHIP_DEFAULT
    if not _filled(out.get("vehicle.body_type")):
        out["vehicle.body_type"] = _body_default(out.get("vehicle.kind"))
    if not _filled(out.get("vehicle.capacity_t")):
        tonnes = tonnes_from_kg(out.get("cargo.weight_gross_kg"))
        if tonnes:
            out["vehicle.capacity_t"] = tonnes
    if not _filled(out.get("vehicle.volume_m3")):
        volume = _text(out.get("cargo.volume_m3"))
        if volume:
            out["vehicle.volume_m3"] = volume
    return out


def format_load_basis(template: str, values: dict) -> str:
    """Substitute PE doc.number and doc.date into a loading basis rule (#46)."""
    from .intake.common import parse_iso_date

    text = _text(template)
    if not text:
        return ""
    num = _text((values or {}).get("doc.number"))
    raw_date = _text((values or {}).get("doc.date"))
    parsed_date = parse_iso_date(raw_date) if raw_date else None
    ru_date = parsed_date.strftime("%d.%m.%Y") if parsed_date else raw_date
    if "{doc.number}" in text or "{doc.date}" in text or "{number}" in text or "{date}" in text:
        return (
            text.replace("{doc.number}", num)
            .replace("{number}", num)
            .replace("{doc.date}", ru_date)
            .replace("{date}", ru_date)
            .strip()
        )
    if text.casefold() in {"поручение экспедитору", "поручение экспедитору № … от …"} and (num or ru_date):
        parts = ["Поручение экспедитору"]
        if num:
            parts.append(f"№ {num}")
        if ru_date:
            parts.append(f"от {ru_date}")
        return " ".join(parts)
    return text


def _as_bool(value):
    text = _text(value).casefold()
    if text in {"1", "да", "yes", "true"}:
        return True
    if text in {"0", "нет", "no", "false"}:
        return False
    return None


def _as_float(value):
    text = _text(value).replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def apply_to_card(card, saved: dict | None = None, *, vehicle_rules: bool = False) -> None:
    """Same rules for a card built outside the key-value sheet.

    ``saved`` is the caller's explicit dict. Nothing is read from disk.
    """
    cargo = card.cargo_items[0] if card.cargo_items else None
    values = {
        "cargo.weight_gross_kg": "" if cargo is None or cargo.weight_gross is None else cargo.weight_gross,
        "cargo.volume_m3": "" if cargo is None or cargo.volume is None else cargo.volume,
        "vehicle.capacity_t": "" if card.vehicle_capacity_t is None else card.vehicle_capacity_t,
        "vehicle.volume_m3": "" if card.vehicle_volume_m3 is None else card.vehicle_volume_m3,
    }
    for key, attr in _CARD_TEXT.items():
        values[key] = getattr(card, attr, None) or ""
    for key, attr in _CARD_BOOL.items():
        current = getattr(card, attr, None)
        if current is True:
            values[key] = "1"
        elif current is False:
            values[key] = "0"
    if cargo is not None:
        for key, attr in _CARGO_TEXT.items():
            values[key] = getattr(cargo, attr, None) or ""
    forwarder = card.forwarder
    if forwarder is not None:
        values["forwarder.signatory_position"] = forwarder.signer_position or ""
        values["forwarder.signatory_basis"] = forwarder.signer_basis or ""
    shipper = getattr(card, "shipper", None)
    if shipper is not None:
        values["shipper.signatory_position"] = shipper.signer_position or ""
    filled = apply_to_values(values, saved, vehicle_rules=vehicle_rules)
    for key, attr in _CARD_TEXT.items():
        if not _filled(getattr(card, attr, None)) and _filled(filled.get(key)):
            setattr(card, attr, filled[key])
    for key, attr in _CARD_BOOL.items():
        if getattr(card, attr, None) is None:
            parsed = _as_bool(filled.get(key))
            if parsed is not None:
                setattr(card, attr, parsed)
    if card.vehicle_capacity_t is None:
        number = _as_float(filled.get("vehicle.capacity_t"))
        if number is not None:
            card.vehicle_capacity_t = number
    if card.vehicle_volume_m3 is None:
        number = _as_float(filled.get("vehicle.volume_m3"))
        if number is not None:
            card.vehicle_volume_m3 = number
    if cargo is not None:
        for key, attr in _CARGO_TEXT.items():
            if not _filled(getattr(cargo, attr, None)) and _filled(filled.get(key)):
                setattr(cargo, attr, filled[key])
    if forwarder is not None:
        if not _filled(forwarder.signer_position) and _filled(filled.get("forwarder.signatory_position")):
            forwarder.signer_position = filled["forwarder.signatory_position"]
        if not _filled(forwarder.signer_basis) and _filled(filled.get("forwarder.signatory_basis")):
            forwarder.signer_basis = filled["forwarder.signatory_basis"]
    if shipper is not None:
        if not _filled(shipper.signer_position) and _filled(filled.get("shipper.signatory_position")):
            shipper.signer_position = filled["shipper.signatory_position"]
