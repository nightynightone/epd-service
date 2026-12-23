"""Company rules the generators and the readiness list share.

An explicit value on the card wins. An empty field is filled here, so the
«не хватает» list and the XML use the same decision. The directory file is
not read: only the company profile from the environment, and only onto the
forwarder whose INN matches.
"""

from __future__ import annotations

import re

from .company import company_profile
from .generators.fns_xml import clock, shown_date, signer_party, zone_datetime
from .intake.common import clean_party_address, digits
from .models.shipment import ShipmentCard

_EDO_KPP = re.compile(r"2BM-(\d{10}|\d{12})-(\d{9})(?:-|$)", re.IGNORECASE)
_SIZE = re.compile(r"\d+(?:[.,]\d+)?")
_JUNK_CONTRACT = re.compile(r"^(?:договортэо)?№?/от$", re.IGNORECASE)

# Profile fields copied onto the forwarder when the INNs are the same.
_PROFILE_ONTO_FORWARDER = (
    ("kpp", "kpp"),
    ("ogrn", "ogrn"),
    ("ati_code", "ati_code"),
    ("signatory_fio", "signer"),
    ("signatory_position", "signer_position"),
    ("signatory_basis", "signer_basis"),
)


def junk_contract_number(value) -> bool:
    text = re.sub(r"\s+", "", str(value or "")).casefold()
    return bool(text) and bool(_JUNK_CONTRACT.fullmatch(text))


def split_fio(text: str) -> tuple[str, str, str] | None:
    parts = [part for part in (text or "").split() if part]
    if len(parts) < 2:
        return None
    middle = " ".join(parts[2:]) if len(parts) > 2 else ""
    return parts[0], parts[1], middle


def split_place_size(text: str) -> tuple[float, float, float] | None:
    """``130*80*170`` is length × width × height. Numbers above 20 are centimetres."""
    parts = _SIZE.findall(text or "")
    if len(parts) < 3:
        return None
    numbers = [float(part.replace(",", ".")) for part in parts[:3]]
    if any(number > 20 for number in numbers):
        numbers = [round(number / 100, 3) for number in numbers]
    return numbers[0], numbers[1], numbers[2]


def apply_company_rules(card: ShipmentCard) -> None:
    """Fill empty card fields the way the XML will. Safe to call twice."""
    warnings = list(card.warnings or [])
    _overlay_profile(card)
    for party in (card.customer, card.forwarder, card.shipper, card.consignee, card.carrier):
        _kpp_from_edo(party)
        if party is not None and (party.address or "").strip():
            party.address = clean_party_address(party.address) or party.address
    _copy_signatory_position(card)
    _copy_client_phone(card)
    _copy_carrier_phone(card)
    _fill_flags(card)
    _fill_format_defaults(card)
    applied = _fill_approved_defaults(card)
    if applied:
        note = DEFAULTS_NOTE + ", ".join(applied) + "."
        if not any(item.startswith(DEFAULTS_NOTE) for item in warnings):
            warnings.append(note)
    _fill_net(card, warnings)
    _fill_dimensions(card)
    _fill_trip(card)
    card.warnings = warnings
    _mirror_source(card)


def fill_check_values(values: dict | None) -> dict:
    """The same rules, on the intake key/value projection."""
    filled = dict(values or {})

    def empty(key: str) -> bool:
        return not str(filled.get(key) or "").strip()

    def put(key: str, value) -> None:
        if empty(key) and str(value or "").strip():
            filled[key] = str(value)

    put("doc.cargo_docs", "0")
    put("roles.notify_on_arrival", "0")
    put("cargo.transport_sign", "0")
    put("cargo.has_packaging", "0")
    put("vehicle.ownership", "1")
    put("signer.status", "1")
    put("doc.func", "Заказ")
    put("cargo.marking", CARGO_MARKING)
    put("cargo.origin_country", RUSSIA_CODE)
    if str(filled.get("cargo.origin_country") or "").strip() == RUSSIA_CODE:
        put("cargo.origin_country_name", RUSSIA_NAME)
    put("cargo.dangerous", "0")
    put("cargo.restricted", "0")
    put("cargo.state_system", "0")
    put("cargo.has_hs_code", "1" if not empty("cargo.hs_code") else "0")
    put("cargo.package_code", PACKAGE_CODE)
    put("vehicle.kind", ROAD_TRANSPORT)
    put("roles.go_is_forwarder", "1")
    put("roles.loader_same_as_go", "2")
    put("roles.owner_same_as_go", "2")
    put("cargo.food_flag", FOOD_FLAG_DEFAULT)
    put("cargo.condition", CONDITION_DEFAULT)
    put("cargo.mass_method", MASS_METHOD_DEFAULT)
    put("cargo.distributable", "0")
    put("cargo.divisible", "0")
    put("roles.redirect_party", REDIRECT_DEFAULT)
    put("vehicle.body_type", BODY_DEFAULT)
    tonnes = _tonnes(filled.get("cargo.weight_gross_kg"))
    if tonnes is not None:
        put("vehicle.capacity_t", _number_text(tonnes))
    put("vehicle.volume_m3", filled.get("cargo.volume_m3"))
    put("doc.operation", OPERATION_TEXT)
    put("doc.fact_title", FACT_TITLE)
    if str(filled.get("signer.status") or "").strip() == "1":
        put("signer.authority", "1")
    addresses = [filled.get(key) for key in ("load.address", "unload.address")]
    if all(str(text or "").strip() for text in addresses) and all(
        _is_russian_address(str(text)) for text in addresses
    ):
        put("address.country_code", RUSSIA_CODE)
    if str(filled.get("address.country_code") or "").strip() == RUSSIA_CODE:
        put("address.country_name", RUSSIA_NAME)
    put("contract.name", CONTRACT_NAME_DEFAULT)
    put("pickup.address", filled.get("load.address"))
    put("shipper.signatory_fio", filled.get("forwarder.signatory_fio"))
    put("shipper.signatory_position", filled.get("forwarder.signatory_position"))
    if empty("client.phone") and not empty("shipper.phone"):
        client_inn = digits(str(filled.get("client.inn") or ""))
        shipper_inn = digits(str(filled.get("shipper.inn") or ""))
        if client_inn and client_inn == shipper_inn:
            put("client.phone", filled.get("shipper.phone"))
    put("carrier.phone", filled.get("driver.phone"))
    if empty("cargo.weight_net_kg"):
        net = _net_from_gross(filled.get("cargo.weight_gross_kg"))
        if net is not None:
            filled["cargo.weight_net_kg"] = _number_text(net)
    size = split_place_size(str(filled.get("cargo.dimensions") or ""))
    if size:
        put("cargo.length_m", _number_text(size[0]))
        put("cargo.width_m", _number_text(size[1]))
        put("cargo.height_m", _number_text(size[2]))
    planned = _planned_text(filled.get("load.date_from"), filled.get("load.time_from"))
    if planned:
        put("pickup.datetime", planned.replace("T", " ").replace(":00+03:00", ""))
        put("load.arrived_at", planned)
        put("load.departed_at", planned)
    return filled


def _overlay_profile(card: ShipmentCard) -> None:
    profile = company_profile()
    party = card.forwarder
    if not profile or party is None:
        return
    if not digits(profile.get("inn")) or digits(profile.get("inn")) != digits(party.inn or ""):
        return
    for source, attr in _PROFILE_ONTO_FORWARDER:
        text = (profile.get(source) or "").strip()
        if text:
            setattr(party, attr, text)


def _kpp_from_edo(party) -> None:
    if party is None or (party.kpp or "").strip():
        return
    match = _EDO_KPP.search(party.edo_id or "")
    if match:
        party.kpp = match.group(2)


def _copy_signatory_position(card: ShipmentCard) -> None:
    shipper = card.shipper
    forwarder = card.forwarder
    if shipper is None or (shipper.signer_position or "").strip():
        return
    if forwarder is not None and (forwarder.signer_position or "").strip():
        shipper.signer_position = forwarder.signer_position


def _copy_client_phone(card: ShipmentCard) -> None:
    customer = card.customer
    shipper = card.shipper
    if customer is None or shipper is None:
        return
    if (customer.phone or "").strip() or not (shipper.phone or "").strip():
        return
    client_inn = digits(customer.inn or "")
    shipper_inn = digits(shipper.inn or "")
    if client_inn and client_inn == shipper_inn:
        customer.phone = shipper.phone


def _copy_carrier_phone(card: ShipmentCard) -> None:
    carrier = card.carrier
    if carrier is None or (carrier.phone or "").strip():
        return
    if (card.driver_phone or "").strip():
        carrier.phone = card.driver_phone


def _fill_flags(card: ShipmentCard) -> None:
    if not (card.cargo_docs or "").strip():
        card.cargo_docs = "0"
    if card.notify_on_arrival is None:
        card.notify_on_arrival = False
    if not (card.transport_sign or "").strip():
        card.transport_sign = "0"
    if not (card.vehicle_ownership or "").strip():
        card.vehicle_ownership = "1"
    if not (card.signer_status or "").strip():
        card.signer_status = "1"
    if not (card.doc_func or "").strip():
        card.doc_func = "Заказ"
    for item in card.cargo_items:
        if not (item.has_packaging or "").strip():
            item.has_packaging = "0"


# Values Major's reference ПЭ drafts and Тройка's decisions (16.12–17.12) put
# where a УФЗ has nothing. Each one is a schema code or a format phrase, not a
# fact about the trip: no name, INN, phone, time or ТН ВЭД code comes from here.
CARGO_MARKING = "Отсутствует"
RUSSIA_CODE = "643"
RUSSIA_NAME = "Россия"
PACKAGE_CODE = "8A"
ROAD_TRANSPORT = "1"
OPERATION_TEXT = "Передача груза водителю"
FACT_TITLE = "Транспортная накладная, информация грузоотправителя"
_CYRILLIC = re.compile(r"[А-Яа-яЁё]")
_LATIN_WORD = re.compile(r"[A-Za-z]{3,}")
_EMAIL = re.compile(r"\S+@\S+")


def _empty(value) -> bool:
    return value is None or not str(value).strip()


def _russian_addresses(card: ShipmentCard) -> bool:
    """Every address on the card is written in Russian, without a Latin word."""
    texts = [card.loading_address, card.unloading_address, card.pickup_address]
    for party in (card.customer, card.forwarder, card.shipper, card.consignee, card.carrier):
        if party is not None:
            texts.append(party.address)
    found = [str(text).strip() for text in texts if str(text or "").strip()]
    return bool(found) and all(_is_russian_address(text) for text in found)


_FOREIGN_COUNTRY_RE = re.compile(
    r"\b(?:казахстан\w*|беларус\w*|белорусс\w*|кита[йяюе]\w*|армени\w*|киргиз\w*|узбекистан\w*|"
    r"germany|poland|finland|china|turkey|kazakhstan|belarus|lithuania|latvia|estonia|usa)\b",
    re.IGNORECASE,
)
_RU_MARKER_RE = re.compile(
    r"(?:российская\s+федерация|\bроссия\b|\bрф\b|\b\d{6}\b|\b(?:г|ул|наб|пр|пр-кт|пер|д|обл|край|респ)\.)",
    re.IGNORECASE,
)


def _is_russian_address(text: str) -> bool:
    cleaned = _EMAIL.sub(" ", str(text or "")).strip()
    if not cleaned or not _CYRILLIC.search(cleaned):
        return False
    if _FOREIGN_COUNTRY_RE.search(cleaned):
        return False
    if not _LATIN_WORD.search(cleaned):
        return True
    cyr_count = len(re.findall(r"[А-Яа-яЁё]", cleaned))
    lat_count = len(re.findall(r"[A-Za-z]", cleaned))
    return bool(_RU_MARKER_RE.search(cleaned) or (cyr_count >= 6 and cyr_count >= lat_count * 2))


def _fill_format_defaults(card: ShipmentCard) -> None:
    if _empty(card.address_country_code) and _russian_addresses(card):
        card.address_country_code = RUSSIA_CODE
    if _empty(card.address_country_name) and (card.address_country_code or "").strip() == RUSSIA_CODE:
        card.address_country_name = RUSSIA_NAME
    if _empty(card.vehicle_type) and _empty(card.vehicle_kind):
        card.vehicle_type = ROAD_TRANSPORT
    if _empty(card.signer_authority) and (card.signer_status or "").strip() == "1":
        # «Без доверенности» (СтатПодп 1) is a signature by the person's own ЭП.
        card.signer_authority = "1"
    if card.go_is_forwarder is None:
        card.go_is_forwarder = True
    if _empty(card.loader_same_as_go):
        card.loader_same_as_go = "2"
    if _empty(card.owner_same_as_go):
        card.owner_same_as_go = "2"
    if _empty(card.operation_text):
        card.operation_text = OPERATION_TEXT
    if _empty(card.fact_title):
        card.fact_title = FACT_TITLE
    for item in card.cargo_items:
        if _empty(item.marking):
            item.marking = CARGO_MARKING
        if _empty(item.country_code):
            item.country_code = RUSSIA_CODE
        if _empty(item.origin_country_name) and item.country_code.strip() == RUSSIA_CODE:
            item.origin_country_name = RUSSIA_NAME
        if _empty(item.dangerous):
            item.dangerous = "0"
        if _empty(item.restricted):
            item.restricted = "0"
        if _empty(item.state_system):
            item.state_system = "0"
        if _empty(item.has_hs_code):
            item.has_hs_code = "1" if not _empty(item.hs_code) else "0"
        if _empty(item.package_code):
            item.package_code = PACKAGE_CODE


# Defaults Poli approved on 17.12 for fields a УФЗ leaves empty. A value from
# the file or from the saved company settings is already on the card and wins.
# The signatory name and position are not here: they come from the profile.
DEFAULTS_NOTE = "Подставлены значения по умолчанию (одобрены 17.12): "
FOOD_FLAG_DEFAULT = "нет"
CONDITION_DEFAULT = "Без видимых повреждений"
MASS_METHOD_DEFAULT = "03"
REDIRECT_DEFAULT = "Грузоотправитель"
BODY_DEFAULT = "грузовой"
CONTRACT_NAME_DEFAULT = "Договор ТЭО"


def _tonnes(kg) -> float | None:
    try:
        value = float(str(kg).replace(",", ".").replace(" ", ""))
    except (TypeError, ValueError):
        return None
    tonnes = round(value / 1000, 2)
    return tonnes if tonnes > 0 else None


def _fill_approved_defaults(card: ShipmentCard) -> list[str]:
    applied: list[str] = []

    def put(target, attr: str, value, label: str) -> None:
        if _empty(getattr(target, attr, None)):
            setattr(target, attr, value)
            if label not in applied:
                applied.append(label)

    if _empty(card.contract_name):
        card.contract_name = CONTRACT_NAME_DEFAULT
        applied.append("наименование договора «Договор ТЭО»")
    if _empty(card.redirect_party):
        card.redirect_party = REDIRECT_DEFAULT
        applied.append("переадресовка — грузоотправитель")
    if _empty(card.vehicle_body_type):
        card.vehicle_body_type = BODY_DEFAULT
        applied.append("тип кузова «грузовой»")
    first = card.cargo_items[0] if card.cargo_items else None
    if card.vehicle_capacity_t is None and first is not None:
        tonnes = _tonnes(first.weight_gross)
        if tonnes is not None:
            card.vehicle_capacity_t = tonnes
            applied.append("грузоподъёмность = масса брутто, т")
    if card.vehicle_volume_m3 is None and first is not None and first.volume is not None:
        card.vehicle_volume_m3 = first.volume
        applied.append("вместимость = объём груза")
    for item in card.cargo_items:
        put(item, "food_flag", FOOD_FLAG_DEFAULT, "пищевой груз — нет")
        put(item, "condition", CONDITION_DEFAULT, "состояние «Без видимых повреждений»")
        put(item, "mass_method", MASS_METHOD_DEFAULT, "метод определения массы 03")
        put(item, "distributable", "0", "распределяемость 0")
        put(item, "divisible", "0", "делимость 0")
    return applied


def _fill_net(card: ShipmentCard, warnings: list[str]) -> None:
    for item in card.cargo_items:
        if item.weight_net is not None or item.weight_gross is None:
            continue
        net = _net_from_gross(item.weight_gross)
        if net is None:
            warnings.append(
                "Масса нетто: брутто − 10 кг не больше нуля, поле оставлено пустым."
            )
            continue
        item.weight_net = net


def _fill_dimensions(card: ShipmentCard) -> None:
    for item in card.cargo_items:
        if item.length_m is not None and item.width_m is not None and item.height_m is not None:
            continue
        size = split_place_size(item.dimensions or "")
        if not size:
            continue
        if item.length_m is None:
            item.length_m = size[0]
        if item.width_m is None:
            item.width_m = size[1]
        if item.height_m is None:
            item.height_m = size[2]


def _fill_trip(card: ShipmentCard) -> None:
    if not (card.pickup_address or "").strip() and (card.loading_address or "").strip():
        card.pickup_address = card.loading_address
    planned = zone_datetime(None, card.loading_date, card.loading_time_from)
    if planned and not (card.pickup_datetime or "").strip():
        card.pickup_datetime = planned.replace("T", " ").replace(":00+03:00", "")
    if planned and not (card.loading_arrived_at or "").strip():
        card.loading_arrived_at = planned
    if planned and not (card.loading_departed_at or "").strip():
        card.loading_departed_at = planned


def _mirror_source(card: ShipmentCard) -> None:
    source = card.source_keys
    if source is None:
        return
    first = card.cargo_items[0] if card.cargo_items else None
    pairs = {
        "doc.cargo_docs": card.cargo_docs,
        "roles.notify_on_arrival": "0" if card.notify_on_arrival is False else ("1" if card.notify_on_arrival else ""),
        "cargo.transport_sign": card.transport_sign,
        "cargo.has_packaging": first.has_packaging if first is not None else "",
        "vehicle.ownership": card.vehicle_ownership,
        "signer.status": card.signer_status,
        "doc.func": card.doc_func,
        "pickup.address": card.pickup_address,
        "pickup.datetime": card.pickup_datetime,
        "load.arrived_at": card.loading_arrived_at,
        "load.departed_at": card.loading_departed_at,
        "shipper.signatory_position": card.shipper.signer_position if card.shipper else "",
        "client.phone": card.customer.phone if card.customer else "",
        "carrier.phone": card.carrier.phone if card.carrier else "",
        "forwarder.kpp": card.forwarder.kpp if card.forwarder else "",
        "forwarder.ogrn": card.forwarder.ogrn if card.forwarder else "",
        "forwarder.signatory_fio": card.forwarder.signer if card.forwarder else "",
        "forwarder.signatory_position": card.forwarder.signer_position if card.forwarder else "",
        "address.country_code": card.address_country_code,
        "address.country_name": card.address_country_name,
        "vehicle.kind": card.vehicle_kind or card.vehicle_type,
        "signer.authority": card.signer_authority,
        "roles.go_is_forwarder": "1" if card.go_is_forwarder is True else ("0" if card.go_is_forwarder is False else ""),
        "roles.loader_same_as_go": card.loader_same_as_go,
        "roles.owner_same_as_go": card.owner_same_as_go,
        "doc.operation": card.operation_text,
        "doc.fact_title": card.fact_title,
        "contract.name": card.contract_name,
        "roles.redirect_party": card.redirect_party,
        "vehicle.body_type": card.vehicle_body_type,
        "vehicle.capacity_t": "" if card.vehicle_capacity_t is None else _number_text(card.vehicle_capacity_t),
        "vehicle.volume_m3": "" if card.vehicle_volume_m3 is None else _number_text(card.vehicle_volume_m3),
    }
    if first is not None:
        pairs.update({
            "cargo.food_flag": first.food_flag,
            "cargo.condition": first.condition,
            "cargo.mass_method": first.mass_method,
            "cargo.distributable": first.distributable,
            "cargo.divisible": first.divisible,
        })
    if first is not None:
        pairs.update({
            "cargo.marking": first.marking,
            "cargo.origin_country": first.country_code,
            "cargo.origin_country_name": first.origin_country_name,
            "cargo.dangerous": first.dangerous,
            "cargo.restricted": first.restricted,
            "cargo.state_system": first.state_system,
            "cargo.has_hs_code": first.has_hs_code,
            "cargo.package_code": first.package_code,
        })
    signer = signer_party(card)
    if signer is not None and signer is not card.shipper:
        # ГО signs through the forwarder (Тройка 1/2/2): its signatory counts.
        pairs["shipper.signatory_fio"] = signer.signer or ""
        pairs["shipper.signatory_position"] = signer.signer_position or ""
    if first is not None and first.weight_net is not None:
        pairs["cargo.weight_net_kg"] = _number_text(first.weight_net)
    if first is not None:
        if first.length_m is not None:
            pairs["cargo.length_m"] = _number_text(first.length_m)
        if first.width_m is not None:
            pairs["cargo.width_m"] = _number_text(first.width_m)
        if first.height_m is not None:
            pairs["cargo.height_m"] = _number_text(first.height_m)
    if card.loading_time_from:
        pairs["load.time_from"] = card.loading_time_from
    if card.loading_time_to:
        pairs["load.time_to"] = card.loading_time_to
    for key, value in pairs.items():
        if not str(source.get(key) or "").strip() and str(value or "").strip():
            source[key] = str(value).strip()


def _net_from_gross(value) -> float | None:
    try:
        gross = float(str(value).replace(",", ".").replace(" ", ""))
    except (TypeError, ValueError):
        return None
    net = gross - 10
    if net <= 0:
        return None
    return net


def _number_text(value: float) -> str:
    text = f"{value:.3f}".rstrip("0").rstrip(".")
    return text or "0"


def _planned_text(raw_date, raw_time) -> str:
    when = shown_date(raw_date) if not isinstance(raw_date, str) else ""
    if isinstance(raw_date, str) and re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", raw_date.strip()):
        when = raw_date.strip()
    if not when:
        parsed = _iso_to_shown(raw_date)
        when = parsed
    start = clock(str(raw_time or ""))
    if not when or not start:
        return ""
    rendered = f"{when}T{start}:00+03:00"
    return rendered if len(rendered) == 25 else ""


def _iso_to_shown(value) -> str:
    text = str(value or "").strip()
    match = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", text)
    if not match:
        return ""
    return f"{match.group(3)}.{match.group(2)}.{match.group(1)}"
