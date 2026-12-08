"""Where a trip-card field sits, and the ETrN ownership codes from the official schema.

``ТипВлад`` in ON_TRNACLGROT_1_973_01_05_01_02 is a one-character enumeration
1–5. The schema annotation says only «Тип владения». The five captions are the
meanings of those codes: 3, 4 and 5 are the values for which the schema
requires a supporting document (ОснАрЛиз) — аренда, лизинг and безвозмездное
пользование. No other code is offered.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

_XSD = (
    Path(__file__).resolve().parent
    / "schemas"
    / "official"
    / "ON_TRNACLGROT_1_973_01_05_01_02.xsd"
)
_XS = "http://www.w3.org/2001/XMLSchema"

# Captions for the codes the schema enumerates. The order is the schema order.
OWNERSHIP_LABELS = {
    "1": "Собственность",
    "2": "Совместная собственность супругов",
    "3": "Аренда",
    "4": "Лизинг",
    "5": "Безвозмездное пользование",
}

_PREFIX_SECTION = (
    ("client.", "Заказчик"),
    ("forwarder.", "Экспедитор"),
    ("shipper.", "Грузоотправитель"),
    ("consignee.", "Грузополучатель"),
    ("carrier.", "Перевозчик"),
    ("driver.", "Водитель и ТС"),
    ("vehicle.", "Водитель и ТС"),
    ("trailer.", "Водитель и ТС"),
    ("load.", "Погрузка"),
    ("unload.", "Выгрузка"),
    ("pickup.", "Погрузка"),
    ("cargo.", "Груз"),
    ("contract.", "Заказчик"),
    ("doc.", "Рейс"),
    ("rate.", "Рейс"),
    ("insurance.", "Рейс"),
)


def ownership_codes() -> tuple[str, ...]:
    """Enumeration values of ``ТипВлад`` in the official ЭТрН schema."""
    text = _XSD.read_text(encoding="windows-1251")
    root = ET.fromstring(text)
    for attr in root.iter(f"{{{_XS}}}attribute"):
        if attr.attrib.get("name") != "ТипВлад":
            continue
        values = [
            node.attrib["value"]
            for node in attr.iter(f"{{{_XS}}}enumeration")
            if node.attrib.get("value")
        ]
        if values:
            return tuple(values)
    raise RuntimeError("В схеме ЭТрН нет перечисления ТипВлад")


# Codes the schema enumerates. Captions are the names of those codes in the
# published format tables (the XSD file itself lists only the digits).
VEHICLE_KIND_LABELS = {
    "1": "Автомобильный",
    "2": "Железнодорожный",
    "3": "Морской",
    "4": "Воздушный",
    "5": "Иной",
}
MASS_METHOD_LABELS = {
    "01": "Взвешивание по общей массе",
    "02": "Взвешивание поосно",
    "03": "Расчетная масса груза",
}
YES_NO_LABELS = {"0": "Нет", "1": "Да"}
TRANSPORT_SIGN_LABELS = {
    "0": "Без контейнера",
    "1": "В контейнере",
    "2": "Порожний контейнер",
}
STATE_SYSTEM_LABELS = {
    "0": "Нет",
    "1": "Да",
    "2": "Не подлежит учету",
}
AUTHORITY_LABELS = {
    "1": "По данным электронной подписи",
    "2": "Электронная доверенность в пакете документов",
    "3": "Электронная доверенность в информационной системе",
    "4": "Реквизиты электронной доверенности переданы иначе",
    "5": "Бумажная доверенность",
    "6": "Иное",
}
SIGNER_STATUS_LABELS = {
    "1": "Без доверенности",
    "2": "По электронной доверенности в пакете",
    "3": "По электронной доверенности в информационной системе",
    "4": "Реквизиты электронной доверенности переданы иначе",
    "5": "По бумажной доверенности",
    "6": "Иное",
}
FORWARDER_STATUS_LABELS = {
    "0": "Не является экспедитором",
    "1": "Является экспедитором",
}
SAME_AS_SHIPPER_LABELS = {
    "1": "Совпадает с грузоотправителем",
    "2": "Не совпадает с грузоотправителем",
}
OWNER_MATCH_LABELS = {
    "1": "Совпадает с грузоотправителем",
    "2": "Не совпадает с грузоотправителем",
    "3": "Сведения о владельце отсутствуют",
}
DOC_FUNC_LABELS = {"Заказ": "Заказ", "Заявка": "Заявка"}
REDIRECT_LABELS = {
    "Грузоотправитель": "Грузоотправитель",
    "Грузополучатель": "Грузополучатель",
}

# Keys a person can type on the client order page. Everything else is the trip card.
CLIENT_PAGE_KEYS = frozenset({
    "doc.number", "doc.date", "doc.route",
    "client.name", "client.inn", "client.kpp", "client.address", "client.phone",
    "client.email", "client.contact_person",
    "shipper.name", "shipper.inn", "shipper.kpp", "shipper.address", "shipper.phone",
    "shipper.contact_person",
    "consignee.name", "consignee.inn", "consignee.kpp", "consignee.address",
    "consignee.phone", "consignee.contact_person",
    "load.address", "load.date_from", "load.time_from", "load.time_to",
    "unload.address", "unload.date_from", "unload.time_from", "unload.time_to",
    "cargo.name", "cargo.weight_gross_kg", "cargo.volume_m3", "cargo.places",
    "cargo.packaging", "cargo.dimensions", "cargo.special_conditions",
})


def attribute_codes(filename: str, attribute: str) -> tuple[str, ...]:
    """Enumeration of one attribute in an official schema. The first hit wins."""
    text = (
        Path(__file__).resolve().parent / "schemas" / "official" / filename
    ).read_bytes()
    for encoding in ("utf-8", "windows-1251"):
        try:
            decoded = text.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        decoded = text.decode("windows-1251", errors="replace")
    root = ET.fromstring(decoded)
    for attr in root.iter(f"{{{_XS}}}attribute"):
        if attr.attrib.get("name") != attribute:
            continue
        values = [
            node.attrib["value"]
            for node in attr.iter(f"{{{_XS}}}enumeration")
            if node.attrib.get("value")
        ]
        if values:
            return tuple(values)
    raise RuntimeError(f"В схеме нет перечисления {attribute}")


def vehicle_kind_code(value: str | None) -> str:
    """Schema code 1–5. A caption the format uses for that code is accepted too."""
    text = (value or "").strip()
    if text in VEHICLE_KIND_LABELS:
        return text
    folded = text.casefold()
    for code, label in VEHICLE_KIND_LABELS.items():
        if folded == label.casefold():
            return code
    return ""


def entry_text(key: str) -> str:
    """Where a person types the value. The trip card always qualifies."""
    if key in CLIENT_PAGE_KEYS:
        return "заявка (/client) или карточка рейса (/intake)"
    return "карточка рейса (/intake)"


def field_place(key: str, label: str = "") -> tuple[str, str]:
    """Section on the trip card and the name a person reads."""
    section = "Рейс"
    for prefix, name in _PREFIX_SECTION:
        if key.startswith(prefix):
            section = name
            break
    title = (label or "").strip() or key
    for head in (section + ": ", section + " → ", "Водитель: "):
        if title.startswith(head):
            title = title[len(head):].strip()
            break
    if title and title[:1].islower():
        title = title[:1].upper() + title[1:]
    return section, title
