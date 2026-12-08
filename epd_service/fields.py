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
