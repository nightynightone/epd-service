"""Shared pieces of the three FNS XML documents.

An empty INN or KPP is never replaced with zeros. A value that does not match
the XSD pattern (the first two digits cannot both be 0) or the checksum stops
the download and names the field. An empty ЭДО participant id stays an empty
segment in the file name, the same way a Diadoc export leaves it.
"""

from __future__ import annotations

import re
import uuid
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from xml.dom import minidom
from xml.etree.ElementTree import Element, SubElement, tostring

from ..adapters.epd_sheet import inn_checksum_ok
from ..models.shipment import Party, ShipmentCard

INN_UL = re.compile(r"^(?:[0-9][1-9]|[1-9][0-9])[0-9]{8}$")
INN_FL = re.compile(r"^(?:[0-9][1-9]|[1-9][0-9])[0-9]{10}$")
KPP_RE = re.compile(r"^(?:[0-9][1-9]|[1-9][0-9])[0-9]{2}[0-9A-Z]{2}[0-9]{3}$")
TARE_2 = re.compile(r"^[0-9A-Z]{2}$")
MASS_METHOD = {"01", "02", "03"}
ZONE = "+03:00"
PROGRAM = "EPD-Service 0.2.2"


class DocumentIncomplete(Exception):
    def __init__(self, fields: list[str]):
        self.fields = list(fields)
        listed = ", ".join(self.fields)
        super().__init__("Не заполнены обязательные поля: " + listed)


class Gaps:
    def __init__(self):
        self.items: list[str] = []

    def add(self, label: str) -> None:
        if label and label not in self.items:
            self.items.append(label)

    def raise_if_any(self) -> None:
        if self.items:
            raise DocumentIncomplete(self.items)


def prettify(elem: Element, encoding: str) -> str:
    rough = tostring(elem, encoding="unicode")
    parsed = minidom.parseString(rough)
    return parsed.toprettyxml(indent="  ", encoding=encoding).decode(encoding)


def file_id(prefix: str, participants: list[str], stamp: str, *, other_recipients: bool = False) -> str:
    """FNS file id. An empty recipient is an empty segment, never ``000``.

    ``other_recipients`` is the ЭТрН ``W`` flag: ``1`` when the file names at
    least one ``ИдПолИной``, otherwise ``0``. ПЭ and ЭЗЗ keep the historical ``0``.
    """
    segments = "_".join(participant_id(item) for item in participants)
    flag = "1" if other_recipients else "0"
    return f"{prefix}_{segments}_{flag}_{stamp}_{uuid.uuid4()}"


def participant_id(value: str | None) -> str:
    text = "".join((value or "").split())
    if text in {"", "000", "0"}:
        return ""
    return text


def observer_id(value: str | None) -> str:
    """``ИдПолИной`` is 4–46 characters. Anything else is left out, never written empty."""
    text = participant_id(value)
    if 4 <= len(text) <= 46:
        return text
    return ""


def shown_date(value) -> str:
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    return ""


def stamp_date(value) -> str:
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        return value.strftime("%Y%m%d")
    return ""


def clock(value: str | None) -> str:
    text = (value or "").strip()
    if not text:
        return ""
    parts = text.replace(".", ":").split(":")
    if len(parts) == 1:
        parts.append("00")
    try:
        hours = int(parts[0])
        minutes = int(parts[1])
    except ValueError:
        return ""
    if not (0 <= hours <= 23 and 0 <= minutes <= 59):
        return ""
    return f"{hours:02d}:{minutes:02d}"


def zone_datetime(value: str | None, fallback_date=None, fallback_time: str | None = None) -> str:
    """``DD.MM.YYYYTHH:MM:SS+03:00`` — 25 characters, the XSD date-time."""
    text = (value or "").strip()
    if len(text) == 25 and "T" in text and text.endswith(ZONE):
        return text
    found_date = ""
    found_time = ""
    if text:
        match = re.search(r"(\d{1,2})[./](\d{1,2})[./](\d{4})", text)
        if match:
            found_date = f"{int(match.group(1)):02d}.{int(match.group(2)):02d}.{match.group(3)}"
        time_match = re.search(r"(\d{1,2})[:.](\d{2})", text[10:] if len(text) > 10 else text)
        if time_match:
            found_time = clock(f"{time_match.group(1)}:{time_match.group(2)}")
    if not found_date:
        found_date = shown_date(fallback_date)
    if not found_time:
        found_time = clock(fallback_time)
    if not found_date or not found_time:
        return ""
    rendered = f"{found_date}T{found_time}:00{ZONE}"
    return rendered if len(rendered) == 25 else ""


def quantity(value, fraction: int, total: int) -> str:
    try:
        number = Decimal(str(value))
    except Exception:
        return ""
    quantum = Decimal("1").scaleb(-fraction)
    number = number.quantize(quantum, rounding=ROUND_HALF_UP)
    text = format(number, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    digits = text.replace(".", "").replace("-", "")
    if not digits or len(digits) > total:
        return ""
    return text


_RU_PHONE = re.compile(r"^(?:\+?7|8)?(\d{10})$")


def phone(value: str | None, limit: int) -> str:
    """Write a Russian number as ``+7XXXXXXXXXX``. Other values stay as given.

    Kontur accepts ``+7`` and ten digits, without spaces, brackets or hyphens.
    A number that starts with ``8``, ``7`` or is ten local digits is rewritten.
    A value that is not a Russian number is kept when it fits the XSD length.
    """
    text = " ".join((value or "").split())
    if not text:
        return ""
    digits = re.sub(r"\D", "", text)
    foreign = text.startswith("+") and not text.startswith("+7")
    match = None if foreign else (_RU_PHONE.fullmatch(digits) if digits else None)
    if match:
        rendered = "+7" + match.group(1)
        return rendered if len(rendered) <= limit else ""
    if len(text) <= limit:
        return text
    compact = re.sub(r"[\s()\-]", "", text)
    if compact and len(compact) <= limit:
        return compact
    return ""


def fio_of(party: Party | None):
    if party is None:
        return None
    parts = [part for part in (party.signer or "").split() if part]
    if len(parts) >= 2:
        return parts[0], parts[1], " ".join(parts[2:])
    if party.last_name and party.first_name:
        return party.last_name.strip(), party.first_name.strip(), (party.middle_name or "").strip()
    return None


def signer_party(card: ShipmentCard) -> Party | None:
    """Shipper title: the shipper's signatory, otherwise the forwarder's."""
    for party in (card.shipper, card.forwarder):
        if party is not None and fio_of(party) and (party.signer_position or "").strip():
            return party
    for party in (card.shipper, card.forwarder):
        if party is not None and (fio_of(party) or (party.signer_position or "").strip()):
            return party
    return card.shipper or card.forwarder


def require_signer(gaps: Gaps, party: Party | None, role: str, *, position: bool) -> None:
    found = fio_of(party)
    if not found:
        gaps.add(f"ФИО {role}")
    if position and not ((party.signer_position if party is not None else "") or "").strip():
        gaps.add(f"должность {role}")


def add_fio(parent, party: Party | None, tag: str = "ФИО", *, empty: bool = False) -> None:
    found = fio_of(party)
    if not found:
        if empty:
            SubElement(parent, tag)
        return
    last_name, first_name, middle_name = found
    attrs = {"Фамилия": last_name, "Имя": first_name}
    if middle_name:
        attrs["Отчество"] = middle_name
    SubElement(parent, tag, attrs)


def _inn_problem(inn: str, person: bool) -> str:
    pattern = INN_FL if person else INN_UL
    if not pattern.fullmatch(inn):
        return "не проходит шаблон XSD: первые две цифры не могут быть 00"
    if not inn_checksum_ok(inn):
        return "не сходится контрольная сумма"
    return ""


def require_party(gaps: Gaps, party: Party | None, role: str, *, kpp: bool, phone_limit: int = 0) -> None:
    if party is None or not (party.name or "").strip():
        gaps.add(f"наименование {role}")
        return
    inn = re.sub(r"\D", "", party.inn or "")
    person = bool(party.is_individual)
    if not inn:
        gaps.add(f"ИНН {role}")
    else:
        problem = _inn_problem(inn, person)
        if problem:
            expected = "12 цифр" if person else "10 цифр"
            gaps.add(f"ИНН {role} «{inn}» {problem} ({expected})")
        elif person and not fio_of(party):
            gaps.add(f"ФИО {role}")
    if not person:
        raw_kpp = (party.kpp or "").strip().upper()
        if not raw_kpp:
            if kpp:
                gaps.add(f"КПП {role}")
        elif not KPP_RE.fullmatch(raw_kpp):
            if raw_kpp.isdigit() and len(raw_kpp) == 9:
                reason = "не проходит шаблон XSD: первые две цифры не могут быть 00"
            else:
                reason = "нужно 9 цифр, первые две не могут быть 00"
            gaps.add(f"КПП {role} «{raw_kpp}»: {reason}")
    if phone_limit and not phone(party.phone, phone_limit):
        gaps.add(f"телефон {role}")


def add_identity(parent, party: Party, *, ogrn: bool = False) -> None:
    """``ИдСв`` for a party whose tax ids have already been checked.

    ``ОГРН`` exists on the ПЭ type ``СвЮЛУч`` and is omitted for ЭЗЗ and ЭТрН.
    """
    holder = SubElement(parent, "ИдСв")
    inn = re.sub(r"\D", "", party.inn or "")
    if party.is_individual:
        person = SubElement(holder, "СвИП", {"ИННФЛ": inn})
        add_fio(person, party)
        return
    attrs = {"НаимОрг": party.name.strip(), "ИННЮЛ": inn}
    raw_kpp = (party.kpp or "").strip().upper()
    if KPP_RE.fullmatch(raw_kpp):
        attrs["КПП"] = raw_kpp
    raw_ogrn = re.sub(r"\D", "", party.ogrn or "")
    if ogrn and len(raw_ogrn) == 13:
        attrs["ОГРН"] = raw_ogrn
    SubElement(holder, "СвЮЛУч", attrs)


def add_address_info(
    parent,
    address: str,
    *,
    wrapper: str | None,
    info_tag: str,
    country_code: str,
    country_name: str = "",
) -> None:
    target = SubElement(parent, wrapper) if wrapper else parent
    attrs = {"КодСтр": country_code, "АдрТекст": address.strip()}
    if country_name:
        attrs["НаимСтр"] = country_name
    SubElement(target, info_tag, attrs)


def add_party_block(
    parent,
    tag: str,
    party: Party,
    *,
    contact_tag: str,
    phone_limit: int,
    with_address: bool,
    country_code: str,
) -> None:
    node = SubElement(parent, tag)
    add_identity(node, party)
    if with_address and (party.address or "").strip():
        add_address_info(
            node, party.address, wrapper="Адрес", info_tag="АдрИнф", country_code=country_code
        )
    contact = SubElement(node, contact_tag)
    SubElement(contact, "Тлф").text = phone(party.phone, phone_limit)


def norms(card: ShipmentCard) -> str:
    text = (card.special_conditions or "").strip()
    if text:
        return text
    for item in card.cargo_items:
        notes = (getattr(item, "sanitary_notes", None) or "").strip()
        if notes:
            return notes
    return ""


def require_choice(gaps: Gaps, value, allowed: set[str], label: str, blocked: set[str] | None = None) -> str:
    """A schema code the person chose. A value that needs a block we do not emit is refused."""
    text = "" if value is None else str(value).strip()
    if text not in allowed:
        gaps.add(label)
        return ""
    if text in (blocked or set()):
        gaps.add(f"{label}: значение «{text}» требует дополнительный блок, которого нет на карточке рейса")
        return ""
    return text


def require_bool_choice(gaps: Gaps, value, label: str, *, block_true: bool = False) -> str:
    if value is True or value is False:
        if value and block_true:
            gaps.add(f"{label}: значение «да» требует дополнительный блок, которого нет на карточке рейса")
            return ""
        return "1" if value else "0"
    return require_choice(gaps, value, {"0", "1"}, label, {"1"} if block_true else set())


def require_country_code(gaps: Gaps, value: str | None, label: str) -> str:
    text = (value or "").strip()
    if not re.fullmatch(r"\d{3}", text):
        gaps.add(label)
        return ""
    return text


def require_text(gaps: Gaps, value: str | None, label: str) -> None:
    if not (value or "").strip():
        gaps.add(label)


def require_date(gaps: Gaps, value, label: str) -> None:
    if not shown_date(value):
        gaps.add(label)


def flag01(value: str | None) -> str:
    text = (value or "").strip().casefold()
    if text in {"1", "да", "yes"}:
        return "1"
    if text in {"0", "нет", "no"}:
        return "0"
    return ""


def mass_method(value: str | None) -> str:
    text = (value or "").strip()
    if text in MASS_METHOD:
        return text
    if text in {"1", "2", "3"}:
        return "0" + text
    return ""
