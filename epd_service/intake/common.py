"""Shared text helpers for the intake parsers."""

from __future__ import annotations

import os
import re
import zipfile
from datetime import date, datetime
from xml.etree import ElementTree as ET

_LATIN_TO_CYRILLIC = str.maketrans({
    "A": "А", "B": "В", "C": "С", "E": "Е", "H": "Н", "K": "К",
    "M": "М", "O": "О", "P": "Р", "T": "Т", "X": "Х", "Y": "У",
    "a": "А", "b": "В", "c": "С", "e": "Е", "h": "Н", "k": "К",
    "m": "М", "o": "О", "p": "Р", "t": "Т", "x": "Х", "y": "У",
})
_LEGAL_FORMS = {"ооо", "оао", "пао", "зао", "ао", "ип", "нкп"}
# INN is embedded only in the hyphenated Kontur form ``2BM-<INN>-...``.
# Other operator codes (2MH, 2BK, 2AE, 2BE, …) are still valid participant ids.
_EDO_INN_RE = re.compile(r"^2BM-(\d{10}|\d{12})(?:\D|$)", re.IGNORECASE)
_EDO_KPP_RE = re.compile(r"^2BM-(\d{10})-(\d{9})(?:\D|$)", re.IGNORECASE)
_BARE_EDO_RE = re.compile(r"(?<![A-Za-z0-9])(2(?:BM|BE|MH|BK|AE)[A-Za-z0-9-]{8,})(?![A-Za-z0-9])", re.IGNORECASE)
_INN_KPP_RE = re.compile(
    r"ИНН\s*/\s*КПП\s*[:.]?\s*(\d{10}|\d{12})\s*/\s*(\d{9})\b",
    re.IGNORECASE,
)
_INN_RE = re.compile(r"ИНН\s*[:.]?\s*(\d{10}|\d{12})\b", re.IGNORECASE)
_KPP_RE = re.compile(r"КПП\s*[:.]?\s*(\d{9})\b", re.IGNORECASE)
_EDO_ID_RE = re.compile(
    r"(?<!\w)(?:(?:ID|идентификатор)\s+(?:участника\s+)?(?:ЭДО|ЭПД)|(?:ЭДО|ЭПД)(?:\s*[-–]?\s*ID)?)(?:[ \t]+(?:грузополучател[яь]|грузоотправител[яь]|заказчика|экспедитора|исполнителя))?\s*[:№]?\s*"
    r"([0-9][A-Z0-9]{2}[A-Z0-9-]+)(?!\w)",
    re.IGNORECASE,
)
_OGRNIP_RE = re.compile(r"ОГРНИП\s*[:.]?\s*(\d{15})\b", re.IGNORECASE)
_OGRN_TYPO_RE = re.compile(r"ОРГНИП\s*[:.]?\s*(\d{15})\b", re.IGNORECASE)
_OGRN_RE = re.compile(r"ОГРН(?!ИП)\s*[:.]?\s*(\d{13})\b", re.IGNORECASE)
_PHONE_RE = re.compile(
    r"тел(?:ефон)?\.?\s*[:.]?\s*"
    r"(\+\d[\d\-\s()]{8,}\d|\(\d{3,5}\)[\d\-\s()]{5,}\d|\d[\d\-\s()]{8,}\d)",
    re.IGNORECASE,
)
_BARE_PHONE_RE = re.compile(
    r"(?<!\d)(\+7[\s\-]?\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}"
    r"|8[\s\-]\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2})(?!\d)"
)
_DATE_RE = re.compile(r"(\d{1,2})[.](\d{1,2})[.](\d{2,4})")
_TIME_RANGE_RE = re.compile(
    r"(\d{1,2})(?:[:.,](\d{2}))?\s*[-–—]\s*(\d{1,2})(?:[:.,](\d{2}))?"
)
_FROM_TO_RE = re.compile(
    r"(?:^|[\s,(])(?:с|c)\s*(\d{1,2})(?:[:.,](\d{2}))?\s*(?:до|[-–—])\s*(\d{1,2})(?:[:.,](\d{2}))?",
    re.IGNORECASE,
)
_UNTIL_RE = re.compile(
    r"(\d{1,2})(?:[:.,](\d{2}))?\s+до\s+(\d{1,2})(?:[:.,-](\d{2}))?",
    re.IGNORECASE,
)
_LUNCH_RE = re.compile(
    r"обед\s*(\d{1,2})(?:[:.,](\d{2}))?\s*[-–—]\s*(\d{1,2})(?:[:.,](\d{2}))?",
    re.IGNORECASE,
)
_SINGLE_CLOCK_RE = re.compile(r"(\d{1,2})[:.,](\d{2})")
_WEIGHT_RE = re.compile(r"(\d[\d\s]*(?:[.,]\d+)?)\s*кг", re.IGNORECASE)
_VOLUME_RE = re.compile(
    r"(\d[\d\s]*(?:[.,]\d+)?)\s*(?:м\s*\.?\s*куб|м3|м³|куб)",
    re.IGNORECASE,
)

SCAN_WARNING = (
    "Файл выглядит как скан без текстового слоя. "
    "Распознать данные нельзя — вставьте текст или заполните поля вручную. "
    "Значения не подставлены."
)
# Shown when the file was decoded as bytes, or the extracted layer is junk.
# There is no OCR in this service: a photo or a scan without a text layer
# cannot be read, and the raw bytes must never land in «Распознано».
UNREADABLE_WARNING = (
    "Не удалось распознать текст. "
    "Загрузите Excel или вставьте текст вручную. "
    "Скан и фото без текстового слоя здесь не читаются, байты файла не показываются."
)

_PDF_TOKEN_RE = re.compile(r"%PDF|endstream|endobj|/FlateDecode|/Filter\b|startxref")
_STREAM_RUN_RE = re.compile(r"(?:[-+]?\d+(?:\.\d+)?[\s]+){6,}")
_EXCEL_EXTENSIONS = {".xls", ".xlsx", ".xlsm"}


def fold(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "")).casefold().replace("ё", "е").strip()


def clean_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()


def digits(value) -> str:
    return re.sub(r"\D", "", str(value or ""))


def edo_inn(edo_id: str) -> str:
    match = _EDO_INN_RE.match(re.sub(r"\s+", "", edo_id or ""))
    return match.group(1) if match else ""


def edo_kpp(edo_id: str) -> str:
    """9-digit KPP from a legal-entity 2BM-<INN10>-<KPP9>-... id. Empty for IP."""
    match = _EDO_KPP_RE.match(re.sub(r"\s+", "", edo_id or ""))
    return match.group(2) if match else ""


def valid_inn_checksum(inn: str) -> bool:
    """Official Russian INN checksum for 10- and 12-digit numbers."""
    num = digits(inn)
    if len(num) == 10:
        weights = (2, 4, 10, 3, 5, 9, 4, 6, 8)
        check = sum(int(num[i]) * weights[i] for i in range(9)) % 11 % 10
        return check == int(num[9])
    if len(num) == 12:
        w1 = (7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
        w2 = (3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
        c1 = sum(int(num[i]) * w1[i] for i in range(10)) % 11 % 10
        c2 = sum(int(num[i]) * w2[i] for i in range(11)) % 11 % 10
        return c1 == int(num[10]) and c2 == int(num[11])
    return False


def apply_edo_kpp(party: dict, warnings: list[str] | None = None, *, label: str = "") -> None:
    """Fill empty KPP from 2BM-<INN10>-<KPP9>-...; warn if it disagrees with an explicit KPP."""
    if not isinstance(party, dict):
        return
    code = compact_edo(party.get("edo_id") or "")
    kpp_from_edo = edo_kpp(code)
    if not kpp_from_edo:
        return
    inn = digits(party.get("inn") or "")
    if len(inn) == 12 or party.get("type") == "ИП":
        return
    embedded = edo_inn(code)
    if embedded and inn and embedded != inn:
        return
    current = digits(party.get("kpp") or "")
    if not current:
        party["kpp"] = kpp_from_edo
    elif current != kpp_from_edo and warnings is not None:
        who = f" ({label})" if label else ""
        note = (
            f"КПП{who} {current} расходится с КПП из идентификатора ЭДО ({kpp_from_edo}). "
            "Оставлен КПП из карточки, проверьте."
        )
        if note not in warnings:
            warnings.append(note)


def compact_edo(value: str) -> str:
    return re.sub(r"\s+", "", value or "")


def soften_caps(text: str) -> str:
    """Title-case shouted words. Legal forms stay uppercase. Mixed case stays."""

    def replace(match: re.Match) -> str:
        word = match.group(0)
        if word.casefold() in _LEGAL_FORMS:
            return word.upper()
        letters = re.sub(r"[^A-Za-zА-Яа-яЁё]", "", word)
        if letters and letters == letters.upper() and 1 < len(letters) <= 4:
            return word
        if letters and letters == letters.upper() and len(letters) > 1:
            return word[:1] + word[1:].lower()
        return word

    return re.sub(r"[A-Za-zА-Яа-яЁё]+", replace, text or "")


def short_party_name(name: str) -> str:
    clean = soften_caps(clean_text(name))
    individual = re.match(
        r"^(?:ИП|Индивидуальный предприниматель)\s+(.+)$",
        clean,
        flags=re.IGNORECASE,
    )
    if individual:
        parts = re.sub(r"[«»\"']", "", individual.group(1)).split()
        if len(parts) >= 3:
            return f"ИП {parts[0]} {parts[1][:1]}.{parts[2][:1]}."
        if len(parts) == 2:
            return f"ИП {parts[0]} {parts[1][:1]}."
        return f"ИП {parts[0]}" if parts else "ИП"
    stripped = re.sub(
        r"^(?:ООО|ОАО|ПАО|ЗАО|АО|НКП)\s+",
        "",
        clean,
        count=1,
        flags=re.IGNORECASE,
    )
    stripped = re.sub(r"[«»\"']", "", stripped).strip(" ,")
    return stripped or clean or "Контрагент"


def normalize_name_key(name: str) -> str:
    text = fold(soften_caps(name))
    text = text.replace("«", "").replace("»", "").replace('"', "").replace("'", "")
    text = re.sub(r"\b(ооо|оао|пао|зао|ао|нкп|ип|индивидуальный предприниматель)\b", " ", text)
    return re.sub(r"\s+", " ", text).strip()


_IP_NAME = re.compile(r"^(?:ип|индивидуальный предприниматель)\b", re.IGNORECASE)
_COMPANY_NAME = re.compile(r"^(?:ооо|ао|пао|зао|оао|нко|ано)\b", re.IGNORECASE)


def explicit_party_kind(type_text: str) -> str:
    folded = fold(type_text or "")
    if not folded:
        return ""
    if folded in {"ип", "фл"} or "индивидуальн" in folded or "физическ" in folded:
        return "ИП"
    if folded in {"юл"} or "юридическ" in folded:
        return "ЮЛ"
    return ""


def classify_party(name: str, inn: str, type_text: str = "") -> str:
    """ИП only when the name or an explicit type says so. Twelve digits are not enough."""
    explicit = explicit_party_kind(type_text)
    if explicit:
        return explicit
    cleaned = (name or "").strip()
    if _IP_NAME.match(cleaned):
        return "ИП"
    if _COMPANY_NAME.match(cleaned):
        return "ЮЛ"
    if len(digits(inn)) == 12:
        return ""
    if cleaned or digits(inn):
        return "ЮЛ"
    return ""


_PARTNER_CARD = re.compile(
    r"^\s*карта\s+партн[её]ра\s+(?:полное\s+наименование\s+)?(?P<full>.+?)"
    r"(?:\s+краткое\s+наименование\s+(?P<short>.+))?\s*$",
    re.IGNORECASE,
)


def clean_partner_card_name(name: str) -> str:
    """«Карта партнера Полное наименование X Краткое наименование Y» is X.

    A 1С partner card pasted into the name cell keeps its captions. Only the
    captions are dropped; the name itself is not changed.
    """
    text = (name or "").strip()
    match = _PARTNER_CARD.match(text)
    if not match:
        return text
    return match.group("full").strip() or text


def needs_ip_confirm(name: str, inn: str, type_text: str = "") -> bool:
    if explicit_party_kind(type_text):
        return False
    cleaned = (name or "").strip()
    if _IP_NAME.match(cleaned) or _COMPANY_NAME.match(cleaned):
        return False
    return len(digits(inn)) == 12


_CARD_HEADER_RE = re.compile(
    r"полн\w*\s+или\s+сокращ\w*\s+наименован\w*(?:\s+предприят\w*)?"
    r"(?:\s*\([^)]*регистрац[^)]*\))?",
    re.IGNORECASE,
)
_LONG_FORMS = (
    (re.compile(r"обществ\w*\s+с\s+ограниченн\w*\s+ответственност\w*", re.IGNORECASE), "ООО"),
    (re.compile(r"публичн\w*\s+акционерн\w*\s+обществ\w*", re.IGNORECASE), "ПАО"),
    (re.compile(r"акционерн\w*\s+обществ\w*", re.IGNORECASE), "АО"),
    (re.compile(r"индивидуальн\w*\s+предпринимател\w*", re.IGNORECASE), "ИП"),
)
_EMAIL_RE = re.compile(r"[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}", re.IGNORECASE)
_ADDRESS_LABEL_RE = re.compile(
    r"(фактический\s+адрес|почтовый\s+адрес|юридический\s+адрес|юр\.?\s*адрес|адрес)\s*[:.]?\s*",
    re.IGNORECASE,
)
_ADDRESS_PREFIX_RE = re.compile(
    r"^(?:юридический\s+адрес|юр\.?\s*адрес|адрес\s+регистрации|адрес\s+места\s+жительства|регистрации)\s*[:.]?\s*",
    re.IGNORECASE,
)
_ADDRESS_STOP_RE = re.compile(
    r"фактический\s+адрес|почтовый\s+адрес|адрес\s+электронной\s+почты|электронной\s+почты"
    r"|e-?mail|эл\.?\s*почт\w*|контактный\s+телефон|\bтелефон\b|\bтел\.?\s*[:\d+]|\bинн\b|\bкпп\b|\bогрн(?:ип)?\b",
    re.IGNORECASE,
)


def clean_party_address(address: str) -> str:
    """Keep only the legal address, dropping partner-card prefixes and trailing requisites."""
    flat = re.sub(r"\s+", " ", clean_text(address)).strip()
    if not flat:
        return ""
    flat = _ADDRESS_PREFIX_RE.sub("", flat)
    stop = _ADDRESS_STOP_RE.search(flat)
    if stop:
        flat = flat[: stop.start()]
    return flat.strip(" ;,:")


def parse_enterprise_card(text: str) -> dict | None:
    """A registration questionnaire pasted instead of a one-line party.

    Service headings are dropped. A spelled-out legal form becomes ООО, АО,
    ПАО or ИП. The legal address is kept; the actual and postal addresses are not.
    """
    raw = clean_text(text).replace("\r", "\n")
    flat = re.sub(r"\s+", " ", raw).strip()
    if not flat:
        return None
    form_match = None
    short_form = ""
    for pattern, short in _LONG_FORMS:
        found = pattern.search(flat)
        if found:
            form_match = found
            short_form = short
            break
    has_header = bool(_CARD_HEADER_RE.search(flat))
    if form_match is None and not has_header:
        return None
    if form_match is None:
        return None
    tail = flat[form_match.end():].strip(" ;,")
    quoted = re.match(r"[«\"']([^»\"']+)[»\"']", tail)
    if quoted:
        proper = quoted.group(1).strip()
    else:
        proper = re.split(r"\s*(?:;|,|\bИНН\b|\bОГРН\b|\bАдрес\b)", tail, maxsplit=1, flags=re.IGNORECASE)[0]
        proper = proper.strip(" ;,")
    if proper:
        name = f"{short_form} {proper}" if short_form == "ИП" else f"{short_form} «{proper}»"
    else:
        name = short_form
    combined = _INN_KPP_RE.search(flat)
    inn = combined.group(1) if combined else ""
    kpp = combined.group(2) if combined else ""
    if not inn:
        inn_match = _INN_RE.search(flat)
        inn = inn_match.group(1) if inn_match else ""
    if not kpp:
        kpp_match = _KPP_RE.search(flat)
        kpp = kpp_match.group(1) if kpp_match else ""
    ogrnip = _OGRNIP_RE.search(flat) or _OGRN_TYPO_RE.search(flat)
    ogrn = ogrnip or _OGRN_RE.search(flat)
    phone = _PHONE_RE.search(flat)
    email = _EMAIL_RE.search(flat)
    address = _legal_address(flat)
    index = ""
    postal = re.search(r"\b(\d{6})\b", address)
    if postal:
        index = postal.group(1)
    party = {
        "name": name,
        "inn": inn,
        "kpp": kpp,
        "ogrn": ogrn.group(1) if ogrn else "",
        "address": address,
        "index": index,
        "phone": _clean_phone(phone.group(1)) if phone else "",
        "type": classify_party(name, inn),
    }
    if email:
        party["email"] = email.group(0)
    return party


def _legal_address(flat: str) -> str:
    for match in _ADDRESS_LABEL_RE.finditer(flat):
        label = fold(match.group(1))
        if label.startswith("фактич") or label.startswith("почтов"):
            continue
        rest = flat[match.end():]
        stop = _ADDRESS_STOP_RE.search(rest)
        address = rest[: stop.start()] if stop else rest
        return clean_party_address(address).rstrip(".")
    return ""


def format_forwarder_requisites(party: dict | None) -> str:
    """``ООО «…», ИНН …, индекс, адрес Телефон: …``. Missing parts are left out."""
    record = party or {}
    name = clean_text(record.get("name"))
    inn = clean_text(record.get("inn"))
    index = clean_text(record.get("index"))
    address = clean_text(record.get("address"))
    phone = clean_text(record.get("phone"))
    parts = []
    if name:
        parts.append(name)
    if inn:
        parts.append(f"ИНН {inn}")
    if index and address and re.match(rf"^\s*{re.escape(index)}(?:\D|$)", address):
        place = address
    else:
        place = ", ".join(item for item in (index, address) if item)
    if place:
        parts.append(place)
    line = ", ".join(parts)
    if phone:
        line = f"{line} Телефон: {phone}".strip()
    return line


def format_client_requisites(party: dict | None) -> str:
    """``ООО «…»; ИНН/КПП: …/…; Юр. Адрес: …; Телефон: …``."""
    record = party or {}
    name = clean_text(record.get("name"))
    inn = clean_text(record.get("inn"))
    kpp = clean_text(record.get("kpp"))
    address = clean_text(record.get("address"))
    phone = clean_text(record.get("phone"))
    parts = []
    if name:
        parts.append(name)
    if inn and kpp:
        parts.append(f"ИНН/КПП: {inn}/{kpp}")
    elif inn:
        parts.append(f"ИНН/КПП: {inn}")
    elif kpp:
        parts.append(f"ИНН/КПП: {kpp}")
    if address:
        parts.append(f"Юр. Адрес: {address}")
    if phone:
        parts.append(f"Телефон: {phone}")
    return "; ".join(parts)


def format_signatory_line(party: dict | None) -> str:
    record = party or {}
    position = clean_text(record.get("signatory_position"))
    name = clean_text(record.get("name"))
    short = clean_text(record.get("signatory_short")) or clean_text(record.get("signatory_fio"))
    left = " ".join(item for item in (position, name) if item)
    if short:
        return f"{left} _________________ {short}".strip()
    return left


def party_from_blob(text: str) -> dict:
    """Name, tax ids and address packed into one client-order cell."""
    raw = clean_text(text)
    edo_match = _EDO_ID_RE.search(raw)
    edo = {"edo_id": edo_match.group(1)} if edo_match else {}
    if edo_match:
        raw = _EDO_ID_RE.sub("", raw).strip(" ,;")
    else:
        bare_edo = _BARE_EDO_RE.search(raw)
        if bare_edo:
            edo = {"edo_id": bare_edo.group(1)}
    card = parse_enterprise_card(raw)
    if card is not None:
        merged = {**card, **edo}
        apply_edo_kpp(merged)
        return merged
    raw = raw.replace("\r", "\n")
    flat = re.sub(r"\s+", " ", raw).strip()
    combined = _INN_KPP_RE.search(flat)
    inn = None if combined else _INN_RE.search(flat)
    kpp = None if combined else _KPP_RE.search(flat)
    ogrnip = _OGRNIP_RE.search(flat) or _OGRN_TYPO_RE.search(flat)
    ogrn = ogrnip or _OGRN_RE.search(flat)
    phone = _PHONE_RE.search(flat) or _BARE_PHONE_RE.search(flat)
    address = ""
    address_match = re.search(
        r"(?:юридический\s+адрес|юр\.?\s*адрес|адрес\s+местонахождения|адрес)\s*[:.]?\s*(.+)",
        raw,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if address_match:
        address = re.split(
            r"\b(?:ИНН\s*/\s*КПП|ИНН|КПП|ОГРНИП|ОРГНИП|ОГРН|тел(?:ефон)?\.?)\b",
            address_match.group(1),
            maxsplit=1,
            flags=re.IGNORECASE,
        )[0]
        address = _trim_party_address(address)
    name = re.split(
        r"(?:,\s*)?\b(?:юр\.?\s*адрес|юридический\s+адрес|адрес\s+местонахождения|"
        r"адрес|ИНН\s*/\s*КПП|ИНН|КПП|ОГРН|тел(?:ефон)?\.?)\b",
        flat,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    name = re.sub(r"^для\s+оплаты\s+(?:без|с)\s+ндс\s*:?\s*", "", name, flags=re.IGNORECASE)
    name = name.strip(" ,;")
    glued = re.search(
        r"(?:,\s*|\s+)(?=\d{6}\b|[А-ЯЁа-яё\-]+\s+область\b)",
        name,
        flags=re.IGNORECASE,
    )
    if glued and name[: glued.start()].strip(" ,;"):
        tail_addr = name[glued.end():].strip(" ,;")
        name = name[: glued.start()].strip(" ,;")
        if not address and tail_addr:
            address = clean_party_address(tail_addr)
    inn_text = combined.group(1) if combined else (inn.group(1) if inn else "")
    kpp_text = combined.group(2) if combined else (kpp.group(1) if kpp else "")
    if not address:
        address = _address_after_ids(flat)
    kind = classify_party(name, inn_text)
    if name and re.search(r"[A-Za-zА-Яа-яЁё]", name):
        letters = re.sub(r"[^A-Za-zА-Яа-яЁё]", "", name)
        if letters and letters == letters.upper():
            name = soften_caps(name)
    index = ""
    if address:
        postal = re.search(r"\b(\d{6})\b", address)
        if postal:
            index = postal.group(1)
    party = {
        "name": name,
        "inn": inn_text,
        "kpp": kpp_text,
        "ogrn": ogrn.group(1) if ogrn else "",
        "address": address,
        "index": index,
        "phone": _clean_phone(phone.group(1)) if phone else "",
        "type": kind,
        **edo,
    }
    apply_edo_kpp(party)
    return party


def split_contact(value: str) -> tuple[str, str]:
    text = clean_text(value)
    phone = _PHONE_RE.search(text) or _BARE_PHONE_RE.search(text)
    if not phone:
        return text, ""
    name = (text[:phone.start()] + text[phone.end():]).strip(" ,;:()")
    return name, _clean_phone(phone.group(1))


def parse_iso_date(value) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = clean_text(value)
    iso = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", text)
    if iso:
        try:
            return date(int(iso.group(1)), int(iso.group(2)), int(iso.group(3)))
        except ValueError:
            return None
    match = _DATE_RE.search(text)
    if not match:
        return None
    day, month, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    if year < 100:
        year += 2000 if year < 70 else 1900
    try:
        return date(year, month, day)
    except ValueError:
        return None


def format_clock(hours: str, minutes: str | None) -> str:
    """``HH:MM`` inside 00:00–23:59. Anything else is an empty string."""
    try:
        hour = int(hours)
        minute = int(minutes or 0)
    except (TypeError, ValueError):
        return ""
    if hour < 0 or hour > 23 or minute < 0 or minute > 59:
        return ""
    return f"{hour:02d}:{minute:02d}"


def parse_schedule(text: str) -> dict:
    """``18.11.26 с 11-17 обед 13-14`` and ``до 20.11.26 Режим 8-17``.

    ``8 до 14-30`` is 08:00–14:30. ``14-30`` alone is 14:30, not an hour 30.
    A clock outside 00:00–23:59 is left empty.
    """
    raw = clean_text(text)
    result = {
        "date": "",
        "time_from": "",
        "time_to": "",
        "deadline": bool(re.match(r"до\b", fold(raw))),
        "lunch": "",
        "note": "",
    }
    if not raw:
        return result
    parsed = parse_iso_date(raw)
    if parsed:
        result["date"] = parsed.isoformat()
    lunch = _LUNCH_RE.search(raw)
    if lunch:
        start = format_clock(lunch.group(1), lunch.group(2))
        end = format_clock(lunch.group(3), lunch.group(4))
        if start and end:
            result["lunch"] = f"{start}-{end}"
    without_lunch = _LUNCH_RE.sub(" ", raw)
    without_date = _DATE_RE.sub(" ", without_lunch, count=1)
    window = _UNTIL_RE.search(without_date) or _FROM_TO_RE.search(without_date)
    if window:
        start = format_clock(window.group(1), window.group(2))
        end = format_clock(window.group(3), window.group(4))
        if start and end:
            result["time_from"] = start
            result["time_to"] = end
            result["note"] = without_date[window.end():].strip(" ,.;")
            return result
    dash = _TIME_RANGE_RE.search(without_date)
    if dash:
        start, end = _dash_clocks(*dash.groups())
        result["time_from"] = start
        result["time_to"] = end
        if start:
            result["note"] = without_date[dash.end():].strip(" ,.;")
        return result
    one = _SINGLE_CLOCK_RE.search(without_date)
    if one:
        result["time_from"] = format_clock(one.group(1), one.group(2))
    return result


def _dash_clocks(hours_from, minutes_from, hours_to, minutes_to) -> tuple[str, str]:
    """A dash is a window, except ``14-30`` (one clock) and ``11-00`` (11:00)."""
    if minutes_from is None and minutes_to is None:
        try:
            end_hour = int(hours_to)
        except (TypeError, ValueError):
            return "", ""
        if end_hour > 23:
            return format_clock(hours_from, hours_to), ""
        if end_hour == 0:
            return format_clock(hours_from, 0), ""
    return format_clock(hours_from, minutes_from), format_clock(hours_to, minutes_to)


def weight_and_volume(text: str) -> tuple[float | None, float | None]:
    def number(match: re.Match | None) -> float | None:
        if not match:
            return None
        cleaned = match.group(1).replace(" ", "").replace(",", ".")
        try:
            return float(cleaned)
        except ValueError:
            return None

    return number(_WEIGHT_RE.search(text or "")), number(_VOLUME_RE.search(text or ""))


def normalize_plate(value: str) -> tuple[str, list[str]]:
    """Cyrillic plate without spaces. Latin lookalikes are converted; other Latin letters are kept and flagged."""
    raw = re.sub(r"[\s\-]", "", clean_text(value)).upper()
    if not raw:
        return "", []
    converted = raw.translate(_LATIN_TO_CYRILLIC)
    warnings = []
    if converted != raw:
        changed = "".join(sorted({char for char, new in zip(raw, converted) if char != new}))
        warnings.append(
            f"Госномер «{raw}»: латинские буквы {changed} заменены на кириллические «{converted}»."
        )
    leftover = "".join(sorted({char for char in converted if "A" <= char <= "Z"}))
    if leftover:
        warnings.append(
            f"Госномер «{converted}» содержит латинские буквы ({leftover}), "
            "которые не похожи на кириллицу. Проверьте номер вручную."
        )
    return converted, warnings


def _plain_error(exc: BaseException) -> str:
    text = "".join(ch if ch.isprintable() else " " for ch in str(exc))
    text = re.sub(r"\s+", " ", text).strip()
    return text[:160] or "файл повреждён"


def sniff_bytes(data: bytes) -> str:
    """What the leading bytes actually are, regardless of the file name."""
    window = (data or b"")[:16].lstrip(b"\xef\xbb\xbf\r\n\t ")
    if window.startswith(b"%PDF"):
        return "pdf"
    if window.startswith(b"PK\x03\x04") or window.startswith(b"PK\x05\x06"):
        return "zip"
    if window.startswith(b"\xd0\xcf\x11\xe0"):
        return "ole"
    if (
        window.startswith(b"\xff\xd8\xff")
        or window.startswith(b"\x89PNG")
        or window.startswith(b"GIF8")
        or window.startswith(b"BM")
        or window.startswith(b"II*\x00")
        or window.startswith(b"MM\x00*")
        or (window.startswith(b"RIFF") and b"WEBP" in (data or b"")[:16])
    ):
        return "image"
    sample = (data or b"")[:4096]
    if not sample:
        return "text"
    if b"\x00" in sample:
        return "binary"
    weird = sum(1 for byte in sample if byte < 9 or 13 < byte < 32)
    if weird / len(sample) > 0.05:
        return "binary"
    return "text"


def is_garbage_text(text: str) -> bool:
    """True when a string is a PDF dump or an unreadable text layer.

    Short requisites (an INN, a phone, a plate) are not garbage. A decoded
    content stream is: PDF tokens, replacement and control characters, a long
    run of positioning numbers, or letters from a CID font without ToUnicode.
    """
    sample = (text or "")[:12000]
    if not sample.strip():
        return False
    if _PDF_TOKEN_RE.search(sample):
        return True
    length = len(sample)
    controls = sum(1 for ch in sample if (ord(ch) < 32 and ch not in "\n\r\t") or ord(ch) == 0xFFFD)
    private = sum(1 for ch in sample if 0xE000 <= ord(ch) <= 0xF8FF or 0xFFF0 <= ord(ch) <= 0xFFFF)
    if controls >= 2 or (length and controls / length > 0.005):
        return True
    if private and private / length > 0.02:
        return True
    run = _STREAM_RUN_RE.search(sample)
    letters = [ch for ch in sample if ch.isalpha()]
    if run and len(run.group(0)) >= 24 and (not letters or len(letters) / length < 0.35):
        return True
    if length >= 160 and (not letters or len(letters) / length < 0.08):
        return True
    if not letters:
        return False
    familiar = 0
    exotic = False
    for ch in letters:
        code = ord(ch)
        if 0x0041 <= code <= 0x024F or 0x0400 <= code <= 0x04FF:
            familiar += 1
        elif code > 0x024F:
            exotic = True
    if familiar == 0 and exotic:
        return True
    return len(letters) >= 4 and familiar / len(letters) < 0.5


def _zip_office_kind(path: str) -> str:
    try:
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
    except (OSError, zipfile.BadZipFile):
        return ""
    if any(name.startswith("word/") for name in names):
        return "docx"
    if any(name.startswith("xl/") for name in names):
        return "excel"
    return ""


def document_kind(path: str) -> str:
    """pdf, excel, docx, text, or binary. Magic bytes win over the file name."""
    ext = os.path.splitext(path)[1].lower()
    try:
        with open(path, "rb") as handle:
            head = handle.read(8192)
    except OSError:
        return "binary"
    sniffed = sniff_bytes(head)
    if sniffed == "pdf":
        return "pdf"
    if sniffed == "image":
        return "binary"
    if sniffed == "ole":
        return "excel"
    if sniffed == "zip" or ext in {".xlsx", ".xlsm", ".docx"}:
        office = _zip_office_kind(path)
        if office:
            return office
        if ext == ".docx":
            return "docx"
        if ext in {".xlsx", ".xlsm"}:
            return "excel"
        if sniffed == "zip":
            return "binary"
    if ext == ".pdf":
        return "pdf"
    if ext in _EXCEL_EXTENSIONS:
        return "excel"
    if sniffed == "binary":
        return "binary"
    return "text"


def docx_text(path: str) -> str:
    """Paragraph text from a .docx. Word files are zip archives, not plain text."""
    namespace = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    try:
        with zipfile.ZipFile(path) as archive:
            xml = archive.read("word/document.xml")
    except (OSError, zipfile.BadZipFile, KeyError):
        return ""
    try:
        root = ET.fromstring(xml)
    except ET.ParseError:
        return ""
    paragraphs = []
    for paragraph in root.iter(f"{namespace}p"):
        chunks = [node.text or "" for node in paragraph.iter(f"{namespace}t")]
        paragraphs.append("".join(chunks))
    return "\n".join(paragraphs).strip()


def open_document(path: str) -> tuple[str, str, list[str]]:
    """Read a card the way its bytes require.

    A PDF always goes through the PDF extractor, even when the name is
    ``blob``, ``.bin`` or ``.txt``. Pictures and other binary files are not
    decoded as text.
    """
    kind = document_kind(path)
    if kind == "pdf":
        text, warnings = pdf_text(path)
        return kind, text, warnings
    if kind == "excel":
        return kind, "", []
    if kind == "docx":
        text = docx_text(path)
        if is_garbage_text(text):
            return "binary", "", [UNREADABLE_WARNING]
        if not text:
            return kind, "", ["Не удалось прочитать текст из файла Word."]
        return kind, text, []
    if kind == "binary":
        return kind, "", [UNREADABLE_WARNING]
    try:
        text = open(path, encoding="utf-8", errors="replace").read()
    except OSError:
        return "binary", "", [UNREADABLE_WARNING]
    if is_garbage_text(text):
        return "binary", "", [UNREADABLE_WARNING]
    return "text", text, []


def _blank_garbage(node) -> bool:
    replaced = False
    if isinstance(node, dict):
        for key, value in list(node.items()):
            if key == "warnings":
                continue
            if isinstance(value, str):
                if is_garbage_text(value):
                    node[key] = ""
                    replaced = True
            elif isinstance(value, (dict, list)):
                replaced = _blank_garbage(value) or replaced
    elif isinstance(node, list):
        for index, value in enumerate(node):
            if isinstance(value, str) and is_garbage_text(value):
                node[index] = ""
                replaced = True
            elif isinstance(value, (dict, list)):
                replaced = _blank_garbage(value) or replaced
    return replaced


def guard_payload(payload: dict) -> dict:
    """Last line of defence: a recognition response never carries binary junk."""
    if not isinstance(payload, dict):
        return payload
    replaced = _blank_garbage(payload)
    entities = payload.get("entities")
    if isinstance(entities, list):
        kept = []
        for entity in entities:
            if isinstance(entity, dict) and (entity.get("name") or entity.get("inn")):
                kept.append(entity)
            else:
                replaced = True
        if len(kept) != len(entities):
            payload["entities"] = kept
            selected = payload.get("selected_inn") or ""
            if selected and not any(item.get("inn") == selected for item in kept):
                payload["selected_inn"] = kept[0].get("inn", "") if kept else ""
    if replaced and UNREADABLE_WARNING not in (payload.get("warnings") or []):
        payload.setdefault("warnings", []).append(UNREADABLE_WARNING)
    return payload


def pdf_text(path: str) -> tuple[str, list[str]]:
    warnings: list[str] = []
    try:
        from pypdf import PdfReader
    except ImportError:
        return "", ["Не установлен разбор PDF (pypdf). Вставьте текст вручную."]
    try:
        reader = PdfReader(path)
        if getattr(reader, "is_encrypted", False):
            try:
                reader.decrypt("")
            except Exception:
                return "", ["PDF защищён паролем, текст не прочитан. Вставьте текст вручную."]
        chunks = []
        for page in reader.pages:
            chunks.append(page.extract_text() or "")
        text = "\n".join(chunks).strip()
    except Exception as exc:
        return "", [f"Не удалось прочитать PDF: {_plain_error(exc)}. Вставьте текст вручную."]
    if not text:
        warnings.append(SCAN_WARNING)
        return "", warnings
    if is_garbage_text(text):
        return "", [UNREADABLE_WARNING]
    return text, warnings


def _trim_party_address(address: str) -> str:
    address = re.split(
        r"(?<!\d)(?:\+7[\s\-]?\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}"
        r"|8[\s\-]\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}|\(\d{3,5}\)[\d\-\s()]{5,}\d)",
        address,
        maxsplit=1,
    )[0]
    address = re.sub(r"\s+", " ", address).strip(" ,;")
    return address


def _address_after_ids(flat: str) -> str:
    """Postal address written right after the tax ids, without an «Адрес:» label."""
    tail = re.split(r"\bтел(?:ефон)?\.?\b", flat, maxsplit=1, flags=re.IGNORECASE)[0]
    tail = re.split(
        r"(?<!\d)(?:\+7[\s\-]?\(?\d{3}\)?|8[\s\-]\(?\d{3}\)?)",
        tail,
        maxsplit=1,
    )[0]
    match = re.search(r"(?:ИНН\s*/\s*КПП|ИНН|КПП|ОГРНИП|ОРГНИП|ОГРН)\b[^0-9]{0,12}(\d{6}\b.+)$", tail, flags=re.IGNORECASE)
    if not match:
        match = re.search(r"\b(\d{6}\b.+)$", tail)
        if not match:
            return ""
        # Don't treat a tax id itself as a postal code.
        if re.search(r"(?:ИНН|КПП|ОГРН)\s*[:.]?\s*$", tail[:match.start()], flags=re.IGNORECASE):
            return ""
    address = match.group(1) if match.lastindex else match.group(0)
    address = re.split(
        r"\b(?:ИНН\s*/\s*КПП|ИНН|КПП|ОГРНИП|ОРГНИП|ОГРН)\b",
        address,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    return _trim_party_address(address)


def _clean_phone(value: str) -> str:
    phone = re.sub(r"\s+", " ", value or "").strip(" ,;")
    phone = re.split(r"\s+2[A-Za-z]{2}", phone, maxsplit=1)[0].strip(" ,;")
    return phone


def whole_number(value) -> int | None:
    if value is None or value is False or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value)
    match = re.search(r"\d+", str(value))
    return int(match.group(0)) if match else None
