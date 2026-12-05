"""Shared text helpers for the intake parsers."""

from __future__ import annotations

import re
from datetime import date, datetime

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
_INN_KPP_RE = re.compile(
    r"ИНН\s*/\s*КПП\s*[:.]?\s*(\d{10}|\d{12})\s*/\s*(\d{9})\b",
    re.IGNORECASE,
)
_INN_RE = re.compile(r"ИНН\s*[:.]?\s*(\d{10}|\d{12})\b", re.IGNORECASE)
_KPP_RE = re.compile(r"КПП\s*[:.]?\s*(\d{9})\b", re.IGNORECASE)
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
    r"(\d{1,2})(?:[:.](\d{2}))?\s*[-–—]\s*(\d{1,2})(?:[:.](\d{2}))?"
)
_FROM_TO_RE = re.compile(
    r"(?:^|[\s,(])(?:с|c)\s*(\d{1,2})(?:[:.](\d{2}))?\s*(?:до|[-–—])\s*(\d{1,2})(?:[:.](\d{2}))?",
    re.IGNORECASE,
)
_LUNCH_RE = re.compile(
    r"обед\s*(\d{1,2})(?:[:.](\d{2}))?\s*[-–—]\s*(\d{1,2})(?:[:.](\d{2}))?",
    re.IGNORECASE,
)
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


def needs_ip_confirm(name: str, inn: str, type_text: str = "") -> bool:
    if explicit_party_kind(type_text):
        return False
    cleaned = (name or "").strip()
    if _IP_NAME.match(cleaned) or _COMPANY_NAME.match(cleaned):
        return False
    return len(digits(inn)) == 12


def party_from_blob(text: str) -> dict:
    """Name, tax ids and address packed into one client-order cell."""
    raw = clean_text(text)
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
    return {
        "name": name,
        "inn": inn_text,
        "kpp": kpp_text,
        "ogrn": ogrn.group(1) if ogrn else "",
        "address": address,
        "index": index,
        "phone": _clean_phone(phone.group(1)) if phone else "",
        "type": kind,
    }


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
    return f"{int(hours):02d}:{int(minutes or 0):02d}"


def parse_schedule(text: str) -> dict:
    """``18.11.26 с 11-17 обед 13-14`` and ``до 20.11.26 Режим 8-17``."""
    raw = clean_text(text)
    result = {
        "date": "",
        "time_from": "",
        "time_to": "",
        "deadline": bool(re.match(r"до\b", fold(raw))),
        "lunch": "",
    }
    if not raw:
        return result
    parsed = parse_iso_date(raw)
    if parsed:
        result["date"] = parsed.isoformat()
    lunch = _LUNCH_RE.search(raw)
    if lunch:
        result["lunch"] = (
            f"{format_clock(lunch.group(1), lunch.group(2))}-"
            f"{format_clock(lunch.group(3), lunch.group(4))}"
        )
    without_lunch = _LUNCH_RE.sub(" ", raw)
    without_date = _DATE_RE.sub(" ", without_lunch, count=1)
    # ``с 9:00 до 18:00`` and ``с 11-17``; a bare ``8-17`` still uses the dash form.
    window = _FROM_TO_RE.search(without_date) or _TIME_RANGE_RE.search(without_date)
    if window:
        result["time_from"] = format_clock(window.group(1), window.group(2))
        result["time_to"] = format_clock(window.group(3), window.group(4))
    return result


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
        return "", [f"Не удалось прочитать PDF: {exc}. Вставьте текст вручную."]
    if not text:
        warnings.append(SCAN_WARNING)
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
