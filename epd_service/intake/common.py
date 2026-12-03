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
_EDO_INN_RE = re.compile(r"^2BM-(\d{10}|\d{12})(?:\D|$)", re.IGNORECASE)
_INN_RE = re.compile(r"ИНН\s*[:.]?\s*(\d{10}|\d{12})\b", re.IGNORECASE)
_KPP_RE = re.compile(r"КПП\s*[:.]?\s*(\d{9})\b", re.IGNORECASE)
_OGRNIP_RE = re.compile(r"ОГРНИП\s*[:.]?\s*(\d{15})\b", re.IGNORECASE)
_OGRN_TYPO_RE = re.compile(r"ОРГНИП\s*[:.]?\s*(\d{15})\b", re.IGNORECASE)
_OGRN_RE = re.compile(r"ОГРН(?!ИП)\s*[:.]?\s*(\d{13})\b", re.IGNORECASE)
_PHONE_RE = re.compile(r"тел(?:ефон)?\.?\s*[:.]?\s*(\+?\d[\d\-\s()]{5,}\d)", re.IGNORECASE)
_DATE_RE = re.compile(r"(\d{1,2})[.](\d{1,2})[.](\d{2,4})")
_TIME_RANGE_RE = re.compile(
    r"(\d{1,2})(?:[:.](\d{2}))?\s*[-–—]\s*(\d{1,2})(?:[:.](\d{2}))?"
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


def party_from_blob(text: str) -> dict:
    """Name, tax ids and address packed into one client-order cell."""
    raw = clean_text(text)
    raw = raw.replace("\r", "\n")
    flat = re.sub(r"\s+", " ", raw).strip()
    inn = _INN_RE.search(flat)
    kpp = _KPP_RE.search(flat)
    ogrnip = _OGRNIP_RE.search(flat) or _OGRN_TYPO_RE.search(flat)
    ogrn = ogrnip or _OGRN_RE.search(flat)
    phone = _PHONE_RE.search(flat)
    address = ""
    address_match = re.search(
        r"(?:юридический\s+адрес|юр\.?\s*адрес|адрес\s+местонахождения|адрес)\s*[:.]?\s*(.+)",
        raw,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if address_match:
        address = re.split(
            r"\b(?:ИНН|КПП|ОГРНИП|ОРГНИП|ОГРН|тел(?:ефон)?\.?)\b",
            address_match.group(1),
            maxsplit=1,
            flags=re.IGNORECASE,
        )[0]
        address = re.sub(r"\s+", " ", address).strip(" ,;")
    name = re.split(
        r"\b(?:юр\.?\s*адрес|юридический\s+адрес|адрес\s+местонахождения|адрес|ИНН|КПП|ОГРН)\b",
        flat,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    name = name.strip(" ,;")
    inn_text = inn.group(1) if inn else ""
    is_ip = bool(re.match(r"(?:ип|индивидуальный предприниматель)\b", name, re.IGNORECASE)) or len(inn_text) == 12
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
        "kpp": kpp.group(1) if kpp else "",
        "ogrn": ogrn.group(1) if ogrn else "",
        "address": address,
        "index": index,
        "phone": phone.group(1).strip() if phone else "",
        "type": "ИП" if is_ip else ("ЮЛ" if name or inn_text else ""),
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
    window = _TIME_RANGE_RE.search(without_date)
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


def whole_number(value) -> int | None:
    if value is None or value is False or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value)
    match = re.search(r"\d+", str(value))
    return int(match.group(0)) if match else None
