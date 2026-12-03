"""Driver and vehicle card from PDF text or a pasted block."""

from __future__ import annotations

import os
import re

from .common import SCAN_WARNING, clean_text, normalize_plate, parse_iso_date, pdf_text, soften_caps

_FIO_RE = re.compile(
    r"(?:водитель|фио(?:[ \t]+водителя)?)\s*[:\-–]\s*"
    r"((?:[А-ЯЁ][а-яё\-]+|[А-ЯЁ]{2,})(?:[ \t]+(?:[А-ЯЁ][а-яё\-]+|[А-ЯЁ]{2,})){1,2})",
    re.IGNORECASE,
)
_PHONE_RE = re.compile(
    r"(?:телефон|тел\.?)\s*[:\-–]?\s*(\+?[78][\d\-\s()]{8,}\d)",
    re.IGNORECASE,
)
_DOB_RE = re.compile(
    r"(?:дата\s+рождения|д\.?\s*р\.?)\s*[:\-–]?\s*(\d{1,2}[./]\d{1,2}[./]\d{2,4})",
    re.IGNORECASE,
)
_PASSPORT_RE = re.compile(
    r"сери[яи]\s*(\d{4})\s*(?:номер|№)\s*(\d{6})\s*,?\s*"
    r"выдан(?:о|а)?\s+(.+?)\s+(\d{1,2}[./]\d{1,2}[./]\d{2,4})",
    re.IGNORECASE | re.DOTALL,
)
_DEPT_RE = re.compile(
    r"(?:код\s+подразделения|к/п|к\.\s*п\.?)\s*[:\-–]?\s*(\d{3})\s*-?\s*(\d{3})",
    re.IGNORECASE,
)
_LICENSE_RE = re.compile(
    r"(?:водительск\w*\s+удостоверени\w*|ву)\s*[:№\-–]?\s*"
    r"(?:серия\s*)?(\d{2}\s*\d{2}|\d{4})\s*(?:номер\s*)?(\d{6})",
    re.IGNORECASE,
)
_LICENSE_DATE_RE = re.compile(
    r"(?:водительск\w*\s+удостоверени\w*|ву).{0,80}?(?:выдан[оа]?|от)\s*(\d{1,2}[./]\d{1,2}[./]\d{2,4})",
    re.IGNORECASE | re.DOTALL,
)
_MAKE_RE = re.compile(
    r"(?:марка(?:\s+и\s+модель)?(?:\s+(?:тс|машины|тягача))?|машина|тягач)\s*[:\-–]\s*(.+)",
    re.IGNORECASE,
)
_PLATE_RE = re.compile(
    r"(?:госномер|гос\.?\s*номер|номер\s+(?:тс|машины)|рег\.?\s*знак)\s*[:\-–]\s*"
    r"([A-Za-zА-Яа-яЁё]\s*\d{3}\s*[A-Za-zА-Яа-яЁё]{2}\s*\d{2,3})",
    re.IGNORECASE,
)
_BARE_PLATE_RE = re.compile(
    r"\b([A-Za-zА-Яа-яЁё]\s*\d{3}\s*[A-Za-zА-Яа-яЁё]{2}\s*\d{2,3})\b"
)
_OWNER_RE = re.compile(
    r"(?:собственник(?:\s+тс)?|владелец(?:\s+тс)?)\s*[:\-–]\s*(.+)",
    re.IGNORECASE,
)
_STS_RE = re.compile(
    r"(?:стс|свидетельство\s+о\s+регистрации)\s*[:№\-–]?\s*([0-9A-Za-zА-Яа-яЁё][0-9A-Za-zА-Яа-яЁё \-]{3,24})",
    re.IGNORECASE,
)
_REG_RE = re.compile(
    r"(?:адрес\s+регистрации|прописка|зарегистрирован\w*)\s*[:\-–]\s*(.+)",
    re.IGNORECASE,
)


def parse_driver_file(path: str) -> dict:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        text, warnings = pdf_text(path)
        if not text:
            return empty_driver(warnings or [SCAN_WARNING])
        parsed = parse_driver_text(text)
        parsed["warnings"] = list(warnings) + list(parsed["warnings"])
        parsed["scan_without_text"] = False
        return parsed
    if ext in {".xls", ".xlsx", ".xlsm"}:
        return empty_driver([
            "Карточка водителя в Excel здесь не читается. Вставьте текст или загрузите PDF с текстовым слоем."
        ])
    text = open(path, encoding="utf-8", errors="replace").read()
    return parse_driver_text(text)


def parse_driver_text(text: str) -> dict:
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    result = empty_driver()
    if not raw:
        result["warnings"].append("Текст карточки водителя пуст.")
        return result
    flat = re.sub(r"[ \t]+", " ", raw)
    driver = result["driver"]
    fio = _FIO_RE.search(flat)
    if fio:
        _split_fio(fio.group(1), driver)
    phone = _PHONE_RE.search(flat)
    if phone:
        driver["phone"] = re.sub(r"\s+", " ", phone.group(1)).strip()
    dob = _DOB_RE.search(flat)
    if dob:
        parsed = parse_iso_date(dob.group(1))
        if parsed:
            driver["birth_date"] = parsed.isoformat()
    passport = _PASSPORT_RE.search(flat)
    if passport:
        driver["passport_series"] = passport.group(1)
        driver["passport_number"] = passport.group(2)
        issued_by = passport.group(3) or ""
        issued_by = re.split(
            r"\b(?:код\s+подразделения|к/п|адрес\s+регистрации|прописка|водительск)\b",
            issued_by,
            maxsplit=1,
            flags=re.IGNORECASE,
        )[0]
        issued_by = re.sub(r"[,;]\s*$", "", re.sub(r"\s+", " ", issued_by)).strip(" ,;")
        if issued_by:
            driver["passport_issued_by"] = issued_by
        if passport.group(4):
            issued = parse_iso_date(passport.group(4))
            if issued:
                driver["passport_issued_date"] = issued.isoformat()
    dept = _DEPT_RE.search(flat)
    if dept:
        driver["passport_dept_code"] = f"{dept.group(1)}-{dept.group(2)}"
    license_match = _LICENSE_RE.search(flat)
    if license_match:
        driver["license_series"] = re.sub(r"\s+", "", license_match.group(1))
        driver["license_number"] = license_match.group(2)
    license_date = _LICENSE_DATE_RE.search(flat)
    if license_date:
        parsed = parse_iso_date(license_date.group(1))
        if parsed:
            driver["license_date"] = parsed.isoformat()
    make = _MAKE_RE.search(flat)
    if make:
        driver["make"] = _cut_tail(make.group(1))
    plate_match = _PLATE_RE.search(flat) or _BARE_PLATE_RE.search(flat)
    if plate_match:
        plate, plate_warnings = normalize_plate(plate_match.group(1))
        driver["plate"] = plate
        result["warnings"].extend(plate_warnings)
    owner = _OWNER_RE.search(flat)
    if owner:
        driver["owner_name"] = soften_caps(_cut_tail(owner.group(1)))
    sts = _STS_RE.search(flat)
    if sts:
        driver["sts"] = re.sub(r"\s+", " ", sts.group(1)).strip(" ,;")
    registration = _REG_RE.search(flat)
    if registration:
        driver["registration"] = _cut_tail(registration.group(1))
    if not driver.get("last_name") and not driver.get("plate"):
        result["warnings"].append(
            "В тексте не найдены ФИО водителя и госномер. Заполните поля вручную — данные не выдуманы."
        )
    result["driver"] = {key: value for key, value in driver.items() if value not in ("", None)}
    return result


def empty_driver(warnings: list | None = None) -> dict:
    scan = any("без текстового слоя" in item for item in (warnings or []))
    return {
        "warnings": list(warnings or []),
        "scan_without_text": scan,
        "driver": {},
    }


def _split_fio(value: str, driver: dict) -> None:
    parts = soften_caps(clean_text(value)).split()
    if not parts:
        return
    driver["last_name"] = parts[0]
    if len(parts) > 1:
        driver["first_name"] = parts[1]
    if len(parts) > 2:
        driver["middle_name"] = " ".join(parts[2:])


def _cut_tail(value: str) -> str:
    text = value.strip()
    text = re.split(
        r"\n|(?=\b(?:госномер|стс|собственник|владелец|телефон|паспорт|водитель)\b)",
        text,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    return re.sub(r"\s+", " ", text).strip(" ,;")
