"""Driver and vehicle card from PDF text or a pasted block."""

from __future__ import annotations

import re

from .common import (
    SCAN_WARNING,
    UNREADABLE_WARNING,
    clean_text,
    guard_payload,
    is_garbage_text,
    normalize_plate,
    open_document,
    parse_iso_date,
    soften_caps,
)

_FIO_RE = re.compile(
    r"(?:водитель|фио(?:[ \t]+водителя)?)(?:\s*[:\-–]\s*|\t+)"
    r"((?:[А-ЯЁ][а-яё\-]+|[А-ЯЁ]{2,})(?:[ \t]+(?:[А-ЯЁ][а-яё\-]+|[А-ЯЁ]{2,})){1,2})",
    re.IGNORECASE,
)
_PHONE_RE = re.compile(
    r"(?:телефон|тел\.?)\s*[:\-–]?\s*(\+?[78][\d\-\s()]{8,}\d)",
    re.IGNORECASE,
)
_LINE_PHONE_RE = re.compile(
    r"^(?:\+7|8|7)[\s\-]?\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}$"
)
_DOB_RE = re.compile(
    r"(?:дата\s+рождения|д\.?\s*р\.?)\s*[:\-–]?\s*(\d{1,2}[./]\d{1,2}[./]\d{2,4})",
    re.IGNORECASE,
)
_DOB_SUFFIX_RE = re.compile(
    r"(\d{1,2}[./]\d{1,2}[./]\d{2,4})[ \t]*г\.?[ \t]*р\.(?!\w)",
    re.IGNORECASE,
)
_PASSPORT_ANCHOR_RE = re.compile(
    r"(?:паспорт\w*|сери[яи])\s*[:\-–]?\s*(?:сери[яи]\s*)?(\d{2}\s*\d{2})\s*(?:номер|№)?\s*(\d{6})",
    re.IGNORECASE,
)
_DEPT_RE = re.compile(
    r"(?:код\s+подразделения|к/п|к\.\s*п\.?)\s*[:\-–]?\s*(\d{3})\s*-?\s*(\d{3})",
    re.IGNORECASE,
)
_LICENSE_RE = re.compile(
    r"(?:водительск\w*\s+удостоверени\w*|в\s*/\s*у|вод\.?\s*уд\.?|ву|права)\s*[:№\-–]?\s*"
    r"(?:серия\s*)?(\d{2}\s*\d{2}|\d{4})\s*(?:номер\s*)?(\d{6})",
    re.IGNORECASE,
)
_LICENSE_DATE_RE = re.compile(
    r"(?:водительск\w*\s+удостоверени\w*|ву).{0,80}?(?:выдан[оа]?|от)\s*(\d{1,2}[./]\d{1,2}[./]\d{2,4})",
    re.IGNORECASE | re.DOTALL,
)
_MAKE_RE = re.compile(
    r"(?:марка(?:\s+и\s+модель)?(?:\s+(?:тс|машины|тягача))?|машина|тягач|автомобиль)"
    r"\s*[:\-–]?\s*([^\n:]*)",
    re.IGNORECASE,
)
_BRAND_RE = re.compile(
    r"\b(?:mercedes|sprinter|volvo|scania|man|daf|iveco|ford|peugeot|boxer|citroen|"
    r"fiat|ducato|renault|hyundai|kia|toyota|volkswagen|isuzu|hino|howo|shacman|"
    r"foton|sitrak|dongfeng|gazelle|transit|crafter|actros|камаз|kamaz|газель|"
    r"газ\b|маз\b|уаз\b|лада|ваз\b|зил\b)\b",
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
    r"(?:собственник(?:\s+тс)?|владелец(?:\s+тс)?)\s*[:\-–]?\s*(.+)",
    re.IGNORECASE,
)
_VIN_RE = re.compile(
    r"\b(?:vin(?:\s*[-–]?\s*код)?|вин)\b\s*[:№\-–]?\s*([A-HJ-NPR-Z0-9]{11,17})\b",
    re.IGNORECASE,
)
_COLOR_RE = re.compile(
    r"\bцвет(?:\s+(?:тс|авто|кузова|машины))?\b\s*[:\-–]?\s*([А-ЯЁа-яёA-Za-z\-]+(?:\s+[А-ЯЁа-яёA-Za-z\-]+)?)",
    re.IGNORECASE,
)
_MODEL_RE = re.compile(
    r"\bмодель(?:\s+(?:тс|авто|машины))?\b\s*[:\-–]?\s*([^\n,;]+)",
    re.IGNORECASE,
)
_STS_RE = re.compile(
    r"(?:стс|свидетельство\s+о\s+регистрации)\s*[:№\-–]?\s*([0-9A-Za-zА-Яа-яЁё][0-9A-Za-zА-Яа-яЁё \-]{3,24})",
    re.IGNORECASE,
)
_REG_RE = re.compile(
    r"\b(?:адрес\s+регистрации|прописка|прописан[ао]?|зарегистрирован\w*|регистрация)\b(?:[ \t]*[:\-–]\s*|[ \t]+)([^\n]+)",
    re.IGNORECASE,
)
_LINE_FIO_RE = re.compile(
    r"^([А-ЯЁ][а-яё\-]+)\s+([А-ЯЁ][а-яё\-]+)\s+([А-ЯЁ][а-яё\-]+)$"
)
_LINE_PLATE_RE = re.compile(
    r"^[A-Za-zА-Яа-яЁё]\s*\d{3}\s*[A-Za-zА-Яа-яЁё]{2}\s*\d{2,3}$"
)
_FIO_SKIP_RE = re.compile(
    r"^(?:собственник|владелец|автомобил|машин|марка|регистрац|паспорт|серия|код|"
    r"водительск|стс|тел|адрес)",
    re.IGNORECASE,
)


def parse_driver_file(path: str) -> dict:
    kind, text, warnings = open_document(path)
    if kind == "excel":
        return empty_driver([
            "Карточка водителя в Excel здесь не читается. Вставьте текст или загрузите PDF с текстовым слоем."
        ])
    if not text:
        return empty_driver(warnings or [SCAN_WARNING if kind == "pdf" else UNREADABLE_WARNING])
    parsed = parse_driver_text(text)
    parsed["warnings"] = list(warnings) + [item for item in parsed["warnings"] if item not in warnings]
    parsed["scan_without_text"] = False
    return guard_payload(parsed)


def parse_driver_text(text: str) -> dict:
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if is_garbage_text(raw):
        return empty_driver([UNREADABLE_WARNING])
    result = empty_driver()
    if not raw:
        result["warnings"].append("Текст карточки водителя пуст.")
        return result
    from .structured_text import is_structured_text, parse_structured_text

    if is_structured_text(raw):
        parsed = parse_structured_text(raw, default_section="driver")
        result["warnings"].extend(parsed["warnings"])
        result["driver"] = parsed["driver"]
        if not result["driver"].get("last_name") and not result["driver"].get("plate"):
            result["warnings"].append(
                "В тексте не найдены ФИО водителя и госномер. Заполните поля вручную — данные не выдуманы."
            )
        return guard_payload(result)
    flat = re.sub(r"[ \t]+", " ", raw)
    truck_plates = []
    for m in re.finditer(r"(?<![0-9A-Za-zА-Яа-яЁё])([A-Za-zА-Яа-яЁё]\s*\d{3}\s*[A-Za-zА-Яа-яЁё]{2}\s*\d{2,3})(?![0-9A-Za-zА-Яа-яЁё])", flat):
        norm, _ = normalize_plate(m.group(1))
        if norm and norm not in truck_plates:
            truck_plates.append(norm)
    if len(truck_plates) >= 2:
        result["warnings"].append(
            f"В тексте найдено несколько машин ({', '.join(truck_plates)}), взята первая. Разделите данные по рейсам."
        )
    driver = result["driver"]
    fio = _FIO_RE.search(raw) or _FIO_RE.search(flat)
    if fio:
        _split_fio(fio.group(1), driver)
    phone = _PHONE_RE.search(flat)
    if phone:
        driver["phone"] = re.sub(r"\s+", " ", phone.group(1)).strip()
    dob = _DOB_RE.search(flat) or _DOB_SUFFIX_RE.search(flat)
    if dob:
        parsed = parse_iso_date(dob.group(1))
        if parsed:
            driver["birth_date"] = parsed.isoformat()
    _apply_passport(flat, driver)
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
    if make and make.group(1).strip(" :.-"):
        cleaned_make = re.sub(r"^наименование\s+", "", _cut_tail(make.group(1)).strip(" :.-"), flags=re.IGNORECASE).strip(" :.-")
        if cleaned_make:
            driver["make"] = cleaned_make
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
    vin = _VIN_RE.search(flat)
    if vin:
        driver["vin"] = re.sub(r"[\s\-]+", "", vin.group(1)).upper()
    color = _COLOR_RE.search(flat)
    if color:
        driver["color"] = _cut_tail(color.group(1)).strip(" ,;.")
    model = _MODEL_RE.search(flat)
    if model:
        driver["model"] = _cut_tail(model.group(1)).strip(" ,;.")
    registration = _REG_RE.search(flat)
    if registration:
        driver["registration"] = _cut_tail(registration.group(1)).rstrip(".")
    _fill_unlabeled(raw, result)
    if not driver.get("last_name") and not driver.get("plate"):
        result["warnings"].append(
            "В тексте не найдены ФИО водителя и госномер. Заполните поля вручную — данные не выдуманы."
        )
    result["driver"] = {key: value for key, value in driver.items() if value not in ("", None)}
    return guard_payload(result)


def empty_driver(warnings: list | None = None) -> dict:
    scan = any("без текстового слоя" in item for item in (warnings or []))
    return {
        "warnings": list(warnings or []),
        "scan_without_text": scan,
        "driver": {},
    }


def _apply_passport(flat: str, driver: dict) -> None:
    match = _PASSPORT_ANCHOR_RE.search(flat)
    if not match:
        return
    driver["passport_series"] = re.sub(r"\s+", "", match.group(1))
    driver["passport_number"] = match.group(2)
    tail = flat[match.end():]
    issued = re.match(
        r"\s*,?\s*выдан(?:о|а)?\s+(.+)",
        tail,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if not issued:
        return
    body = re.split(
        r"(?:код\s+подразделения|к\s*/\s*п|в\s*/\s*у|вод\.?\s*уд|водительск|"
        r"адрес\s+регистрации|прописка|прописан\w*|зарегистрирован\w*|регистрац|автомобил|собственник|(?<!\w)стс(?!\w)|госномер)",
        issued.group(1),
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    date_match = re.search(r"(\d{1,2}[./]\d{1,2}[./]\d{2,4})", body)
    if date_match:
        parsed = parse_iso_date(date_match.group(1))
        if parsed:
            driver["passport_issued_date"] = parsed.isoformat()
        after = re.sub(r"^\s*г\.", "", body[date_match.end():], count=1, flags=re.IGNORECASE)
        body = body[:date_match.start()] + " " + after
    body = re.sub(r"\s+", " ", body).strip(" ,;.")
    if body:
        driver["passport_issued_by"] = body


def _fill_unlabeled(raw: str, result: dict) -> None:
    """Messenger paste: make, plate, FIO and phone each on their own line."""
    driver = result["driver"]
    for line in raw.splitlines():
        line = re.sub(r"\s+", " ", line).strip(" ,;")
        if not line:
            continue
        compact = re.sub(r"\s+", "", line)
        if not driver.get("plate") and _LINE_PLATE_RE.match(compact):
            plate, plate_warnings = normalize_plate(compact)
            driver["plate"] = plate
            result["warnings"].extend(plate_warnings)
            continue
        if not driver.get("phone") and _LINE_PHONE_RE.match(line):
            driver["phone"] = line
            continue
        name = _DOB_SUFFIX_RE.split(line, maxsplit=1)[0].rstrip(" ,;")
        if not driver.get("last_name") and _LINE_FIO_RE.fullmatch(soften_caps(name)) and not _FIO_SKIP_RE.match(name):
            _split_fio(name, driver)
            continue
        if not driver.get("make") and _looks_like_make(line):
            driver["make"] = line.strip(" :.-")


def _looks_like_make(line: str) -> bool:
    if _FIO_SKIP_RE.match(line) or _LINE_PLATE_RE.match(re.sub(r"\s+", "", line)):
        return False
    if re.search(r"\b(?:серия|паспорт|выдан|код|подраздел|телефон|инн)\b", line, re.IGNORECASE):
        return False
    if _BRAND_RE.search(line):
        return True
    return bool(
        re.fullmatch(r"[A-Za-z][A-Za-z0-9 .+\-/]{2,70}", line)
        and len(line.split()) >= 2
    )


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
