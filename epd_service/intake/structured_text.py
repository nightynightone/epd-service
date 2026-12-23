"""Strict «Label: value» parser for carrier, vehicle and driver cards (#41).

Triggered when the text contains a section header (#ПЕРЕВОЗЧИК, #ТС, #ВОДИТЕЛЬ)
or at least three lines of the form "Known label: value". Unknown lines are
never glued into the company name — they become warnings instead.
"""

from __future__ import annotations

import re

from .common import (
    apply_edo_kpp,
    classify_party,
    clean_text,
    compact_edo,
    digits,
    edo_inn,
    fold,
    normalize_plate,
    parse_iso_date,
    soften_caps,
    valid_inn_checksum,
)

TEMPLATE_TEXT = """#ПЕРЕВОЗЧИК
Тип: ИП
Наименование: ИП Образцов Пётр Учебнович
ИНН: 000000000000
КПП:
ОГРН: 000000000000000
Адрес: 190000, г. Примерск, ул. Учебная, д. 1
Телефон: +7-000-000-00-01
Код АТИ: 000000
ЭДО id: 2BM-000000000000-2026010100000000000000000000000
Налог: УСН
Подписант: Образцов П.У.
Должность:
Банк:
БИК:
Р/с:
К/с:
#ТС
Марка:
Модель:
VIN:
Цвет:
Госномер:
Прицеп:
Тип ТС:
Грузоподъёмность, т:
Объём, м3:
СТС:
#ВОДИТЕЛЬ
ФИО:
Дата рождения:
Телефон:
Паспорт: серия ... номер ...
Кем выдан:
Дата выдачи:
Код подразделения:
ВУ: серия ... номер ...
Дата ВУ:"""

_SECTION_MAP = {
    "перевозчик": "carrier",
    "тс": "vehicle",
    "транспорт": "vehicle",
    "автомобиль": "vehicle",
    "машина": "vehicle",
    "водитель": "driver",
}

_SECTION_RE = re.compile(r"^\s*#\s*([А-Яа-яЁёA-Za-z]+)\s*$")
_LINE_RE = re.compile(r"^\s*([^:\t\n]{2,64}?)(?:\s*:\s*|\t+)(.*)$")

_CARRIER_LABELS = {
    "тип": "type",
    "опф": "type",
    "наименование": "name",
    "название": "name",
    "фирма": "name",
    "организация": "name",
    "компания": "name",
    "перевозчик": "name",
    "авто/фирма": "name",
    "полное наименование": "name",
    "полное наименование предприятия": "name",
    "полное наименование организации": "name",
    "сокращенное наименование": "short_name",
    "сокращенное наименование предприятия": "short_name",
    "сокращенное наименование организации": "short_name",
    "короткое наименование": "short_name",
    "короткое имя": "short_name",
    "фактический адрес": "address_actual",
    "почтовый адрес": "address_actual",
    "номер расчетного счета": "bank_account",
    "наименование учреждения банка": "bank_name",
    "учреждение банка": "bank_name",
    "корр.счет": "bank_corr",
    "корр.счет банка": "bank_corr",
    "корр счет": "bank_corr",
    "корр счет банка": "bank_corr",
    "эдо сбис": "edo_id",
    "транспортный эдо": "edo_id",
    "система налогообложение": "vat_mode",
    "инн": "inn",
    "инн фирмы": "inn",
    "инн перевозчика": "inn",
    "кпп": "kpp",
    "кпп фирмы": "kpp",
    "огрн": "ogrn",
    "огрнип": "ogrn",
    "оргнип": "ogrn",
    "огрн/огрнип": "ogrn",
    "адрес": "address",
    "юр. адрес": "address",
    "юр адрес": "address",
    "юридический адрес": "address",
    "телефон": "phone",
    "тел": "phone",
    "тел.": "phone",
    "телефон фирмы": "phone",
    "код ати": "ati_code",
    "код в ати": "ati_code",
    "ати": "ati_code",
    "ati": "ati_code",
    "эдо id": "edo_id",
    "эдо": "edo_id",
    "id эдо": "edo_id",
    "идентификатор эдо": "edo_id",
    "идентификатор эпд": "edo_id",
    "идентификатор фирмы для этрн (контур)": "edo_id",
    "идентификатор фирмы для этрн": "edo_id",
    "идентификатор для этрн": "edo_id",
    "идентификатор контур": "edo_id",
    "контур эдо": "edo_id",
    "налог": "vat_mode",
    "сно": "vat_mode",
    "система налогообложения": "vat_mode",
    "ндс": "vat_mode",
    "подписант": "signatory_fio",
    "фио подписанта": "signatory_fio",
    "директор": "signatory_fio",
    "генеральный директор": "signatory_fio",
    "должность": "signatory_position",
    "должность подписанта": "signatory_position",
    "банк": "bank_name",
    "название банка": "bank_name",
    "наименование банка": "bank_name",
    "бик": "bank_bik",
    "бик банка": "bank_bik",
    "р/с": "bank_account",
    "р/счет": "bank_account",
    "расчетный счет": "bank_account",
    "к/с": "bank_corr",
    "к/счет": "bank_corr",
    "корр. счет": "bank_corr",
    "корреспондентский счет": "bank_corr",
    "e-mail": "email",
    "email": "email",
    "почта": "email",
    "эл. почта": "email",
}

_VEHICLE_LABELS = {
    "марка": "make",
    "марка тс": "make",
    "марка и модель": "make",
    "модель": "model",
    "модель тс": "model",
    "vin": "vin",
    "вин": "vin",
    "vin-код": "vin",
    "vin код": "vin",
    "номер кузова": "vin",
    "цвет": "color",
    "цвет тс": "color",
    "цвет авто": "color",
    "цвет кузова": "color",
    "автомобиль": "make",
    "машина": "make",
    "тягач": "make",
    "госномер": "plate",
    "гос. номер": "plate",
    "гос номер": "plate",
    "рег номер": "plate",
    "рег. номер": "plate",
    "регистрационный номер": "plate",
    "государственный регистрационный номер": "plate",
    "гос. рег. номер": "plate",
    "объем кузова": "volume_m3",
    "объем кузова, м3": "volume_m3",
    "объем кузова, м³": "volume_m3",
    "номер тс": "plate",
    "номер авто": "plate",
    "прицеп": "trailer_plate",
    "госномер прицепа": "trailer_plate",
    "полуприцеп": "trailer_plate",
    "тип тс": "body_type",
    "тип кузова": "body_type",
    "кузов": "body_type",
    "вид тс": "kind",
    "грузоподъемность": "capacity_t",
    "грузоподъемность, т": "capacity_t",
    "грузоподъемность т": "capacity_t",
    "г/п": "capacity_t",
    "гп": "capacity_t",
    "объем": "volume_m3",
    "объем, м3": "volume_m3",
    "объем, м³": "volume_m3",
    "объем м3": "volume_m3",
    "вместимость": "volume_m3",
    "вместимость, м3": "volume_m3",
    "стс": "sts",
    "свидетельство о регистрации": "sts",
    "вид владения": "ownership",
    "тип владения": "ownership",
    "владение": "ownership",
    "основание аренды": "lease_name",
    "договор аренды": "lease_name",
    "основание владения": "lease_name",
    "собственник": "owner_name",
    "собственник тс": "owner_name",
    "владелец": "owner_name",
    "владелец тс": "owner_name",
}

_DRIVER_LABELS = {
    "фио": "fio",
    "водитель": "fio",
    "фио водителя": "fio",
    "дата рождения": "birth_date",
    "д.р.": "birth_date",
    "др": "birth_date",
    "телефон": "phone",
    "тел": "phone",
    "тел.": "phone",
    "телефон водителя": "phone",
    "паспорт": "passport",
    "паспортные данные": "passport",
    "кем выдан": "passport_issued_by",
    "выдан": "passport_issued_by",
    "дата выдачи": "passport_issued_date",
    "дата выдачи паспорта": "passport_issued_date",
    "код подразделения": "passport_dept_code",
    "к/п": "passport_dept_code",
    "кп": "passport_dept_code",
    "ву": "license",
    "в/у": "license",
    "водительское удостоверение": "license",
    "права": "license",
    "дата ву": "license_date",
    "дата выдачи ву": "license_date",
    "дата прав": "license_date",
    "регистрация": "registration",
    "адрес регистрации": "registration",
    "прописка": "registration",
}

_ALL_LABELS = set(_CARRIER_LABELS) | set(_VEHICLE_LABELS) | set(_DRIVER_LABELS)

_OWNERSHIP_WORDS = {
    "собственность": "1",
    "совместная собственность": "2",
    "аренда": "3",
    "лизинг": "4",
    "безвозмездное пользование": "5",
}


_LABEL_PAREN_RE = re.compile(r"\s*\([^)]*\)\s*$")

def _norm_label(text: str) -> str:
    base = fold(text).rstrip(".:;")
    if base in _ALL_LABELS:
        return base
    stripped = _LABEL_PAREN_RE.sub("", base).strip(".:; ")
    return stripped if stripped in _ALL_LABELS else base


def is_structured_text(text: str) -> bool:
    """True if text uses #ПЕРЕВОЗЧИК/#ТС/#ВОДИТЕЛЬ sections or >=3 known 'label: value' lines."""
    if not text:
        return False
    hits = 0
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        sec = _SECTION_RE.match(line)
        if sec and fold(sec.group(1)) in _SECTION_MAP:
            return True
        if re.match(r"для\s+оплаты\s+(?:(?:без|с)\s+ндс|(?:на\s+)?усн)", line, re.IGNORECASE):
            return False
        pair = _LINE_RE.match(line)
        if pair and _norm_label(pair.group(1)) in _ALL_LABELS:
            hits += 1
            if hits >= 3:
                return True
    return False


def parse_structured_text(text: str, *, default_section: str = "carrier", edo_id: str = "") -> dict:
    """Parse strict 'Label: value' text into carrier, driver (incl. vehicle) and warnings."""
    carrier: dict = {}
    driver: dict = {}
    warnings: list[str] = []
    section = default_section

    for raw_line in (text or "").replace("\r\n", "\n").replace("\r", "\n").splitlines():
        line = raw_line.strip()
        if not line:
            continue
        sec = _SECTION_RE.match(line)
        if sec:
            mapped = _SECTION_MAP.get(fold(sec.group(1)))
            if mapped:
                section = mapped
                continue
            warnings.append(f"Не понял строку: {line}")
            continue

        pair = _LINE_RE.match(line)
        if not pair:
            warnings.append(f"Не понял строку: {line}")
            continue

        raw_label = pair.group(1).strip()
        label = _norm_label(raw_label)
        value = clean_text(pair.group(2))
        if not value:
            if label not in _ALL_LABELS:
                warnings.append(f"Не понял строку: {line}")
            continue

        target_sec, field = _resolve_label(label, section)
        if not field:
            warnings.append(f"Не понял строку: {line}")
            continue

        if target_sec == "carrier":
            _set_carrier_field(carrier, field, value, warnings)
        elif target_sec == "vehicle":
            _set_vehicle_field(driver, field, value, warnings)
        else:
            _set_driver_field(driver, field, value, warnings)

    if edo_id and not carrier.get("edo_id"):
        carrier["edo_id"] = compact_edo(edo_id)
    if carrier:
        _finalize_carrier(carrier, warnings)

    return {
        "carrier": {k: v for k, v in carrier.items() if v not in ("", None)},
        "driver": {k: v for k, v in driver.items() if v not in ("", None)},
        "warnings": warnings,
    }


def _resolve_label(label: str, section: str) -> tuple[str, str]:
    if section in ("vehicle", "driver") and label == "наименование":
        return "vehicle", "make"
    if section == "carrier" and label in _CARRIER_LABELS:
        return "carrier", _CARRIER_LABELS[label]
    if section == "vehicle" and label in _VEHICLE_LABELS:
        return "vehicle", _VEHICLE_LABELS[label]
    if section == "driver" and label in _DRIVER_LABELS:
        return "driver", _DRIVER_LABELS[label]
    if label in _VEHICLE_LABELS:
        return "vehicle", _VEHICLE_LABELS[label]
    if label in _DRIVER_LABELS and (section != "carrier" or label not in _CARRIER_LABELS):
        return "driver", _DRIVER_LABELS[label]
    if label in _CARRIER_LABELS:
        return "carrier", _CARRIER_LABELS[label]
    return "", ""


def _set_carrier_field(carrier: dict, field: str, value: str, warnings: list[str]) -> None:
    if field == "type":
        upper = value.upper()
        if "ИП" in upper:
            carrier["type"] = "ИП"
        elif "ФЛ" in upper:
            carrier["type"] = "ФЛ"
        else:
            carrier["type"] = "ЮЛ"
        return
    if field == "name":
        carrier["name"] = soften_caps(value)
        return
    if field == "inn":
        num = digits(value)
        if len(num) not in (10, 12):
            warnings.append(f"ИНН «{value}» должен содержать 10 или 12 цифр.")
        elif not valid_inn_checksum(num):
            warnings.append(f"Контрольная сумма ИНН {num} не сходится — проверьте цифры.")
        carrier["inn"] = num[:12]
        return
    if field == "kpp":
        num = digits(value)
        if len(num) != 9:
            warnings.append(f"КПП «{value}» должен содержать 9 цифр.")
        carrier["kpp"] = num[:9]
        return
    if field == "ogrn":
        num = digits(value)
        if len(num) not in (13, 15):
            warnings.append(f"ОГРН/ОГРНИП «{value}» должен содержать 13 или 15 цифр.")
        carrier["ogrn"] = num[:15]
        return
    if field == "edo_id":
        cleaned_edo = compact_edo(re.sub(r"^\s*ID\s+", "", value, flags=re.IGNORECASE))
        if cleaned_edo:
            prev = carrier.get("edo_id") or ""
            if not prev or cleaned_edo.upper().startswith(("2MH", "2BM")):
                carrier["edo_id"] = cleaned_edo
        return
    if field == "phone":
        cleaned_phone = clean_phone_value(value)
        if cleaned_phone and not carrier.get("phone"):
            carrier["phone"] = cleaned_phone
        return
    if field == "short_name":
        carrier["short_name"] = soften_caps(value)
        return
    if field == "address_actual":
        addr = re.sub(r"\s+", " ", value).strip(" ,")
        carrier["address_actual"] = addr
        if not carrier.get("address"):
            carrier["address"] = addr
            postal = re.search(r"\b(\d{6})\b", addr)
            if postal:
                carrier["index"] = postal.group(1)
        return
    if field == "ati_code":
        carrier["ati_code"] = digits(value)
        return
    if field in ("bank_account", "bank_corr"):
        carrier[field] = digits(value)[:20]
        return
    if field == "bank_bik":
        carrier["bank_bik"] = digits(value)[:9]
        return
    if field == "bank_name":
        carrier["bank_name"] = soften_caps(value)
        return
    if field == "signatory_fio":
        carrier["signatory_fio"] = soften_caps(value)
        return
    if field == "address":
        carrier["address"] = re.sub(r"\s+", " ", value).strip(" ,")
        postal = re.search(r"\b(\d{6})\b", carrier["address"])
        if postal:
            carrier["index"] = postal.group(1)
        return
    carrier[field] = value


_PHONE_EXTRACT_RE = re.compile(r"(\+?[78]\s*\(?\d{3}\)?[\s\-]*\d{3}[\s\-]*\d{2}[\s\-]*\d{2})")

def clean_phone_value(value: str) -> str:
    """Extract a clean Russian phone number without role prefixes or trailing notes."""
    raw = re.sub(r"\s+", " ", str(value or "")).strip(" ,;")
    raw = re.sub(r"^\([^)]{1,40}\)\s*", "", raw)
    match = _PHONE_EXTRACT_RE.search(raw)
    if match:
        return re.sub(r"\s+", " ", match.group(1)).strip()
    raw = re.sub(r"(?:индивидуальный\s+предприниматель\s+)?работает\s+без\s+печати.*$", "", raw, flags=re.IGNORECASE).strip(" ,;")
    return raw


def normalize_ip_entity(entity: dict, raw_text: str = "") -> None:
    """Detect ИП confidently and normalize name / short_name / signatory_fio."""
    name = re.sub(r"\s+", " ", str(entity.get("name") or "")).strip()
    short = re.sub(r"\s+", " ", str(entity.get("short_name") or "")).strip()
    # Strip leaked table label prefixes and duplicate short-name tails
    name = re.sub(r"^(?:полное\s+наименование(?:\s+(?:предприятия|организации))?)\s*[:\t ]*", "", name, flags=re.IGNORECASE).strip()
    tail = re.search(r"\bсокращ[её]нное\s+наименование(?:\s+(?:предприятия|организации))?\s*[:\t ]*(.+)$", name, flags=re.IGNORECASE)
    if tail:
        if not short:
            short = tail.group(1).strip()
        name = name[:tail.start()].strip()
    short = re.sub(r"^(?:сокращ[её]нное\s+наименование(?:\s+(?:предприятия|организации))?)\s*[:\t ]*", "", short, flags=re.IGNORECASE).strip()
    if name:
        entity["name"] = name
    if short:
        entity["short_name"] = short
    inn = digits(str(entity.get("inn") or ""))
    ogrn = digits(str(entity.get("ogrn") or ""))
    hay = fold(f"{name} {short} {raw_text}")
    is_ip = entity.get("type") == "ИП" or classify_party(name, inn) == "ИП"
    if not is_ip and len(inn) == 12 and (len(ogrn) == 15 or "индивидуальный предприниматель" in hay or re.search(r"\bип\b", hay)):
        is_ip = True
    if is_ip:
        entity["type"] = "ИП"
        cleaned = re.sub(r"(?:\s+|\s*[,;(]\s*)(?:на\s+)?УСН\)?$", "", name, flags=re.IGNORECASE).strip()
        person = re.sub(r"^(?:ИП|Индивидуальный\s+предприниматель)\s+", "", cleaned, flags=re.IGNORECASE).strip()
        if person:
            entity["name"] = f"ИП {person}"
            if not entity.get("signatory_fio") or "сокращ" in fold(str(entity.get("signatory_fio") or "")):
                entity["signatory_fio"] = person
            entity["signatory_position"] = "Индивидуальный предприниматель"
            if not short:
                parts = [p for p in person.split() if p]
                if len(parts) >= 3 and not parts[1].endswith("."):
                    entity["short_name"] = f"ИП {parts[0]} {parts[1][0]}.{parts[2][0]}."
                else:
                    entity["short_name"] = f"ИП {person}"
            else:
                short_person = re.sub(r"^(?:ИП|Индивидуальный\s+предприниматель)\s+", "", short, flags=re.IGNORECASE).strip()
                entity["short_name"] = f"ИП {short_person}" if short_person else f"ИП {person}"


def _finalize_carrier(carrier: dict, warnings: list[str]) -> None:
    normalize_ip_entity(carrier)
    if not carrier.get("type"):
        carrier["type"] = classify_party(carrier.get("name", ""), carrier.get("inn", ""))
    code = compact_edo(carrier.get("edo_id") or "")
    if code:
        carrier["edo_id"] = code
        embedded = edo_inn(code)
        if embedded and carrier.get("inn") and embedded != carrier["inn"]:
            warnings.append(
                f"ИНН в идентификаторе ЭДО ({embedded}) не совпадает с ИНН перевозчика ({carrier['inn']})."
            )
        apply_edo_kpp(carrier, warnings, label="перевозчика")
    if carrier.get("type") == "ИП" and not carrier.get("signatory_fio") and carrier.get("name"):
        person = re.sub(r"^(?:ИП|Индивидуальный предприниматель)\s+", "", carrier["name"], flags=re.IGNORECASE).strip()
        if person:
            carrier["signatory_fio"] = person
            carrier.setdefault("signatory_position", "Индивидуальный предприниматель")


def _set_vehicle_field(driver: dict, field: str, value: str, warnings: list[str]) -> None:
    if field == "plate":
        plate, plate_warnings = normalize_plate(value)
        driver["plate"] = plate
        warnings.extend(plate_warnings)
        return
    if field == "trailer_plate":
        plate, plate_warnings = normalize_plate(value)
        driver["trailer_plate"] = plate
        warnings.extend(plate_warnings)
        return
    if field == "make":
        driver["make"] = re.sub(r"^наименование\s+", "", value, flags=re.IGNORECASE).strip()
        return
    if field in ("capacity_t", "volume_m3"):
        match = re.search(r"\d+(?:[.,]\d+)?", value.replace(" ", ""))
        if match:
            num = float(match.group(0).replace(",", "."))
            if field == "capacity_t" and re.search(r"\bкг\b", value, re.IGNORECASE) and not re.search(r"\bт(?:онн|\b)", value, re.IGNORECASE):
                driver[field] = f"{num / 1000:g}"
            else:
                driver[field] = match.group(0).replace(",", ".")
        else:
            warnings.append(f"Не удалось прочитать число в поле «{field}»: {value}")
        return
    if field == "ownership":
        folded = fold(value)
        if folded in {"1", "2", "3", "4", "5"}:
            driver["ownership"] = folded
        else:
            for word, code in _OWNERSHIP_WORDS.items():
                if word in folded:
                    driver["ownership"] = code
                    return
            driver["ownership"] = value
        return
    if field == "vin":
        cleaned = re.sub(r"[\s\-]+", "", value).upper()
        if not re.fullmatch(r"[A-HJ-NPR-Z0-9]{17}", cleaned):
            warnings.append(f"VIN «{value}» обычно состоит из 17 латинских букв и цифр (без I, O, Q) — проверьте.")
        driver["vin"] = cleaned
        return
    if field == "owner_name":
        driver["owner_name"] = soften_caps(value)
        return
    driver[field] = value


def _set_driver_field(driver: dict, field: str, value: str, warnings: list[str]) -> None:
    if field == "fio":
        dob_m = re.search(r"[,;]?\s*(\d{1,2}[./]\d{1,2}[./]\d{2,4})(?:\s*г\.?\s*р\.?)?\s*$", value, re.IGNORECASE)
        clean_fio = value
        if dob_m:
            parsed_dob = parse_iso_date(dob_m.group(1))
            if parsed_dob and not driver.get("birth_date"):
                driver["birth_date"] = parsed_dob.isoformat()
            clean_fio = value[:dob_m.start()].strip(" ,;")
        parts = [p for p in re.split(r"\s+", clean_fio.strip()) if p]
        if len(parts) >= 2:
            driver["last_name"] = soften_caps(parts[0])
            driver["first_name"] = soften_caps(parts[1])
            if len(parts) >= 3:
                driver["middle_name"] = soften_caps(" ".join(parts[2:]))
        else:
            warnings.append(f"ФИО водителя должно содержать минимум фамилию и имя: «{value}».")
        return
    if field in ("birth_date", "passport_issued_date", "license_date"):
        parsed = parse_iso_date(value)
        if parsed:
            driver[field] = parsed.isoformat()
        else:
            warnings.append(f"Не удалось разобрать дату «{value}».")
        return
    if field == "passport":
        from .driver_parser import _DEPT_RE, _apply_passport

        match = re.search(r"(?:серия\s*)?(\d{2}\s*\d{2})\s*(?:номер|№)?\s*(\d{6})", value, re.IGNORECASE)
        if match:
            driver["passport_series"] = re.sub(r"\s+", "", match.group(1))
            driver["passport_number"] = match.group(2)
            _apply_passport(f"паспорт {value}", driver)
            dept = _DEPT_RE.search(value)
            if dept and not driver.get("passport_dept_code"):
                driver["passport_dept_code"] = f"{dept.group(1)}-{dept.group(2)}"
        else:
            warnings.append(f"Не удалось разобрать серию и номер паспорта: «{value}».")
        return
    if field == "passport_issued_by":
        lead_date = re.match(r"^(\d{1,2}[./]\d{1,2}[./]\d{2,4})\s*[,;]?\s*(.*)$", value)
        if lead_date:
            parsed_d = parse_iso_date(lead_date.group(1))
            if parsed_d and not driver.get("passport_issued_date"):
                driver["passport_issued_date"] = parsed_d.isoformat()
            rest = lead_date.group(2).strip(" ,;")
            if rest:
                driver["passport_issued_by"] = rest
            return
        driver["passport_issued_by"] = value
        return
    if field == "passport_dept_code":
        m = re.search(r"(\d{3})\s*[-–]?\s*(\d{3})", value)
        driver["passport_dept_code"] = f"{m.group(1)}-{m.group(2)}" if m else value
        return
    if field == "license":
        match = re.search(r"(?:серия\s*|№\s*)?([0-9A-Za-zА-Яа-я]{2}\s*[0-9A-Za-zА-Яа-я]{2})\s*(?:номер|№)?\s*(\d{6})", value, re.IGNORECASE)
        if match:
            driver["license_series"] = re.sub(r"\s+", "", match.group(1))
            driver["license_number"] = match.group(2)
            tail_txt = value[match.end():]
            date_m = re.search(r"(?:выдан[оа]?|от)\s*(\d{1,2}[./]\d{1,2}[./]\d{2,4})", tail_txt, re.IGNORECASE)
            if not date_m and not re.search(r"\bдо\b", tail_txt, re.IGNORECASE):
                date_m = re.search(r"(\d{1,2}[./]\d{1,2}[./]\d{2,4})", tail_txt)
            if date_m:
                parsed_d = parse_iso_date(date_m.group(1))
                if parsed_d:
                    driver["license_date"] = parsed_d.isoformat()
        else:
            warnings.append(f"Не удалось разобрать серию и номер ВУ: «{value}».")
        return
    driver[field] = value
