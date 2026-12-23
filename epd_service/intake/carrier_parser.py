"""Carrier requisites card: one PDF/text page may list several legal entities."""

from __future__ import annotations

import re

from .common import (
    SCAN_WARNING,
    UNREADABLE_WARNING,
    apply_edo_kpp,
    classify_party,
    clean_text,
    compact_edo,
    digits,
    edo_inn,
    fold,
    guard_payload,
    is_garbage_text,
    open_document,
    party_from_blob,
    soften_caps,
)

_SECTION_RE = re.compile(r"(?=Для\s+оплаты\s+(?:(?:БЕЗ|С)\s+НДС|(?:на\s+)?УСН))", re.IGNORECASE)
_FIELD_RE = re.compile(
    r"^(Полное\s+наименование(?:\s+(?:предприятия|организации))?|"
    r"Сокращ[её]нное\s+наименование(?:\s+(?:предприятия|организации))?|"
    r"ИНН|КПП|ОРГНИП|ОГРНИП|ОГРН|Номер\s+расч[её]тного\s+сч[её]та|Расч[её]тный\s+сч[её]т|"
    r"Наименование\s+учреждения\s+банка|Название\s+Банка|Банк|"
    r"Корр\.?\s*сч[её]т(?:\s+банка)?|К/с|БИК(?:\s+банка)?|"
    r"Юридический\s+адрес|Фактический\s+адрес(?:\s*\([^)]*\))?|Адрес|"
    r"Транспортный\s+ЭДО|ЭДО\s+СБИС|Код\s+АТИ|Генеральный\s+директор|Директор|"
    r"Телефон(?:\s*\([^)]*\))?|тел)\b\s*[:.]?\s*(.*)$",
    re.IGNORECASE,
)
_FIELD_KEYS = {
    "инн": "inn",
    "кпп": "kpp",
    "оргнип": "ogrn",
    "огрнип": "ogrn",
    "огрн": "ogrn",
    "расчетный счет": "bank_account",
    "название банка": "bank_name",
    "банк": "bank_name",
    "к/с": "bank_corr",
    "бик": "bank_bik",
    "бик банка": "bank_bik",
    "адрес": "address",
    "код ати": "ati_code",
    "генеральный директор": "signatory",
    "директор": "signatory",
    "телефон": "phone",
    "тел": "phone",
    "полное наименование": "name",
    "полное наименование предприятия": "name",
    "полное наименование организации": "name",
    "сокращенное наименование": "short_name",
    "сокращенное наименование предприятия": "short_name",
    "сокращенное наименование организации": "short_name",
    "юридический адрес": "address",
    "фактический адрес": "address_actual",
    "номер расчетного счета": "bank_account",
    "наименование учреждения банка": "bank_name",
    "корр.счет": "bank_corr",
    "корр.счет банка": "bank_corr",
    "корр счет": "bank_corr",
    "корр счет банка": "bank_corr",
    "эдо сбис": "edo_id",
    "транспортный эдо": "edo_id",
}


def parse_carrier_file(path: str, edo_id: str = "") -> dict:
    kind, text, warnings = open_document(path)
    if kind == "excel":
        result = empty_carrier([
            "Карточка перевозчика в Excel здесь не читается. "
            "Вставьте текст или загрузите PDF с текстовым слоем."
        ])
        result["edo_id"] = compact_edo(edo_id)
        return result
    if not text:
        result = empty_carrier(warnings or [SCAN_WARNING if kind == "pdf" else UNREADABLE_WARNING])
        result["edo_id"] = compact_edo(edo_id)
        return result
    parsed = parse_carrier_text(text, edo_id=edo_id)
    parsed["warnings"] = list(warnings) + [item for item in parsed["warnings"] if item not in warnings]
    return guard_payload(parsed)


def parse_carrier_text(text: str, edo_id: str = "") -> dict:
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    result = empty_carrier()
    result["edo_id"] = compact_edo(edo_id)
    if is_garbage_text(raw):
        result["warnings"].append(UNREADABLE_WARNING)
        return result
    if not raw:
        result["warnings"].append("Текст карточки перевозчика пуст.")
        return result
    from .structured_text import is_structured_text, parse_structured_text

    if is_structured_text(raw):
        parsed = parse_structured_text(raw, default_section="carrier", edo_id=edo_id)
        result["warnings"].extend(parsed["warnings"])
        entity = parsed["carrier"]
        if entity.get("inn") or entity.get("name"):
            result["entities"] = [entity]
            result["edo_id"] = compact_edo(edo_id or entity.get("edo_id") or "")
            _select_entity(result)
        else:
            result["warnings"].append("В тексте не найдены ИНН и наименование перевозчика.")
        if parsed["driver"]:
            result["driver"] = parsed["driver"]
        return guard_payload(result)
    chunks = [chunk.strip() for chunk in _SECTION_RE.split(raw) if chunk.strip()]
    if not chunks:
        chunks = [raw]
    entities = []
    for chunk in chunks:
        entity = _parse_chunk(chunk)
        if entity.get("inn") or entity.get("name"):
            entities.append(entity)
    if not entities:
        result["warnings"].append("В тексте не найдены ИНН и наименование перевозчика.")
        return result
    result["entities"] = entities
    for entity in entities:
        if entity.get("ogrn_label_typo"):
            result["warnings"].append(
                f"В карточке «{entity['name']}» написано «ОРГНИП» — прочитано как ОГРНИП {entity['ogrn']}."
            )
    _select_entity(result)
    return guard_payload(result)


def empty_carrier(warnings: list | None = None) -> dict:
    return {
        "warnings": list(warnings or []),
        "edo_id": "",
        "embedded_inn": "",
        "entities": [],
        "selected_inn": "",
    }


def choose_entity(parsed: dict, inn: str = "", edo_id: str = "") -> dict:
    """Return the entity the logist picked and attach the EDO id.

    A ``2BM-<INN>-...`` id is attached only when that INN is this entity's.
    Any other operator id (``2MH...``, ``2BK...``, ``2AE...``) is attached as-is.
    """
    entities = list(parsed.get("entities") or [])
    wanted = digits(inn) or (parsed.get("selected_inn") or "")
    entity = next((item for item in entities if item.get("inn") == wanted), None)
    if entity is None and len(entities) == 1:
        entity = entities[0]
    if entity is None:
        return {}
    chosen = dict(entity)
    code = compact_edo(edo_id or parsed.get("edo_id") or "")
    embedded = edo_inn(code)
    if code and (not embedded or embedded == chosen.get("inn")):
        chosen["edo_id"] = code
        apply_edo_kpp(chosen)
    else:
        chosen["edo_id"] = ""
    return chosen


def _select_entity(result: dict) -> None:
    entities = result["entities"]
    code = result["edo_id"]
    embedded = edo_inn(code)
    result["embedded_inn"] = embedded
    if embedded:
        matches = [item for item in entities if item.get("inn") == embedded]
        if len(matches) == 1:
            result["selected_inn"] = matches[0]["inn"]
            matches[0]["edo_id"] = code
            apply_edo_kpp(matches[0], result["warnings"], label="перевозчика")
            others = [item["name"] for item in entities if item.get("inn") != embedded]
            if others:
                result["warnings"].append(
                    f"Идентификатор ЭДО содержит ИНН {embedded}. "
                    f"Выбрана карточка «{matches[0]['name']}». "
                    f"Другие организации на странице: {', '.join(others)}."
                )
            return
        result["warnings"].append(
            f"ИНН {embedded} из идентификатора ЭДО не найден среди карточек на странице. "
            "Выберите организацию вручную."
        )
        if len(entities) == 1:
            result["selected_inn"] = entities[0].get("inn") or ""
        return
    if len(entities) == 1:
        result["selected_inn"] = entities[0].get("inn") or ""
        if code:
            entities[0]["edo_id"] = code
        apply_edo_kpp(entities[0], result["warnings"], label="перевозчика")
        return
    names = ", ".join(item["name"] or item["inn"] for item in entities)
    result["warnings"].append(
        f"В карточке несколько организаций ({names}). Укажите идентификатор ЭДО или выберите нужную."
    )


def _parse_chunk(chunk: str) -> dict:
    header = ""
    lines = []
    for line in chunk.splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if not header and re.match(r"для\s+оплаты", stripped, re.IGNORECASE):
            header = stripped
            continue
        lines.append(stripped)
    entity = {
        "vat_mode": _vat_mode(header),
        "name": "",
        "inn": "",
        "kpp": "",
        "ogrn": "",
        "address": "",
        "index": "",
        "phone": "",
        "bank_account": "",
        "bank_name": "",
        "bank_bik": "",
        "bank_corr": "",
        "ati_code": "",
        "signatory_fio": "",
        "signatory_position": "",
        "type": "",
        "edo_id": "",
    }
    current = ""
    name_lines = []
    for line in lines:
        match = _FIELD_RE.match(line)
        if match:
            label = fold(re.sub(r"\s*\([^)]*\)\s*$", "", match.group(1)))
            current = _FIELD_KEYS.get(label, "")
            value = match.group(2).strip()
            if current == "signatory":
                entity["signatory_position"] = soften_caps(match.group(1).strip())
                entity["signatory_fio"] = soften_caps(value)
            elif current:
                entity[current] = _append(entity.get(current, ""), value)
            continue
        if current == "address":
            entity["address"] = _append(entity["address"], line)
            continue
        if current in {"bank_name", "bank_corr", "bank_account"} and not _FIELD_RE.match(line):
            # A wrapped account number or street number stays with the previous field
            # only when it does not look like a new company name.
            if current != "bank_name" or re.search(r"\d", line):
                entity[current] = _append(entity[current], line)
                continue
        if re.match(r"\d{6}\b", line) and not entity["address"]:
            entity["address"] = line
            current = "address"
            continue
        if not entity["name"] and not any(entity.get(key) for key in ("inn", "kpp", "ogrn", "address", "edo_id", "phone", "ati_code")):
            if ":" not in line or re.match(r"^(?:ооо|ао|пао|ип|индивидуальный предприниматель)\b", line, re.IGNORECASE):
                name_lines.append(line)
            continue
        if current:
            entity[current] = _append(entity.get(current, ""), line)
    if name_lines:
        entity["name"] = soften_caps(" ".join(name_lines))
    entity["inn"] = digits(entity["inn"])[:12]
    entity["kpp"] = digits(entity["kpp"])[:9]
    entity["ogrn"] = digits(entity["ogrn"])[:15]
    entity["bank_account"] = digits(entity["bank_account"])[:20]
    entity["bank_bik"] = digits(entity["bank_bik"])[:9]
    entity["bank_corr"] = digits(entity["bank_corr"])[:20]
    entity["ati_code"] = digits(entity["ati_code"])
    entity["address"] = re.sub(r"\s+", " ", entity["address"]).strip(" ,")
    _fill_inline_requisites(chunk, entity)
    entity["address"] = re.sub(r"\s+", " ", entity["address"]).strip(" ,")
    from .structured_text import clean_phone_value, normalize_ip_entity

    if entity.get("address_actual") and not entity["address"]:
        entity["address"] = entity["address_actual"]
    if entity["phone"]:
        entity["phone"] = clean_phone_value(entity["phone"])
    if entity.get("edo_id"):
        entity["edo_id"] = compact_edo(re.sub(r"^\s*ID\s+", "", entity["edo_id"], flags=re.IGNORECASE))
    postal = re.search(r"\b(\d{6})\b", entity["address"])
    if postal:
        entity["index"] = postal.group(1)
    entity["bank_name"] = soften_caps(re.sub(r"\s+", " ", entity["bank_name"]).strip())
    entity["type"] = classify_party(entity["name"], entity["inn"])
    normalize_ip_entity(entity, chunk)
    if not entity["vat_mode"]:
        entity["vat_mode"] = _vat_mode(chunk)
    apply_edo_kpp(entity)
    if entity["ogrn"] and "оргнип" in fold(chunk):
        entity["ogrn_label_typo"] = True
    return entity


def _fill_inline_requisites(chunk: str, entity: dict) -> None:
    """One pasted line often carries name, INN, address and phone together."""
    name_fold = fold(entity.get("name") or "")
    polluted = bool(re.search(r"\b(?:инн|адрес|тел)\b", name_fold))
    inline = polluted or not entity.get("inn") or "инн/кпп" in fold(chunk)
    blob = party_from_blob(re.sub(r"\s+", " ", chunk))
    if blob.get("edo_id"):
        entity["edo_id"] = blob["edo_id"]
    if not blob.get("inn") and not blob.get("name"):
        return
    if not inline:
        if blob.get("phone") and not entity.get("phone"):
            entity["phone"] = blob["phone"]
        return
    for key in ("name", "inn", "kpp", "ogrn", "address", "index", "phone"):
        if blob.get(key):
            entity[key] = blob[key]
    if blob.get("type"):
        entity["type"] = blob["type"]


def _vat_mode(header: str) -> str:
    folded = fold(header)
    if re.search(r"\bбез\s+ндс\b", folded):
        return "без НДС"
    if re.search(r"\bс\s+ндс\b", folded):
        return "с НДС"
    if re.search(r"\bусн\b", folded):
        return "УСН"
    return ""


def _append(current: str, extra: str) -> str:
    extra = clean_text(extra)
    if not extra:
        return current or ""
    if not current:
        return extra
    return f"{current} {extra}"
