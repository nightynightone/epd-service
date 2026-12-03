"""Client order → EPD-SHEET fields.

The real «ПЭ (клиент ТЭ)» sheet is label/value pairs: shipper on the left,
consignee on the right. PDF and pasted text use the same labels.
"""

from __future__ import annotations

import os
import re
from datetime import date, datetime

from ..adapters.epd_sheet import load_sheets
from .common import (
    SCAN_WARNING,
    clean_text,
    fold,
    parse_iso_date,
    parse_schedule,
    party_from_blob,
    pdf_text,
    weight_and_volume,
    whole_number,
)

_STALE_BANK_MARKERS = (
    "00000000000000000099",
    "000000099",
    "образец-банк",
    "образец банк",
)
_STALE_VAT_RE = re.compile(r"ндс\s*18\s*%", re.IGNORECASE)


def parse_order_file(path: str) -> dict:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        text, warnings = pdf_text(path)
        if not text:
            return _empty_order(warnings or [SCAN_WARNING])
        parsed = parse_order_text(text)
        parsed["warnings"] = list(warnings) + list(parsed["warnings"])
        return parsed
    if ext in {".xls", ".xlsx", ".xlsm"}:
        return parse_order_workbook(path)
    text = open(path, encoding="utf-8", errors="replace").read()
    return parse_order_text(text)


def parse_order_workbook(path: str) -> dict:
    sheets = load_sheets(path)
    sheet = _find_order_sheet(sheets)
    if sheet is None:
        return _empty_order(["В файле нет листа заявки с полями заказчика и маршрута."])
    return _parse_order_sheet(sheet)


def parse_order_text(text: str) -> dict:
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    result = _empty_order()
    if not raw:
        result["warnings"].append("Текст заявки пуст.")
        return result
    _note_stale_header(raw, result["warnings"])
    result["parties"]["client"] = _labeled_party(raw, ("заказчик",))
    result["parties"]["forwarder"] = _labeled_party(raw, ("исполнитель", "экспедитор"))
    shipper = _labeled_party(raw, ("грузоотправитель",))
    consignee = _labeled_party(raw, ("грузополучатель",))
    shipper_contact = _labeled_value(raw, ("контакт го", "конт.лицо го", "контакт грузоотправителя"))
    consignee_contact = _labeled_value(raw, ("контакт гп", "конт.лицо гп", "контакт грузополучателя"))
    shipper_phone = _labeled_value(raw, ("телефон го", "телефон грузоотправителя"))
    consignee_phone = _labeled_value(raw, ("телефон гп", "телефон грузополучателя"))
    if shipper_contact:
        shipper["contact_person"] = shipper_contact.strip()
    if shipper_phone:
        shipper["phone"] = shipper_phone.strip()
    if consignee_contact:
        consignee["contact_person"] = consignee_contact.strip()
    if consignee_phone:
        consignee["phone"] = consignee_phone.strip()
    result["parties"]["shipper"] = shipper
    result["parties"]["consignee"] = consignee
    if not shipper.get("inn") and result["parties"]["client"].get("inn"):
        result["parties"]["shipper"] = dict(result["parties"]["client"])
        if shipper_contact:
            result["parties"]["shipper"]["contact_person"] = shipper_contact.strip()
        if shipper_phone:
            result["parties"]["shipper"]["phone"] = shipper_phone.strip()

    shipment = result["shipment"]
    shipment["doc.city"] = _labeled_value(raw, ("город составления", "город"))
    shipment["doc.route"] = _labeled_value(raw, ("маршрут",))
    count = whole_number(_labeled_value(raw, ("количество тс", "кол-во и тип тс", "кол-во тс")))
    if count:
        shipment["doc.vehicle_count"] = count
    shipment["load.address"] = _labeled_value(raw, ("адрес погрузки",))
    shipment["unload.address"] = _labeled_value(raw, ("адрес разгрузки", "адрес выгрузки"))
    _apply_schedule(
        shipment,
        "load",
        _labeled_value(raw, ("дата/время погрузки", "дата погрузки")),
        result["warnings"],
    )
    _apply_schedule(
        shipment,
        "unload",
        _labeled_value(raw, ("дата/время разгрузки", "дата разгрузки", "дата/время выгрузки")),
        result["warnings"],
    )
    shipment["cargo.name"] = _labeled_value(raw, ("груз", "наименование груза"))
    shipment["cargo.dimensions"] = _labeled_value(raw, ("габариты",))
    weight_text = _labeled_value(raw, ("вес/объем", "вес/объём", "общий вес", "общий вес/объем"))
    weight, volume = weight_and_volume(weight_text)
    if weight is not None:
        shipment["cargo.weight_gross_kg"] = weight
    if volume is not None:
        shipment["cargo.volume_m3"] = volume
    shipment["cargo.packaging"] = _labeled_value(raw, ("упаковка", "вид упаковки")).strip()
    places = whole_number(_labeled_value(raw, ("мест", "кол-во мест", "количество мест")))
    if places:
        shipment["cargo.places"] = places
    shipment["cargo.loading_method"] = _labeled_value(raw, ("погрузка", "вид погрузки", "погрузка/выгрузка"))
    for key, labels in (
        ("cargo.temperature", ("температурный режим", "темпер")),
        ("cargo.seal", ("пломба", "наличие пломбы")),
        ("cargo.special_conditions", ("особые условия",)),
    ):
        value = _labeled_value(raw, labels)
        if value:
            shipment[key] = value
    order_date = parse_iso_date(_labeled_value(raw, ("дата заявки", "дата документа")))
    if order_date:
        result["order_date"] = order_date.isoformat()
    number = _labeled_value(raw, ("номер поручения", "номер заявки", "рейс"))
    if number and number not in {" ", "-"}:
        result["order_number"] = number.strip()
    _finish_parties(result)
    result["shipment"] = {key: value for key, value in shipment.items() if value not in ("", None)}
    return result


def _parse_order_sheet(sheet) -> dict:
    result = _empty_order()
    warnings = result["warnings"]
    section = "head"
    payment_text = ""
    header_bits = []

    for row in range(1, (sheet.max_row or 0) + 1):
        left = _cell_text(sheet, row, 1)
        left_value = _value_right(sheet, row, 1)
        right = _cell_text(sheet, row, 3)
        right_value = _value_right(sheet, row, 3)
        left_fold = fold(left)
        right_fold = fold(right)

        if row <= 3:
            for col in range(1, 5):
                bit = _cell_text(sheet, row, col)
                if bit:
                    header_bits.append(bit)

        if "грузоотправитель" in left_fold and "наименование" not in left_fold:
            section = "parties"
        elif "параметры груза" in left_fold:
            section = "cargo"
        elif "ставка" in left_fold:
            section = "rate"
        elif left_fold.startswith("5. транспорт") or left_fold == "транспорт":
            section = "transport"
        elif "подписи" in left_fold:
            section = "sign"

        if section == "head":
            if isinstance(sheet.cell(row, 1).value, (datetime, date)) and row <= 6:
                parsed = parse_iso_date(sheet.cell(row, 1).value)
                if parsed:
                    result["order_date"] = parsed.isoformat()
                city = _cell_text(sheet, row, 4)
                if city:
                    result["shipment"]["doc.city"] = city
            if "поручение" in left_fold or "расписка" in left_fold:
                number = clean_text(right_value if left_fold.count("№") == 0 else left_value)
                # The number sits in column D next to the title in column B.
                title_number = _cell_text(sheet, row, 4)
                if title_number.strip():
                    result["order_number"] = title_number.strip()
                elif number.strip():
                    result["order_number"] = number.strip()
            if "заказчик" in left_fold:
                result["parties"]["client"] = party_from_blob(_as_text(left_value))
            if "исполнитель" in right_fold or "экспедитор" in right_fold:
                result["parties"]["forwarder"] = party_from_blob(_as_text(right_value))
            if "кол-во" in left_fold and "тс" in left_fold:
                count = whole_number(left_value)
                if count:
                    result["shipment"]["doc.vehicle_count"] = count
            if "маршрут" in right_fold:
                result["shipment"]["doc.route"] = _as_text(right_value).strip()
            if "темпер" in left_fold:
                result["shipment"]["cargo.temperature"] = _as_text(left_value).strip()
            if "пломб" in left_fold:
                result["shipment"]["cargo.seal"] = _as_text(left_value).strip()
            if "особые условия" in left_fold:
                result["shipment"]["cargo.special_conditions"] = _as_text(left_value).strip()

        elif section == "parties":
            if "наименование" in left_fold:
                result["parties"]["shipper"] = party_from_blob(_as_text(left_value))
            if "наименование" in right_fold:
                result["parties"]["consignee"] = party_from_blob(_as_text(right_value))
            if "конт" in left_fold:
                result["parties"]["shipper"]["contact_person"] = _as_text(left_value).strip()
            if "конт" in right_fold:
                result["parties"]["consignee"]["contact_person"] = _as_text(right_value).strip()
            if "телефон" in left_fold:
                result["parties"]["shipper"]["phone"] = _as_text(left_value).strip()
            if "телефон" in right_fold:
                result["parties"]["consignee"]["phone"] = _as_text(right_value).strip()
            if "адрес погрузки" in left_fold:
                result["shipment"]["load.address"] = _as_text(left_value).strip()
            if "адрес разгрузки" in right_fold or "адрес выгрузки" in right_fold:
                result["shipment"]["unload.address"] = _as_text(right_value).strip()
            if "дата" in left_fold and "погруз" in left_fold:
                _apply_schedule(result["shipment"], "load", _as_text(left_value), warnings)
            if "дата" in right_fold and ("разгруз" in right_fold or "выгруз" in right_fold):
                _apply_schedule(result["shipment"], "unload", _as_text(right_value), warnings)

        elif section == "cargo":
            if "наименование" in left_fold:
                result["shipment"]["cargo.name"] = _as_text(left_value).strip()
            if "габарит" in right_fold:
                result["shipment"]["cargo.dimensions"] = _as_text(right_value).strip()
            if "вес" in left_fold:
                weight, volume = weight_and_volume(_as_text(left_value))
                if weight is not None:
                    result["shipment"]["cargo.weight_gross_kg"] = weight
                if volume is not None:
                    result["shipment"]["cargo.volume_m3"] = volume
            if "упаков" in left_fold:
                result["shipment"]["cargo.packaging"] = _as_text(left_value).strip()
            if "мест" in left_fold:
                places = whole_number(left_value)
                if places:
                    result["shipment"]["cargo.places"] = places
            if "погруз" in left_fold:
                result["shipment"]["cargo.loading_method"] = _as_text(left_value).strip()
            if "стоимость груза" in right_fold or "стоимость груза" in left_fold:
                amount = right_value if "стоимость груза" in right_fold else left_value
                if isinstance(amount, (int, float)) and not isinstance(amount, bool) and amount:
                    result["shipment"]["cargo.value_rub"] = float(amount)
            if "страхов" in left_fold:
                premium = left_value if left_value not in (None, "") else right_value
                if isinstance(premium, (int, float)) and not isinstance(premium, bool):
                    result["insurance_premium_rub"] = float(premium)
            if "сопровод" in left_fold:
                docs = _as_text(left_value).strip()
                if docs:
                    result["shipment"]["cargo.documents"] = docs

        elif section == "rate":
            if isinstance(left_value, str) and _STALE_VAT_RE.search(left_value):
                payment_text = left_value
            elif isinstance(sheet.cell(row, 2).value, str) and _STALE_VAT_RE.search(str(sheet.cell(row, 2).value)):
                payment_text = str(sheet.cell(row, 2).value)
            amount = sheet.cell(row, 1).value
            if isinstance(amount, (int, float)) and not isinstance(amount, bool):
                result["client_rate"] = float(amount)

        elif section == "transport":
            if "машина" in left_fold:
                result["vehicle_text"] = _as_text(left_value).strip()
            if "водитель" in left_fold and "удостовер" not in left_fold:
                result["driver_name"] = _as_text(left_value).strip()
            if "паспорт" in left_fold:
                result["driver_passport"] = _as_text(left_value).strip()
            if "телефон" in left_fold:
                result["driver_phone"] = _as_text(left_value).strip()

        elif section == "sign":
            if "исполнитель" in right_fold:
                result["forwarder_signatory_short"] = _as_text(right_value).strip()

    _note_stale_header("\n".join(header_bits), warnings)
    if payment_text or _STALE_VAT_RE.search("\n".join(header_bits)):
        _note_stale_vat(payment_text or "НДС 18%", warnings)
    elif payment_text:
        pass
    # The rate row is not part of the header. Scan the whole sheet for the stale VAT phrase
    # when the section walker already captured payment_text.
    if payment_text:
        _note_stale_vat(payment_text, warnings)

    if result["parties"]["shipper"].get("contact_person") or result["parties"]["consignee"].get("contact_person"):
        warnings.append(
            "Контакты склада из заявки относятся к рейсу. "
            "Если у компании в справочнике уже есть контакт, он не заменяется."
        )
    load_date = result["shipment"].get("load.date_from")
    if result["order_date"] and load_date and result["order_date"] != load_date:
        order_shown = _ru_date(result["order_date"])
        load_shown = _ru_date(load_date)
        warnings.append(
            f"Дата заявки {order_shown}. Дата погрузки {load_shown}. "
            "Дата документа не подменяется автоматически — проверьте поле «Дата документа»."
        )
    if not result["parties"]["client"].get("ogrn") and result["parties"]["client"].get("inn"):
        warnings.append("У заказчика в заявке нет ОГРН.")
    if result["parties"]["consignee"].get("inn") and not result["parties"]["consignee"].get("kpp"):
        warnings.append("У грузополучателя в заявке нет КПП.")
    if not result["parties"]["shipper"].get("inn") and result["parties"]["client"].get("inn"):
        copied = dict(result["parties"]["client"])
        copied["contact_person"] = result["parties"]["shipper"].get("contact_person", "")
        copied["phone"] = result["parties"]["shipper"].get("phone", "")
        result["parties"]["shipper"] = copied
    _finish_parties(result)
    result["shipment"] = {key: value for key, value in result["shipment"].items() if value not in ("", None)}
    return result


def _empty_order(warnings: list | None = None) -> dict:
    return {
        "warnings": list(warnings or []),
        "order_date": "",
        "order_number": "",
        "client_rate": None,
        "insurance_premium_rub": None,
        "shipment": {},
        "parties": {
            "client": {},
            "forwarder": {},
            "shipper": {},
            "consignee": {},
        },
        "vehicle_text": "",
        "driver_name": "",
        "driver_passport": "",
        "driver_phone": "",
        "forwarder_signatory_short": "",
    }


def _finish_parties(result: dict) -> None:
    for party in result["parties"].values():
        for key, value in list(party.items()):
            if isinstance(value, str):
                party[key] = value.strip()


def _find_order_sheet(sheets):
    preferred = []
    labeled = []
    for sheet in sheets:
        title = fold(sheet.title)
        if "пэ" in title and "клиент" in title:
            preferred.append(sheet)
        elif _looks_like_order(sheet):
            labeled.append(sheet)
    if preferred:
        return preferred[0]
    return labeled[0] if labeled else None


def _looks_like_order(sheet) -> bool:
    found = set()
    for row in range(1, min(sheet.max_row or 0, 45) + 1):
        for col in (1, 3):
            text = fold(_cell_text(sheet, row, col))
            if "заказчик" in text:
                found.add("customer")
            if "адрес погрузки" in text:
                found.add("load")
            if "грузоотправитель" in text:
                found.add("shipper")
    return {"customer", "load"} <= found or {"shipper", "load"} <= found


def _cell_text(sheet, row: int, col: int) -> str:
    return _as_text(sheet.cell(row, col).value)


def _as_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _is_label(text: str) -> bool:
    folded = fold(text)
    # A requisites blob is long and carries an INN. Captions are short.
    if not folded or len(folded) > 90 or re.search(r"\b\d{10}(?:\d{2})?\b", folded):
        return False
    if folded in {"м.п.", "м.п"}:
        return False
    hints = (
        "заказчик", "исполнитель", "экспедитор", "маршрут", "наименование", "телефон",
        "адрес", "дата", "габарит", "вес", "упаков", "мест", "погруз", "стоимость",
        "страхов", "полис", "сопровод", "особые отметки", "машина", "водитель",
        "паспорт", "подпись", "конт", "темпер", "пломб", "особые условия", "кол-во",
    )
    return folded.endswith(":") or any(hint in folded for hint in hints)


def _value_right(sheet, row: int, label_col: int):
    for col in range(label_col + 1, label_col + 3):
        value = sheet.cell(row, col).value
        if value is None:
            continue
        if isinstance(value, str) and not value.strip():
            continue
        if isinstance(value, str) and _is_label(value):
            continue
        return value
    return None


def _note_stale_header(text: str, warnings: list[str]) -> None:
    folded = fold(text)
    if any(marker in folded or marker in text for marker in _STALE_BANK_MARKERS):
        message = (
            "Реквизиты банка из шапки заявки проигнорированы: "
            "у экспедитора в справочнике другой банк, данные Образец-банка не переносятся."
        )
        if message not in warnings:
            warnings.append(message)
    if _STALE_VAT_RE.search(folded):
        _note_stale_vat(text, warnings)


def _note_stale_vat(text: str, warnings: list[str]) -> None:
    if not _STALE_VAT_RE.search(fold(text)) and not _STALE_VAT_RE.search(text or ""):
        return
    message = (
        "В заявке указан НДС 18%. Это устаревшая ставка, в УФЗ она не переносится. "
        "Укажите процент НДС отдельно (в шаблоне сейчас 22%)."
    )
    if message not in warnings:
        warnings.append(message)


def _apply_schedule(shipment: dict, prefix: str, raw: str, warnings: list[str]) -> None:
    parsed = parse_schedule(raw)
    if parsed["date"]:
        shipment[f"{prefix}.date_from"] = parsed["date"]
    if parsed["time_from"]:
        shipment[f"{prefix}.time_from"] = parsed["time_from"]
    if parsed["time_to"]:
        shipment[f"{prefix}.time_to"] = parsed["time_to"]
    if parsed["lunch"]:
        place = "погрузке" if prefix == "load" else "выгрузке"
        warnings.append(
            f"Окно обеда на {place} {parsed['lunch']} в листе УФЗ некуда записать."
        )
    if parsed["deadline"] and parsed["date"]:
        warnings.append(
            f"В заявке выгрузка указана как срок «до» {_ru_date(parsed['date'])}. "
            "В УФЗ дата записана в «Выгрузка: дата с»."
        )


def _ru_date(iso: str) -> str:
    parsed = parse_iso_date(iso)
    return parsed.strftime("%d.%m.%Y") if parsed else iso


def _labeled_value(text: str, labels: tuple[str, ...]) -> str:
    label_pattern = "|".join(re.escape(label) for label in labels)
    stop = (
        r"(?=\n\s*(?:заказчик|исполнитель|экспедитор|грузоотправитель|грузополучатель|"
        r"контакт|телефон|адрес|дата|маршрут|груз|габарит|вес|упаковк|мест|погрузк|"
        r"температур|пломб|особые|количество|город|номер)\b|$)"
    )
    match = re.search(
        rf"(?:^|\n)\s*(?:{label_pattern})\s*:\s*(.+?){stop}",
        text,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if not match:
        return ""
    return re.sub(r"[ \t]+", " ", match.group(1)).strip(" \n;")


def _labeled_party(text: str, labels: tuple[str, ...]) -> dict:
    blob = _labeled_value(text, labels)
    if not blob:
        return {}
    return party_from_blob(blob)
