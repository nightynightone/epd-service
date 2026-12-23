"""Client order → EPD-SHEET fields.

The real «ПЭ (клиент ТЭ)» sheet is label/value pairs: shipper on the left,
consignee on the right. PDF and pasted text use the same labels.
"""

from __future__ import annotations

import re
from datetime import date, datetime

from ..adapters.epd_sheet import load_sheets
from .common import (
    compact_edo,
    SCAN_WARNING,
    UNREADABLE_WARNING,
    apply_edo_kpp,
    clean_text,
    fold,
    guard_payload,
    is_garbage_text,
    open_document,
    parse_iso_date,
    parse_schedule,
    party_from_blob,
    split_contact,
    weight_and_volume,
    whole_number,
)

_STALE_BANK_MARKERS = (
    "00000000000000000099",
    "000000099",
    "образец-банк",
)
_STALE_VAT_RE = re.compile(r"ндс\s*18\s*%", re.IGNORECASE)


def parse_order_file(path: str) -> dict:
    kind, text, warnings = open_document(path)
    if kind == "excel":
        return guard_payload(parse_order_workbook(path))
    if not text:
        if kind == "pdf":
            return _empty_order(warnings or [SCAN_WARNING])
        return _empty_order(warnings or [UNREADABLE_WARNING])
    parsed = parse_order_text(text)
    parsed["warnings"] = list(warnings) + [item for item in parsed["warnings"] if item not in warnings]
    return guard_payload(parsed)


def parse_order_workbook(path: str) -> dict:
    from ..adapters.epd_sheet import DATE_KEYS, KNOWN_KEYS, card_from_universal, find_universal_sheet
    from ..adapters.excel import (
        ExcelTemplateError,
        _card_from_contract,
        _card_from_poruchenie,
        _find_contract_sheet,
        _find_poruchenie,
        _is_contract_sheet,
    )

    sheets = load_sheets(path)
    universal, marker, notes = find_universal_sheet(sheets)
    if universal is not None:
        try:
            card = card_from_universal(universal, marker or "EPD-SHEET v1", notes)
        except ExcelTemplateError as exc:
            return _empty_order([str(exc)])
        order = _order_from_card(card)
        for key, value in card.source_keys.items():
            role, _, field = key.partition(".")
            if not value or key not in KNOWN_KEYS or key in {"doc.number", "doc.date"} or role == "meta":
                continue
            if role in order["parties"]:
                order["parties"][role].setdefault(field, value)
            else:
                parsed_date = parse_iso_date(value) if key in DATE_KEYS else None
                order["shipment"].setdefault(key, parsed_date.isoformat() if parsed_date else value)
        return order

    names = [sheet.title for sheet in sheets]
    by_title = {sheet.title: sheet for sheet in sheets}
    client_sheet = _find_order_sheet(sheets)
    if client_sheet is not None and not _is_contract_sheet(client_sheet.title):
        return _parse_order_sheet(client_sheet)

    contract_name = _find_contract_sheet(names)
    if contract_name:
        return _order_from_card(_card_from_contract(by_title[contract_name]))

    poruchenie_name = _find_poruchenie(names)
    if poruchenie_name:
        sheet = by_title[poruchenie_name]
        if _looks_like_order(sheet):
            return _parse_order_sheet(sheet)
        return _order_from_card(_card_from_poruchenie(sheet))

    if client_sheet is not None:
        return _parse_order_sheet(client_sheet)
    return _empty_order(["В файле нет листа заявки с полями заказчика и маршрута."])


def parse_order_text(text: str) -> dict:
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if is_garbage_text(raw):
        return _empty_order([UNREADABLE_WARNING])
    result = _empty_order()
    if not raw:
        result["warnings"].append("Текст заявки пуст.")
        return result
    _note_stale_header(raw, result["warnings"])
    result["parties"]["client"] = _labeled_party(raw, ("заказчик",))
    result["parties"]["forwarder"] = _labeled_party(raw, ("исполнитель", "экспедитор"))
    shipper = _labeled_party(raw, ("грузоотправитель",))
    consignee = _labeled_party(raw, ("грузополучатель",))
    shipper_contact = _labeled_value(raw, ("контакт го", "конт.лицо го", "контакт грузоотправителя", "контакт склада погрузки"))
    consignee_contact = _labeled_value(raw, ("контакт гп", "конт.лицо гп", "контакт грузополучателя", "контакт склада выгрузки", "контакт склада"))
    shipper_phone = _labeled_value(raw, ("телефон го", "телефон грузоотправителя", "телефон склада погрузки"))
    consignee_phone = _labeled_value(raw, ("телефон гп", "телефон грузополучателя", "телефон склада выгрузки", "телефон склада"))
    if not (shipper.get("inn") or shipper.get("name")) and result["parties"]["client"].get("inn"):
        shipper = dict(result["parties"]["client"])
    for party, contact, phone in (
        (shipper, shipper_contact, shipper_phone), (consignee, consignee_contact, consignee_phone)
    ):
        _apply_contact(party, contact, phone)
    result["parties"]["shipper"] = shipper
    result["parties"]["consignee"] = consignee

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
        _labeled_value(raw, ("дата/время погрузки", "дата погрузки", "время погрузки")),
        result["warnings"],
    )
    _apply_schedule(
        shipment,
        "unload",
        _labeled_value(raw, ("дата/время разгрузки", "дата разгрузки", "дата/время выгрузки", "дата выгрузки", "время выгрузки", "время разгрузки")),
        result["warnings"],
    )
    shipment["cargo.name"] = _labeled_value(raw, ("груз", "наименование груза"))
    shipment["cargo.dimensions"] = _labeled_value(raw, ("габариты", "габариты груза", "размеры груза", "д×ш×в", "дхшхв"))
    weight_text = _labeled_value(
        raw,
        (
            "вес/объем",
            "вес/объём",
            "общий вес",
            "общий вес/объем",
            "масса брутто",
            "вес брутто",
            "брутто",
        ),
    )
    weight, volume = weight_and_volume(weight_text)
    if weight is not None:
        shipment["cargo.weight_gross_kg"] = weight
    if volume is not None:
        shipment["cargo.volume_m3"] = volume
    net_text = _labeled_value(raw, ("вес нетто", "масса нетто"))
    net, _volume = weight_and_volume(net_text)
    if net is not None:
        shipment["cargo.weight_net_kg"] = net
    _apply_contract(shipment, raw)
    contract_name = _labeled_value(raw, ("наименование договора", "название договора"))
    if contract_name:
        shipment["contract.name"] = contract_name
    signer = _labeled_value(raw, ("подписант заказчика",))
    if signer:
        result["parties"]["client"]["signatory_fio"] = signer.strip()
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
    rate_text = _labeled_value(raw, ("ставка клиенту", "ставка за рейс"))
    if rate_text:
        amount = re.search(r"\d+(?:[.,]\d+)?", rate_text.replace(" ", ""))
        if amount:
            result["client_rate"] = float(amount.group(0).replace(",", "."))
    number = _labeled_value(raw, ("номер поручения", "номер заявки", "рейс"))
    if number and number not in {" ", "-"}:
        result["order_number"] = result["client_order_number"] = number.strip()
    _finish_parties(result)
    result["shipment"] = {key: value for key, value in shipment.items() if value not in ("", None)}
    return guard_payload(result)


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
            number = _number_from_title_row(sheet, row)
            if number:
                result["order_number"] = result["client_order_number"] = number
            if left_fold.startswith("заказчик"):
                result["parties"]["client"].update(
                    {key: value for key, value in party_from_blob(_as_text(left_value)).items() if value}
                )
            if right_fold.startswith(("исполнитель", "экспедитор")):
                result["parties"]["forwarder"].update(
                    {key: value for key, value in party_from_blob(_as_text(right_value)).items() if value}
                )
            _apply_requisites(result["parties"], left, left_value, "client")
            _apply_requisites(result["parties"], right, right_value, "forwarder")
            _apply_contract(result["shipment"], "\n".join(
                [f"{left}: {_as_text(left_value)}", f"{right}: {_as_text(right_value)}"]
                + [_cell_text(sheet, row, col) for col in range(1, 6)]
            ))
            if row == 4 or (row <= 8 and "договор" in left_fold):
                _apply_contract_row4(sheet, result["shipment"], row)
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
                result["parties"]["shipper"].update(
                    {key: value for key, value in party_from_blob(_as_text(left_value)).items() if value}
                )
            if "наименование" in right_fold:
                result["parties"]["consignee"].update(
                    {key: value for key, value in party_from_blob(_as_text(right_value)).items() if value}
                )
            _apply_requisites(result["parties"], left, left_value, "shipper")
            _apply_requisites(result["parties"], right, right_value, "consignee")
            if "конт" in left_fold:
                _apply_contact(result["parties"]["shipper"], _as_text(left_value))
            if "конт" in right_fold:
                _apply_contact(result["parties"]["consignee"], _as_text(right_value))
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
            for label, value in ((left_fold, left_value), (right_fold, right_value)):
                if "габарит" in label or "размеры груза" in label:
                    result["shipment"]["cargo.dimensions"] = _as_text(value).strip()
                if "нетто" in label:
                    net, _ = weight_and_volume(_as_text(value))
                    if net is not None:
                        result["shipment"]["cargo.weight_net_kg"] = net
            if "вес" in left_fold and "нетто" not in left_fold:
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
            if "заказчик" in left_fold and left_value:
                result["parties"]["client"]["signatory_fio"] = _as_text(left_value).strip()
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
    if not any(result["parties"]["shipper"].get(key) for key in ("inn", "name")) and result["parties"]["client"].get("inn"):
        copied = dict(result["parties"]["client"])
        copied["contact_person"] = result["parties"]["shipper"].get("contact_person", "")
        copied["phone"] = result["parties"]["shipper"].get("phone", "")
        result["parties"]["shipper"] = copied
    if not result["order_number"]:
        corner = _cell_text(sheet, 1, 5).strip()
        if re.fullmatch(r"\d{3,12}", corner):
            result["order_number"] = result["client_order_number"] = corner
    _finish_parties(result)
    result["shipment"] = {key: value for key, value in result["shipment"].items() if value not in ("", None)}
    return result


def _number_from_title_row(sheet, row: int) -> str:
    """«ПОРУЧЕНИЕ ЭКСПЕДИТОРУ №1001» or «№» in one cell and the number in the next."""
    cells = [_cell_text(sheet, row, col).strip() for col in range(1, 6)]
    blob = " ".join(cell for cell in cells if cell)
    folded = fold(blob)
    if not re.search(r"поручени|расписк|договор-заявка", folded):
        return ""
    inline = re.search(r"№\s*(\d{3,})", blob)
    if inline:
        return inline.group(1)
    if "№" in blob:
        for cell in cells:
            if re.fullmatch(r"\d{4,12}", cell):
                return cell
    return ""


def _order_from_card(card) -> dict:
    """Map a shipment card from the Excel adapters into the intake order shape."""
    result = _empty_order(list(card.warnings or []))
    if card.date:
        result["order_date"] = card.date.isoformat()
    number = (card.number or "").strip()
    if number and number != "Без номера":
        result["order_number"] = result["client_order_number"] = number
    if card.freight_rate not in (None, ""):
        result["client_rate"] = float(card.freight_rate)
    if card.insurance_premium_rub not in (None, ""):
        result["insurance_premium_rub"] = float(card.insurance_premium_rub)

    result["parties"]["client"] = _party_from_model(card.customer)
    result["parties"]["forwarder"] = _party_from_model(card.forwarder)
    result["parties"]["shipper"] = _party_from_model(card.shipper)
    result["parties"]["consignee"] = _party_from_model(card.consignee)
    if card.shipper_contact:
        result["parties"]["shipper"]["contact_person"] = card.shipper_contact
    if card.consignee_contact:
        result["parties"]["consignee"]["contact_person"] = card.consignee_contact
    if getattr(card, "carrier", None) is not None:
        result["parties"]["carrier"] = _party_from_model(card.carrier)

    shipment = result["shipment"]
    if card.doc_city:
        shipment["doc.city"] = card.doc_city
    if card.route:
        shipment["doc.route"] = card.route
    if card.vehicle_count:
        shipment["doc.vehicle_count"] = card.vehicle_count
    if card.loading_address and card.loading_address != "Адрес погрузки не указан":
        shipment["load.address"] = card.loading_address
    if card.unloading_address and card.unloading_address != "Адрес выгрузки не указан":
        shipment["unload.address"] = card.unloading_address
    _put_card_schedule(
        shipment, "load", card.loading_date, card.loading_time_from, card.loading_time_to,
        card.loading_window, result["warnings"],
    )
    _put_card_schedule(
        shipment, "unload", card.unloading_date, card.unloading_time_from, card.unloading_time_to,
        card.unloading_window, result["warnings"],
    )
    item = card.cargo_items[0] if card.cargo_items else None
    if item is not None:
        if item.name and item.name != "Груз":
            shipment["cargo.name"] = item.name
        if item.places:
            shipment["cargo.places"] = item.places
        if item.packaging:
            shipment["cargo.packaging"] = item.packaging
        if item.weight_gross:
            shipment["cargo.weight_gross_kg"] = item.weight_gross
        if item.weight_net is not None:
            shipment["cargo.weight_net_kg"] = item.weight_net
        if item.volume:
            shipment["cargo.volume_m3"] = item.volume
        if item.dimensions:
            shipment["cargo.dimensions"] = item.dimensions
    for source, key in (
        (card.loading_method, "cargo.loading_method"),
        (card.temperature_mode, "cargo.temperature"),
        (card.seal, "cargo.seal"),
        (card.special_conditions, "cargo.special_conditions"),
        (card.accompanying_documents, "cargo.documents"),
    ):
        if source:
            shipment[key] = source
    if card.cargo_value:
        shipment["cargo.value_rub"] = card.cargo_value
    result["vehicle_text"] = card.vehicle or ""
    result["driver_name"] = card.driver_name or ""
    result["driver_passport"] = card.driver_passport or ""
    result["driver_phone"] = card.driver_phone or ""
    result["forwarder_signatory_short"] = card.carrier_signatory or card.customer_signatory or ""
    _finish_parties(result)
    result["shipment"] = {key: value for key, value in shipment.items() if value not in ("", None)}
    return result


def _party_from_model(party) -> dict:
    if party is None:
        return {}
    name = (party.name or "").strip()
    if name == "Не указано" and not party.inn:
        name = ""
    data = {
        "name": name,
        "inn": party.inn or "",
        "kpp": party.kpp or "",
        "ogrn": party.ogrn or "",
        "address": party.address or "",
        "index": party.postal_index or "",
        "phone": party.phone or "",
        "email": party.email or "",
        "contact_person": party.contact_person or "",
        "edo_id": party.edo_id or "",
        "signatory_fio": party.signer or "",
        "signatory_position": party.signer_position or "",
        "type": party.party_type or ("ИП" if party.is_individual else ("ЮЛ" if name or party.inn else "")),
    }
    if not data["index"] and data["address"]:
        postal = re.search(r"\b(\d{6})\b", data["address"])
        if postal:
            data["index"] = postal.group(1)
    return {key: value for key, value in data.items() if value not in ("", None)}


def _put_card_schedule(shipment, prefix, when, time_from, time_to, window, warnings) -> None:
    if when:
        shipment[f"{prefix}.date_from"] = when.isoformat()
    if time_from:
        shipment[f"{prefix}.time_from"] = time_from
    if time_to:
        shipment[f"{prefix}.time_to"] = time_to
    if window and not (shipment.get(f"{prefix}.time_from") and shipment.get(f"{prefix}.time_to")):
        parsed = parse_schedule(window)
        if parsed["date"] and not shipment.get(f"{prefix}.date_from"):
            shipment[f"{prefix}.date_from"] = parsed["date"]
        if parsed["time_from"] and not shipment.get(f"{prefix}.time_from"):
            shipment[f"{prefix}.time_from"] = parsed["time_from"]
        if parsed["time_to"] and not shipment.get(f"{prefix}.time_to"):
            shipment[f"{prefix}.time_to"] = parsed["time_to"]
        if parsed["lunch"]:
            place = "погрузке" if prefix == "load" else "выгрузке"
            warnings.append(f"Окно обеда на {place} {parsed['lunch']} в листе УФЗ некуда записать.")


def _empty_order(warnings: list | None = None) -> dict:
    return {
        "warnings": list(warnings or []),
        "order_date": "",
        "order_number": "",
        "client_order_number": "",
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


def _norm_order_party_name(name: str) -> str:
    cleaned = re.sub(r'[«»“”"\'„‟]', " ", str(name or ""))
    cleaned = re.sub(r",\s*(?:россия|российская\s+федерация|рф)\s*$", "", cleaned, flags=re.IGNORECASE)
    return fold(re.sub(r"\s+", " ", cleaned).strip(" ,;."))


def _enrich_matching_order_parties(parties: dict) -> None:
    """Share INN/KPP/OGRN across client/shipper/consignee when they are the same legal entity."""
    roles = ("client", "shipper", "consignee")
    donors = [parties.get(r) or {} for r in roles if (parties.get(r) or {}).get("inn")]
    if not donors:
        return
    for role in roles:
        target = parties.get(role)
        if not isinstance(target, dict) or target.get("inn"):
            continue
        target_edo = compact_edo(target.get("edo_id") or "")
        target_name = _norm_order_party_name(target.get("name") or "")
        for donor in donors:
            if donor is target:
                continue
            donor_edo = compact_edo(donor.get("edo_id") or "")
            donor_name = _norm_order_party_name(donor.get("name") or "")
            same_edo = bool(target_edo and donor_edo and target_edo == donor_edo)
            same_name = bool(target_name and donor_name and target_name == donor_name)
            if same_edo or same_name:
                for field in ("inn", "kpp", "ogrn"):
                    if not target.get(field) and donor.get(field):
                        target[field] = donor[field]
                break


def _finish_parties(result: dict) -> None:
    role_labels = {"client": "заказчика", "forwarder": "экспедитора", "shipper": "грузоотправителя", "consignee": "грузополучателя"}
    for role, label in role_labels.items():
        apply_edo_kpp(result["parties"].get(role) or {}, result["warnings"], label=label)
    for party in result["parties"].values():
        for key, value in list(party.items()):
            if isinstance(value, str):
                party[key] = value.strip()
    _enrich_matching_order_parties(result["parties"])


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
            "у экспедитора в справочнике свой банк, эти реквизиты не переносятся."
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


def _apply_requisites(parties: dict, label: str, value, column_role: str) -> None:
    caption = fold(label)
    if not re.match(r"^(?:кпп|инн\s*/\s*кпп|эдо|эпд|id\s+|идентификатор\s+)", caption):
        return
    role = column_role
    for word, candidate in (
        ("грузополучател", "consignee"), ("грузоотправител", "shipper"),
        ("заказчик", "client"), ("экспедитор", "forwarder"), ("исполнител", "forwarder"),
    ):
        if word in caption:
            role = candidate
            break
    blob = party_from_blob(f"{label}: {_as_text(value)}")
    if caption.startswith("кпп") and re.fullmatch(r"\d{9}", _as_text(value)):
        blob["kpp"] = _as_text(value)
    parties[role].update({key: blob[key] for key in ("inn", "kpp", "edo_id") if blob.get(key)})


def _apply_contact(party: dict, contact: str, phone: str = "") -> None:
    name, inline_phone = split_contact(contact)
    if name:
        party["contact_person"] = name
    if phone or inline_phone:
        party["phone"] = phone or inline_phone


def _apply_contract_row4(sheet, shipment: dict, row: int = 4) -> None:
    """Read «Договор ТЭО №/от» when the number and the date sit in the next cells.

    The label may stand in any column of the row (B4 in the client template).
    The number is the first cell to the right with a digit that is not a date,
    the date is the first cell that is a date. A value without digits
    (``/от``, ``№``) is not a number.
    """
    from ..company_rules import junk_contract_number

    max_col = min(getattr(sheet, "max_column", 8) or 8, 12)
    label_col = 0
    for col in range(1, max_col + 1):
        text = _cell_text(sheet, row, col)
        if text and "договор" in text.lower():
            label_col = col
            break
    if not label_col:
        return
    label = _cell_text(sheet, row, label_col)
    if not shipment.get("contract.name"):
        cleaned = re.sub(r"\s*№?\s*/?\s*от\s*$", "", label, flags=re.IGNORECASE).strip(" ,;:№")
        if cleaned:
            shipment["contract.name"] = cleaned
    number = ""
    contract_date = None
    for col in range(label_col + 1, max_col + 1):
        value = sheet.cell(row, col).value
        if value in (None, ""):
            continue
        if contract_date is None and (hasattr(value, "year") or (isinstance(value, str) and _CELL_DATE_RE.fullmatch(value))):
            contract_date = parse_iso_date(value)
            if contract_date:
                continue
        if not number:
            if isinstance(value, float) and value.is_integer():
                text = str(int(value))
            else:
                text = str(value).strip()
            text = re.sub(r"^\s*(?:№|N[оo]?\.?)\s*", "", text, flags=re.IGNORECASE).strip(" :;")
            if text and re.search(r"\d", text) and not junk_contract_number(text):
                number = text
    if number and not shipment.get("contract.number"):
        shipment["contract.number"] = number
    if contract_date and not shipment.get("contract.date"):
        shipment["contract.date"] = contract_date.isoformat()


def _apply_contract(shipment: dict, raw: str) -> None:
    blob = _labeled_value(raw, ("договор тэо", "номер договора тэо", "номер договора"))
    if not blob:
        inline = re.search(
            r"\bдоговор(?:а|у)?\s+ТЭО\s*(?:№|N[оo]?\.?)\s*([^\n;,:]+)",
            raw, re.IGNORECASE,
        )
        if inline:
            blob = inline.group(1)
    if blob:
        blob = re.sub(r"^\s*(?:№|N[оo]?\.?)\s*", "", blob, flags=re.IGNORECASE)
        match = re.search(r"(.+?)\s+от\s+(\d{4}-\d{2}-\d{2}|\d{1,2}[.]\d{1,2}[.]\d{2,4})(?!\d)", blob, re.IGNORECASE)
        if match and re.search(r"\d", match.group(1)):
            shipment["contract.number"] = match.group(1).strip()
            parsed = parse_iso_date(match.group(2))
            if parsed:
                shipment["contract.date"] = parsed.isoformat()
        else:
            number = blob.strip(" :;")
            folded = re.sub(r"\s+", "", number).casefold()
            if folded in {"/от", "№/от"} or folded.endswith("№/от"):
                number = ""
            if number and not re.search(r"\d", number):
                number = ""
            if number:
                shipment["contract.number"] = number
    date_text = _labeled_value(raw, ("дата договора тэо", "дата договора"))
    if date_text:
        parsed = parse_iso_date(date_text)
        if parsed:
            shipment["contract.date"] = parsed.isoformat()


_DATE_ONLY_RE = re.compile(r"\d{1,2}[.]\d{1,2}[.]\d{2,4}")
_BAD_CLOCK_RE = re.compile(r"(?<![\d.])\d{1,2}[:.,]\d{2}(?![\d.])")
_CELL_DATE_RE = re.compile(r"\s*\d{1,4}[.\-]\d{1,2}[.\-]\d{1,4}(?:[ T].*)?")


def _apply_schedule(shipment: dict, prefix: str, raw: str, warnings: list[str]) -> None:
    parsed = parse_schedule(raw)
    if parsed["date"]:
        shipment[f"{prefix}.date_from"] = parsed["date"]
    if parsed["time_from"]:
        shipment[f"{prefix}.time_from"] = parsed["time_from"]
    if parsed["time_to"]:
        shipment[f"{prefix}.time_to"] = parsed["time_to"]
    if not parsed["time_from"] and _BAD_CLOCK_RE.search(_DATE_ONLY_RE.sub(" ", raw or "")):
        place = "погрузки" if prefix == "load" else "выгрузки"
        warnings.append(
            f"Время {place} «{clean_text(raw)}» не распознано: часы должны быть 0–23, минуты 0–59. "
            "Проверьте время в заявке."
        )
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
        r"температур|пломб|особые|количество|город|номер|ставк|договор|подписант|масса|размеры|наименование|название|основание)\b|$)"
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
