import re
from datetime import date, datetime, timedelta
from openpyxl.utils.datetime import from_excel
from typing import Optional

from ..models.shipment import ShipmentCard, Party, CargoItem


REQUIRED_SHEET = "1. Поручение"

_DATE_FORMATS = (
    "%d.%m.%Y",
    "%Y-%m-%d",
    "%d/%m/%Y",
    "%Y-%m-%d %H:%M:%S",
    "%d.%m.%Y %H:%M:%S",
    "%Y-%m-%dT%H:%M:%S",
)


class ExcelTemplateError(ValueError):
    """Workbook is not EPD-SHEET, «1. Поручение», or a contract sheet."""

    def __init__(self, detail: str, sheets: Optional[list[str]] = None):
        super().__init__(detail)
        self.sheets = list(sheets or [])


def _stringify(val) -> str:
    if val is None:
        return ""
    if isinstance(val, str):
        return val.strip()
    if isinstance(val, datetime):
        return val.strftime("%d.%m.%Y")
    if isinstance(val, date):
        return val.strftime("%d.%m.%Y")
    if isinstance(val, bool):
        return "true" if val else "false"
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val)
    if isinstance(val, int):
        return str(val)
    return str(val).strip()


def _cell(sh, row: int, col: int) -> str:
    return _stringify(sh.cell(row=row, column=col).value)


def _parse_excel_serial(serial: float) -> Optional[date]:
    """Convert an Excel 1900-system serial to a date.

    ``datetime.timedelta`` is not valid here: this module imports the
    ``datetime`` class, not the module, so the previous
    ``datetime.timedelta(...)`` call raised AttributeError and every serial
    was silently dropped.
    """
    if serial <= 0:
        return None
    try:
        converted = from_excel(serial, epoch=datetime(1899, 12, 30))
    except (OverflowError, ValueError, TypeError, ArithmeticError):
        try:
            converted = datetime(1899, 12, 30) + timedelta(days=float(serial))
        except (OverflowError, ValueError, ArithmeticError):
            return None
    if isinstance(converted, datetime):
        return converted.date()
    if isinstance(converted, date):
        return converted
    return None


def _parse_date(val) -> Optional[date]:
    if val is None or val is False or val == "":
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return _parse_excel_serial(float(val))

    text = str(val).strip()
    if not text:
        return None
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    try:
        serial = float(text.replace(",", "."))
    except ValueError:
        return None
    return _parse_excel_serial(serial)


def _parse_float(text: str, default: Optional[float] = None) -> Optional[float]:
    if text is None:
        return default
    cleaned = str(text).strip().replace("\u00a0", "").replace(" ", "").replace(",", ".")
    if not cleaned:
        return default
    try:
        return float(cleaned)
    except ValueError:
        return default


def _parse_party(name: str, inn: str = "", is_ip: bool = False) -> Party:
    party = Party(name=name or "Не указано", inn=inn or None, is_individual=is_ip)
    if is_ip and name:
        cleaned = re.sub(
            r"^\s*(?:индивидуальн\w*\s+предпринимател\w*|ип)\b",
            "",
            name,
            flags=re.IGNORECASE,
        )
        cleaned = cleaned.strip(" \t\r\n«»\"'„“")
        parts = [part.strip("«»\"'„“") for part in cleaned.split() if part.strip("«»\"'„“")]
        if len(parts) >= 2:
            party.last_name = parts[0]
            party.first_name = parts[1]
            party.middle_name = " ".join(parts[2:]) if len(parts) > 2 else ""
    return party


CONTRACT_SHEET = "Договор-заявка"

_INN_RE = re.compile(r"ИНН\s*[:.]?\s*(\d{10}|\d{12})\b", re.IGNORECASE)
_KPP_RE = re.compile(r"КПП\s*[:.]?\s*(\d{9})\b", re.IGNORECASE)
_OGRNIP_RE = re.compile(r"ОГРНИП\s*[:.]?\s*(\d{15})\b", re.IGNORECASE)
_OGRN_RE = re.compile(r"ОГРН\s*[:.]?\s*(\d{13})\b", re.IGNORECASE)
_PHONE_RE = re.compile(r"тел(?:ефон)?\.?\s*[:.]?\s*(\+?\d[\d\-\s()]{5,}\d)", re.IGNORECASE)
_ADDRESS_RE = re.compile(
    r"(?:юридический\s+адрес|юр\.?\s*адрес|адрес)\s*[:.]?\s*(.+)",
    re.IGNORECASE,
)
_NAME_CUT_RE = re.compile(
    r"(?:,|\s)\s*(?:ИНН|КПП|ОГРНИП|ОГРН|тел(?:ефон)?\.?|юр\.?\s*адрес|юридический\s+адрес|адрес)\b",
    re.IGNORECASE,
)
_DOC_NUMBER_RE = re.compile(r"№\s*([0-9A-Za-zА-Яа-яЁё\-/]+)")
_OT_DATE_RE = re.compile(r"от\s+(\d{1,2}[./]\d{1,2}[./]\d{2,4})", re.IGNORECASE)
_LEADING_DATE_RE = re.compile(r"(\d{1,2}[./]\d{1,2}[./]\d{2,4})")
_WEIGHT_RE = re.compile(r"(\d[\d\s]*(?:[.,]\d+)?)\s*кг", re.IGNORECASE)
_VOLUME_RE = re.compile(r"(\d[\d\s]*(?:[.,]\d+)?)\s*(?:м\s*\.?\s*куб|м3|м³|куб)", re.IGNORECASE)
_POSTAL_ADDRESS_RE = re.compile(r"^(.+?),\s*(\d{6}\b.+)$")


def _fold(text: str) -> str:
    return re.sub(r"\s+", " ", text).casefold().replace("ё", "е").strip()


def _unrecognized_workbook_message(available: list[str]) -> str:
    if available:
        listed = ", ".join(f"«{name}»" for name in available)
    else:
        listed = "нет листов"
    return (
        "В файле нет листа EPD-SHEET v1, «1. Поручение» или «Договор-заявка». "
        f"Доступные листы: {listed}"
    )


def _find_poruchenie(names: list[str]) -> Optional[str]:
    for name in names:
        if _fold(name) == _fold(REQUIRED_SHEET):
            return name
    return None


def _is_contract_sheet(name: str) -> bool:
    """A filled УФЗ keeps its own «Договор-заявка ТЭ/ИПК» sheets. Those are output, not this form."""
    title = _fold(name)
    if "договор-заявка" not in title:
        return False
    if title.endswith(" тэ") or title.endswith(" ипк"):
        return False
    return True


def _find_contract_sheet(names: list[str]) -> Optional[str]:
    matches = [name for name in names if _is_contract_sheet(name)]
    if not matches:
        return None
    exact = [name for name in matches if _fold(name) == _fold(CONTRACT_SHEET)]
    return exact[0] if exact else matches[0]


def _find_te_contract_sheet(names: list[str]) -> Optional[str]:
    for name in names:
        if _fold(name) == "договор-заявка тэ":
            return name
    return _find_contract_sheet(names)


def _party_from_requisites(text: str) -> Party:
    raw = re.sub(r"\s+", " ", text or "").strip()
    if not raw:
        return Party(name="Не указано")

    inn = _INN_RE.search(raw)
    kpp = _KPP_RE.search(raw)
    ogrnip = _OGRNIP_RE.search(raw)
    ogrn = ogrnip or _OGRN_RE.search(raw)
    phone = _PHONE_RE.search(raw)
    address = None
    address_match = _ADDRESS_RE.search(raw)
    if address_match:
        address = re.split(
            r"(?:;|,)\s*(?:тел(?:ефон)?\.?|расчетн)",
            address_match.group(1),
            maxsplit=1,
            flags=re.IGNORECASE,
        )[0].strip(" ;,")

    name = _NAME_CUT_RE.split(raw, maxsplit=1)[0].strip(" ,;")
    if not address:
        postal = _POSTAL_ADDRESS_RE.match(name)
        if postal:
            name = postal.group(1).strip(" ,;")
            address = postal.group(2).strip(" ;,")
    if not name:
        name = "Не указано"

    is_ip = bool(re.match(r"(?:ип\b|индивидуальный\s+предприниматель\b)", name, re.IGNORECASE))
    party = _parse_party(name, inn.group(1) if inn else "", is_ip=is_ip)
    party.kpp = kpp.group(1) if kpp else None
    party.ogrn = ogrn.group(1) if ogrn else None
    party.address = address or None
    party.phone = phone.group(1).strip() if phone else None
    return party


def _find_label(sh, needle: str, col: int, start: int = 1, end: int = 55) -> Optional[int]:
    folded = _fold(needle)
    last = min(end, sh.max_row or end)
    for row in range(max(1, start), last + 1):
        text = _cell(sh, row, col)
        if len(_fold(text)) > 80:
            continue
        if folded in _fold(text):
            return row
    return None


def _raw_right(sh, row: Optional[int], label_col: int):
    if row is None:
        return None
    for col in range(label_col + 1, label_col + 4):
        value = sh.cell(row=row, column=col).value
        if _stringify(value):
            return value
    return None


def _text_right(sh, row: Optional[int], label_col: int) -> str:
    return _stringify(_raw_right(sh, row, label_col))


def _split_schedule(value) -> tuple[Optional[date], Optional[str]]:
    if value is None or value == "":
        return None, None
    if isinstance(value, (datetime, date)) and not isinstance(value, bool):
        return _parse_date(value), None
    text = _stringify(value)
    match = _LEADING_DATE_RE.search(text)
    if not match:
        return _parse_date(text), None
    parsed = _parse_date(match.group(1))
    window = (text[:match.start()] + text[match.end():]).strip(" ,;-")
    return parsed, window or None


def _weight_and_volume(text: str) -> tuple[Optional[float], Optional[float]]:
    weight = None
    volume = None
    weight_match = _WEIGHT_RE.search(text or "")
    volume_match = _VOLUME_RE.search(text or "")
    if weight_match:
        weight = _parse_float(weight_match.group(1), default=None)
    if volume_match:
        volume = _parse_float(volume_match.group(1), default=None)
    return weight, volume


def _document_number(sh) -> str:
    texts = []
    for coord in ("L2", "A3"):
        text = _stringify(sh[coord].value)
        if text and not text.startswith("="):
            texts.append(text)
    for text in texts:
        match = _DOC_NUMBER_RE.search(text)
        if match:
            return match.group(1).strip()
    if texts:
        return texts[-1]
    return "Без номера"


def _document_date(sh) -> date | None:
    parsed = _parse_date(sh["A4"].value)
    if parsed:
        return parsed
    for coord in ("L2", "A3"):
        text = _stringify(sh[coord].value)
        match = _OT_DATE_RE.search(text)
        if match:
            parsed = _parse_date(match.group(1))
            if parsed:
                return parsed
    return None


def _apply_phone(party: Party, phone: str) -> None:
    if phone:
        party.phone = phone


def _is_labeled_poruchenie(sh) -> bool:
    """The older print layout: «Заказчик» in A4..A8 and «Грузоотправитель» down the sheet.

    The flat template keeps its values in column B and must not take this path.
    """
    has_customer = any("заказчик" in _fold(_cell(sh, row, 1)) for row in range(4, 9))
    if not has_customer:
        return False
    for row in range(1, (sh.max_row or 0) + 1):
        if "грузоотправитель" in _fold(_cell(sh, row, 1)):
            return True
    return False


def _card_from_labeled(sh, contract_sheet=None) -> ShipmentCard:
    """Old УФЗ: labels instead of fixed rows. The ПЭ date is the order date."""
    from ..intake.common import party_from_blob
    from ..intake.order_parser import _parse_order_sheet

    parsed = _parse_order_sheet(sh)
    _supplement_labeled(sh, parsed, party_from_blob)
    if contract_sheet is not None and not parsed["parties"].get("carrier"):
        _supplement_carrier_from_contract(contract_sheet, parsed, party_from_blob)
    parties = parsed["parties"]
    shipment = parsed["shipment"]
    number = _labeled_number(sh) or parsed.get("order_number") or "Без номера"
    doc_date = _parse_date(sh["A4"].value) or _parse_date(sh["A5"].value)
    if doc_date is None and parsed.get("order_date"):
        doc_date = date.fromisoformat(str(parsed["order_date"])[:10])
    loading_date = None
    if shipment.get("load.date_from"):
        loading_date = date.fromisoformat(str(shipment["load.date_from"])[:10])
    unloading_date = None
    if shipment.get("unload.date_from"):
        unloading_date = date.fromisoformat(str(shipment["unload.date_from"])[:10])
    places = shipment.get("cargo.places") or 1
    driver = _split_driver(parsed.get("driver_name") or "")
    vehicle_text = (parsed.get("vehicle_text") or "").strip()
    return ShipmentCard(
        number=number,
        date=doc_date,
        customer=_party_record(parties.get("client") or {}, "Заказчик не указан"),
        forwarder=_party_record(parties.get("forwarder") or {}, "Экспедитор не указан"),
        shipper=_party_record(parties.get("shipper") or {}, "Грузоотправитель не указан"),
        consignee=_party_record(parties.get("consignee") or {}, "Грузополучатель не указан"),
        carrier=_party_record(parties["carrier"], "") if parties.get("carrier") else None,
        loading_address=shipment.get("load.address") or "Адрес погрузки не указан",
        unloading_address=shipment.get("unload.address") or "Адрес выгрузки не указан",
        loading_date=loading_date or doc_date,
        unloading_date=unloading_date,
        loading_time_from=shipment.get("load.time_from") or None,
        loading_time_to=shipment.get("load.time_to") or None,
        unloading_time_from=shipment.get("unload.time_from") or None,
        unloading_time_to=shipment.get("unload.time_to") or None,
        cargo_items=[CargoItem(
            name=shipment.get("cargo.name") or "Груз",
            places=int(places),
            weight_gross=shipment.get("cargo.weight_gross_kg"),
            weight_net=shipment.get("cargo.weight_net_kg"),
            volume=shipment.get("cargo.volume_m3"),
            packaging=shipment.get("cargo.packaging") or None,
            dimensions=shipment.get("cargo.dimensions") or None,
        )],
        contract_name=shipment.get("contract.name") or None,
        contract_number=shipment.get("contract.number") or None,
        contract_date=_parse_date(shipment.get("contract.date")),
        special_conditions=shipment.get("cargo.special_conditions") or None,
        freight_rate=shipment.get("rate.amount"),
        vehicle=vehicle_text or None,
        vehicle_make=_vehicle_make_from_text(sh, vehicle_text) or None,
        vehicle_plate=_plate_from_text(vehicle_text) or None,
        driver_name=parsed.get("driver_name") or None,
        driver_last_name=driver[0] or None,
        driver_first_name=driver[1] or None,
        driver_middle_name=driver[2] or None,
        driver_phone=parsed.get("driver_phone") or None,
        warnings=list(parsed.get("warnings") or []),
    )


def _labeled_number(sh) -> str:
    for coord in ("E1", "A3"):
        text = _stringify(sh[coord].value)
        if not text or text.startswith("="):
            continue
        match = _DOC_NUMBER_RE.search(text)
        return match.group(1).strip() if match else text
    return ""


def _supplement_labeled(sh, parsed: dict, party_from_blob) -> None:
    """Column A labels the shared walker reads from column C, plus the ТЭ contract."""
    contract = False
    for row in range(1, (sh.max_row or 0) + 1):
        label = _fold(_cell(sh, row, 1))
        value = sh.cell(row=row, column=2).value
        text = _stringify(value)
        if "договор-заявка" in label:
            contract = True
            continue
        if contract and (label.startswith("5.") or "подписи" in label or "параметры груза" in label):
            contract = False
        if label.startswith(("исполнитель", "экспедитор")) and text:
            _merge_party(parsed["parties"]["forwarder"], party_from_blob(text))
        if not contract:
            continue
        if any(word in label for word in ("перевозчик", "исполнитель")) and text:
            parsed["parties"].setdefault("carrier", {})
            _merge_party(parsed["parties"]["carrier"], party_from_blob(text))
        if "ати" in label and text:
            parsed["parties"].setdefault("carrier", {})["ati_code"] = text
        if "ставк" in label and text:
            amount = _parse_float(text, default=None)
            if amount:
                parsed["shipment"]["rate.amount"] = amount


def _merge_party(record: dict, blob: dict) -> None:
    for key, value in blob.items():
        if value and not record.get(key):
            record[key] = value


def _party_record(record: dict, fallback: str) -> Party:
    name = (record.get("name") or fallback or "Не указано").strip()
    is_ip = str(record.get("type") or "").upper() == "ИП" or name.upper().startswith("ИП ")
    party = _parse_party(name, str(record.get("inn") or ""), is_ip=is_ip)
    party.kpp = record.get("kpp") or None
    party.address = record.get("address") or None
    party.phone = record.get("phone") or None
    party.ogrn = record.get("ogrn") or None
    party.contact_person = record.get("contact_person") or None
    party.signer = record.get("signatory_fio") or None
    party.edo_id = record.get("edo_id") or None
    party.ati_code = record.get("ati_code") or None
    return party


def _vehicle_make_from_text(sh, text: str) -> str:
    g34 = _cell(sh, 34, 7)
    if g34 and not g34.startswith("="):
        return g34.split(",", 1)[0].strip()
    if not text:
        return ""
    cut = re.split(r"\bгос\.?\s*№|\bгосномер", text, maxsplit=1, flags=re.IGNORECASE)[0]
    plate = _plate_from_text(cut)
    if plate:
        cut = cut.replace(plate, "")
    return cut.strip(" ,;:-")


def _supplement_carrier_from_contract(sh, parsed: dict, party_from_blob) -> None:
    """Read carrier requisites and ATI code from a sibling «Договор-заявка» sheet."""
    sign_header = _find_label(sh, "подписи", 1) or 40
    carrier_row = _find_label(sh, "исполнитель", 3, end=sign_header - 1)
    carrier_text = _text_right(sh, carrier_row, 3)
    if not carrier_text:
        carrier_text = _cell(sh, 5, 4)
    if carrier_text:
        blob = party_from_blob(carrier_text)
        if blob.get("name") or blob.get("inn"):
            parsed["parties"]["carrier"] = blob
    ati_row = _find_label(sh, "ати", 3, end=sign_header - 1)
    ati_text = _text_right(sh, ati_row, 3)
    if ati_text and parsed["parties"].get("carrier"):
        parsed["parties"]["carrier"].setdefault("ati_code", ati_text)


def _split_driver(text: str) -> tuple[str, str, str]:
    parts = [part for part in text.split() if part]
    if len(parts) < 2:
        return "", "", ""
    return parts[0], parts[1], " ".join(parts[2:])


def _plate_from_text(text: str) -> str:
    for token in text.split():
        if len(token) >= 6 and any(ch.isdigit() for ch in token):
            return token
    return ""


def _card_from_poruchenie(sh) -> ShipmentCard:
    def val(row, col=2):
        return _cell(sh, row, col)

    def raw(row, col=2):
        return sh.cell(row=row, column=col).value

    number = val(4) or "Без номера"
    doc_date = _parse_date(raw(5))

    customer = _parse_party(val(8), val(9), is_ip=(val(11).lower() == "ип"))
    customer.kpp = val(10) or None

    forwarder = _parse_party(val(14), val(15), is_ip=False)
    forwarder.kpp = val(16) or None

    shipper_name = val(19) or val(8)
    shipper = _parse_party(shipper_name, val(20) or val(9), is_ip=(val(21).lower() == "ип" or val(11).lower() == "ип"))

    consignee = _parse_party(val(24), val(25), is_ip=(val(27).lower() == "ип"))
    consignee.kpp = val(26) or None

    loading_address = val(30) or "Адрес погрузки не указан"
    unloading_address = val(31) or "Адрес выгрузки не указан"
    loading_date = _parse_date(raw(32))
    unloading_date = _parse_date(raw(33))

    cargo_name = val(36) or "Груз"
    places_number = _parse_float(val(37), default=None)
    try:
        places = int(places_number) if places_number is not None else 1
    except (TypeError, ValueError):
        places = 1
    if places < 1:
        places = 1
    weight_gross = _parse_float(val(38), default=0.0) or 0.0
    weight_net = _parse_float(val(39), default=None)
    volume = _parse_float(val(40), default=None)

    contract_number = val(43) or None
    contract_date = _parse_date(raw(44))

    return ShipmentCard(
        number=number,
        date=doc_date,
        customer=customer,
        forwarder=forwarder,
        shipper=shipper,
        consignee=consignee,
        loading_address=loading_address,
        unloading_address=unloading_address,
        loading_date=loading_date,
        unloading_date=unloading_date,
        cargo_items=[CargoItem(name=cargo_name, places=places, weight_gross=weight_gross, weight_net=weight_net, volume=volume)],
        contract_number=contract_number,
        contract_date=contract_date,
    )


def _card_from_contract(sh) -> ShipmentCard:
    """Read a «Договор-заявка» sheet.

    Columns F–J of that sheet are a scratch area (prompts and pasted
    payment details), not the contract, so they are ignored.
    """
    cargo_header = _find_label(sh, "параметры груза", 1) or 16
    payment_header = _find_label(sh, "ставка", 1, start=cargo_header) or 24
    transport_header = _find_label(sh, "транспорт", 1, start=payment_header) or 28
    sign_header = _find_label(sh, "подписи", 1, start=transport_header) or 40
    shipper_header = _find_label(sh, "грузоотправитель", 1, end=cargo_header) or 10

    customer = _party_from_requisites(_text_right(sh, _find_label(sh, "заказчик", 1, end=sign_header - 1), 1))
    forwarder = _party_from_requisites(_cell(sh, 2, 1))
    if forwarder.name == "Не указано" and customer.name != "Не указано":
        forwarder = customer.model_copy()

    carrier = _party_from_requisites(_text_right(sh, _find_label(sh, "исполнитель", 3, end=sign_header - 1), 3))
    if carrier.name == "Не указано":
        carrier = None

    shipper = _party_from_requisites(
        _text_right(sh, _find_label(sh, "наименование", 1, start=shipper_header, end=cargo_header), 1)
    )
    _apply_phone(shipper, _text_right(sh, _find_label(sh, "телефон", 1, start=shipper_header, end=cargo_header), 1))
    consignee = _party_from_requisites(
        _text_right(sh, _find_label(sh, "наименование", 3, start=shipper_header, end=cargo_header), 3)
    )
    _apply_phone(consignee, _text_right(sh, _find_label(sh, "телефон", 3, start=shipper_header, end=cargo_header), 3))

    loading_address = _text_right(sh, _find_label(sh, "адрес погрузки", 1, start=shipper_header, end=cargo_header), 1)
    unloading_address = _text_right(sh, _find_label(sh, "адрес разгрузки", 3, start=shipper_header, end=cargo_header), 3)
    from ..intake.common import parse_schedule

    load_raw = _raw_right(sh, _find_label(sh, "дата", 1, start=shipper_header, end=cargo_header), 1)
    unload_raw = _raw_right(sh, _find_label(sh, "дата", 3, start=shipper_header, end=cargo_header), 3)
    loading_date, loading_window = _split_schedule(load_raw)
    unloading_date, unloading_window = _split_schedule(unload_raw)
    load_sched = parse_schedule(_stringify(load_raw))
    unload_sched = parse_schedule(_stringify(unload_raw))

    cargo_name = _text_right(sh, _find_label(sh, "наименование", 1, start=cargo_header, end=payment_header), 1) or "Груз"
    dimensions = _text_right(sh, _find_label(sh, "габарит", 3, start=cargo_header, end=payment_header), 3)
    weight_text = _text_right(sh, _find_label(sh, "вес", 1, start=cargo_header, end=payment_header), 1)
    weight_gross, volume = _weight_and_volume(weight_text)
    packaging = _text_right(sh, _find_label(sh, "упаковк", 1, start=cargo_header, end=payment_header), 1) or None
    places_raw = _raw_right(sh, _find_label(sh, "мест", 1, start=cargo_header, end=payment_header), 1)
    if isinstance(places_raw, (int, float)) and not isinstance(places_raw, bool):
        places = int(places_raw)
    else:
        places_number = _parse_float(_stringify(places_raw), default=None)
        places = int(places_number) if places_number is not None else 1
    if places < 1:
        places = 1

    vehicle_raw = _raw_right(sh, _find_label(sh, "тип тс", 1, end=cargo_header), 1)
    vehicle_count = None
    vehicle_note = None
    if isinstance(vehicle_raw, (int, float)) and not isinstance(vehicle_raw, bool):
        vehicle_count = int(vehicle_raw)
    elif _stringify(vehicle_raw):
        vehicle_note = _stringify(vehicle_raw)

    rate_row = payment_header + 1
    freight_rate = None
    payment_terms = None
    if rate_row <= (sh.max_row or rate_row):
        freight_rate = _optional_number(sh.cell(row=rate_row, column=1).value)
        payment_terms = _cell(sh, rate_row, 2) or None

    return ShipmentCard(
        number=_document_number(sh),
        date=_document_date(sh),
        customer=customer,
        forwarder=forwarder,
        shipper=shipper,
        consignee=consignee,
        carrier=carrier,
        loading_address=loading_address or "Адрес погрузки не указан",
        unloading_address=unloading_address or "Адрес выгрузки не указан",
        loading_date=loading_date,
        unloading_date=unloading_date,
        loading_window=loading_window,
        unloading_window=unloading_window,
        loading_time_from=load_sched.get("time_from") or None,
        loading_time_to=load_sched.get("time_to") or None,
        unloading_time_from=unload_sched.get("time_from") or None,
        unloading_time_to=unload_sched.get("time_to") or None,
        cargo_items=[CargoItem(
            name=cargo_name,
            places=places,
            weight_gross=weight_gross,
            weight_net=None,
            volume=volume,
            packaging=packaging,
            dimensions=dimensions or None,
        )],
        contract_number=None,
        contract_date=None,
        route=_text_right(sh, _find_label(sh, "маршрут", 3, end=cargo_header), 3) or None,
        vehicle_count=vehicle_count,
        vehicle_note=vehicle_note,
        temperature_mode=_text_right(sh, _find_label(sh, "темпер", 1, end=cargo_header), 1) or None,
        seal=_text_right(sh, _find_label(sh, "пломб", 1, end=cargo_header), 1) or None,
        special_conditions=_text_right(sh, _find_label(sh, "особые условия", 1, end=cargo_header), 1) or None,
        loading_method=_text_right(sh, _find_label(sh, "вид погрузки", 1, start=cargo_header, end=payment_header), 1) or None,
        cargo_value=_optional_number(_raw_right(sh, _find_label(sh, "стоимость груза", 3, start=cargo_header, end=payment_header), 3)),
        insurance_policy=_text_right(sh, _find_label(sh, "страхов", 1, start=cargo_header, end=payment_header), 1) or None,
        accompanying_documents=_text_right(sh, _find_label(sh, "сопроводительн", 1, start=cargo_header, end=payment_header), 1) or None,
        freight_rate=freight_rate,
        payment_terms=payment_terms,
        vehicle=_text_right(sh, _find_label(sh, "машина", 1, start=transport_header, end=sign_header), 1) or None,
        driver_name=_text_right(sh, _find_label(sh, "водитель", 1, start=transport_header, end=sign_header), 1) or None,
        driver_passport=_text_right(sh, _find_label(sh, "паспорт", 1, start=transport_header, end=sign_header), 1) or None,
        driver_phone=_text_right(sh, _find_label(sh, "телефон", 1, start=transport_header, end=sign_header), 1) or None,
        shipper_contact=_text_right(sh, _find_label(sh, "конт", 1, start=shipper_header, end=cargo_header), 1) or None,
        consignee_contact=_text_right(sh, _find_label(sh, "конт", 3, start=shipper_header, end=cargo_header), 3) or None,
        customer_signatory=_text_right(sh, _find_label(sh, "ф.и.о", 1, start=sign_header), 1) or None,
        carrier_signatory=_text_right(sh, _find_label(sh, "ф.и.о", 3, start=sign_header), 3) or None,
    )


def _optional_number(value) -> Optional[float]:
    if value is None or value is False or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    return _parse_float(_stringify(value), default=None)


def excel_to_card(
    excel_path: str,
    *,
    saved: dict | None = None,
    vehicle_rules: bool = False,
) -> ShipmentCard:
    """Read a shipment card from .xls, .xlsx, or .xlsm.

    An EPD-SHEET key-value sheet wins, wherever it sits in the workbook.
    Without one, the flat «1. Поручение» template and a «Договор-заявка»
    contract sheet are still accepted.

    ``saved`` is applied only when the caller passes it. A public parse does not.
    """
    from .epd_sheet import card_from_universal, find_universal_sheet, load_sheets

    sheets = load_sheets(excel_path)
    names = [sheet.title for sheet in sheets]
    universal, marker, notes = find_universal_sheet(sheets)
    if universal is not None:
        from .printed_sheet import apply_printed_literals

        notes = list(notes or [])
        notes.extend(apply_printed_literals(excel_path, universal))
        return card_from_universal(
            universal,
            marker or "EPD-SHEET v1",
            notes,
            saved=saved,
            vehicle_rules=vehicle_rules,
        )

    by_title = {sheet.title: sheet for sheet in sheets}
    poruchenie = _find_poruchenie(names)
    contract = _find_contract_sheet(names)
    card = None
    if poruchenie:
        sheet = by_title[poruchenie]
        if _is_labeled_poruchenie(sheet):
            te_sheet = _find_te_contract_sheet(names)
            card = _card_from_labeled(sheet, contract_sheet=by_title.get(te_sheet) if te_sheet else None)
        else:
            card = _card_from_poruchenie(sheet)
            no_inns = not (card.customer and card.customer.inn) and not (card.forwarder and card.forwarder.inn)
            no_number = not (card.number or "").strip() or card.number == "Без номера" or "договор" in _fold(card.number)
            te_sheet = _find_te_contract_sheet(names)
            if no_inns and no_number and te_sheet:
                card = _card_from_contract(by_title[te_sheet])
    elif contract:
        card = _card_from_contract(by_title[contract])
    if card is None:
        raise ExcelTemplateError(_unrecognized_workbook_message(names), sheets=names)
    if saved or vehicle_rules:
        from ..defaults import apply_to_card

        apply_to_card(card, saved, vehicle_rules=vehicle_rules)
    return card
