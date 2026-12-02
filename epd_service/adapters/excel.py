import openpyxl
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
    """Workbook cannot be read as a «1. Поручение» template."""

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
        parts = name.replace("ИП", "").replace("индивидуальный предприниматель", "").strip().split()
        if len(parts) >= 2:
            party.last_name = parts[0]
            party.first_name = parts[1]
            party.middle_name = parts[2] if len(parts) > 2 else ""
    return party


def _missing_sheet_message(sheet_name: str, available: list[str]) -> str:
    if available:
        listed = ", ".join(f"«{name}»" for name in available)
    else:
        listed = "нет листов"
    return f"В файле нет листа «{sheet_name}». Доступные листы: {listed}"


def excel_to_card(excel_path: str) -> ShipmentCard:
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
    except Exception as exc:
        raise ExcelTemplateError(f"Не удалось прочитать файл Excel: {exc}") from exc

    try:
        if REQUIRED_SHEET not in wb.sheetnames:
            sheets = list(wb.sheetnames)
            raise ExcelTemplateError(_missing_sheet_message(REQUIRED_SHEET, sheets), sheets=sheets)
        sh = wb[REQUIRED_SHEET]

        def val(row, col=2):
            return _cell(sh, row, col)

        def raw(row, col=2):
            return sh.cell(row=row, column=col).value

        number = val(4) or "Без номера"
        doc_date = _parse_date(raw(5)) or date.today()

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
    finally:
        wb.close()
