import openpyxl
from datetime import date, datetime
from typing import Optional

from ..models.shipment import ShipmentCard, Party, CargoItem


def _cell(sh, row: int, col: int) -> str:
    val = sh.cell(row=row, column=col).value
    return str(val).strip() if val is not None else ""


def _parse_date(val: str) -> Optional[date]:
    if not val:
        return None
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(val, fmt).date()
        except ValueError:
            continue
    try:
        serial = float(val)
        base = datetime(1899, 12, 30)
        return (base + datetime.timedelta(days=serial)).date()
    except Exception:
        return None


def _parse_party(name: str, inn: str = "", is_ip: bool = False) -> Party:
    party = Party(name=name or "Не указано", inn=inn or None, is_individual=is_ip)
    if is_ip and name:
        parts = name.replace("ИП", "").replace("индивидуальный предприниматель", "").strip().split()
        if len(parts) >= 2:
            party.last_name = parts[0]
            party.first_name = parts[1]
            party.middle_name = parts[2] if len(parts) > 2 else ""
    return party


def excel_to_card(excel_path: str) -> ShipmentCard:
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    sh = wb["1. Поручение"]

    def val(row, col=2):
        return _cell(sh, row, col)

    number = val(4) or "Без номера"
    doc_date = _parse_date(val(5)) or date.today()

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
    loading_date = _parse_date(val(32))
    unloading_date = _parse_date(val(33))

    cargo_name = val(36) or "Груз"
    try:
        places = int(float(val(37) or "1"))
    except Exception:
        places = 1
    try:
        weight_gross = float(val(38) or "0")
    except Exception:
        weight_gross = 0.0
    try:
        weight_net = float(val(39)) if val(39) else None
    except Exception:
        weight_net = None
    try:
        volume = float(val(40)) if val(40) else None
    except Exception:
        volume = None

    contract_number = val(43) or None
    contract_date = _parse_date(val(44))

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
