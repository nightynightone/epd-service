"""Поручение экспедитору, информация клиента (ON_POREXPKLT, КНД 1110486)."""

from datetime import datetime
from xml.etree.ElementTree import Element, SubElement

from ..models.shipment import ShipmentCard
from .fns_xml import (
    PROGRAM,
    Gaps,
    add_fio,
    add_identity,
    file_id,
    prettify,
    quantity,
    require_date,
    require_party,
    require_signer,
    require_text,
    shown_date,
    stamp_date,
    clock,
)


def generate_pe1(card: ShipmentCard, expeditor_box_id: str = "", client_box_id: str = "") -> str:
    gaps = Gaps()
    require_text(gaps, card.number, "номер поручения")
    require_date(gaps, card.date, "дата поручения")
    require_date(gaps, card.loading_date, "дата отгрузки")
    require_text(gaps, card.loading_address, "адрес погрузки")
    require_text(gaps, card.unloading_address, "адрес выгрузки")
    require_party(gaps, card.customer, "заказчика", kpp=True)
    require_party(gaps, card.forwarder, "экспедитора", kpp=True)
    require_party(gaps, card.shipper, "грузоотправителя", kpp=True)
    require_party(gaps, card.consignee, "грузополучателя", kpp=True)
    require_text(gaps, card.contract_number, "номер договора транспортной экспедиции")
    require_date(gaps, card.contract_date, "дата договора транспортной экспедиции")
    require_signer(gaps, card.customer, "подписанта заказчика", position=False)
    if card.vehicle_type not in {"1", "2", "3", "4", "5"}:
        gaps.add("вид транспортного средства (1–5)")
    if not card.cargo_items:
        gaps.add("груз")
    for item in card.cargo_items:
        title = (item.name or "").strip() or "груз"
        require_text(gaps, item.name, f"наименование груза «{title}»")
        if not item.places or item.places < 1:
            gaps.add(f"количество мест груза «{title}»")
        if quantity(item.weight_net, 3, 17) == "" or item.weight_net is None:
            gaps.add(f"вес нетто груза «{title}»")
        if quantity(item.weight_gross, 3, 17) == "" or item.weight_gross is None:
            gaps.add(f"вес брутто груза «{title}»")
        require_text(gaps, item.marking, f"маркировка груза «{title}»")
    gaps.raise_if_any()
    return _build(card, expeditor_box_id, client_box_id)


def _build(card: ShipmentCard, expeditor_box_id: str, client_box_id: str) -> str:
    shown = shown_date(card.date)
    root = Element("Файл", {
        "ИдФайл": file_id(
            "ON_POREXPKLT",
            [expeditor_box_id, client_box_id],
            stamp_date(card.date),
        ),
        "ВерсПрог": PROGRAM,
        "ВерсФорм": "5.01",
    })
    document = SubElement(root, "Документ", {
        "КНД": "1110486",
        "НаимДок": "электронное поручение экспедитору, информация клиента",
        "ДатИнфКлнт": shown,
        "ВрИнфКлнт": datetime.now().strftime("%H:%M:%S"),
    })
    body = SubElement(document, "СодИнфКлнт", {
        "СодОпер": "представление электронного поручения экспедитору",
        "НомДок": card.number.strip(),
        "ДатаДок": shown,
        "ДокГруз": "0",
    })
    cargo_attrs = {
        "ПрУведСторон": "0",
        "ДатОтгрС": shown_date(card.loading_date),
        "ДатОтгрПо": shown_date(card.loading_date_to or card.loading_date),
        "ПрзПрвз": "0",
    }
    cargo_attrs.update(_delivery_window(card))
    cargo = SubElement(body, "СвГруз", cargo_attrs)
    _party(cargo, card.consignee, "СвГП")
    _party(cargo, card.shipper, "СвГО")
    SubElement(cargo, "СвТС", {"ВидТС": card.vehicle_type})
    for item in card.cargo_items:
        option = SubElement(cargo, "ОпГруз", {
            "НаимГруз": item.name.strip(),
            "КолМестГр": str(item.places),
            "ПрзОпаснГруз": "0",
            "ПрзИзъятВещ": "0",
            "УказОбъем": "1" if item.volume is not None else "0",
            "УчГосСист": "0",
            "НалУпак": "0",
            "НалКодТовНом": "0",
        })
        volume = quantity(item.volume, 3, 17) if item.volume is not None else ""
        if volume:
            option.set("Объем", volume)
        SubElement(option, "Марк").text = item.marking.strip()
        SubElement(option, "СвСтрПроисх", {"КодСтр": item.country_code or "643", "НаимСтран": "Россия"})
        SubElement(option, "ВесГруз", {
            "ВесНетто": quantity(item.weight_net, 3, 17),
            "ВесБрутто": quantity(item.weight_gross, 3, 17),
        })
    _point(cargo, "АдрГруз", "АдрПриемГруз", card.loading_address)
    _point(cargo, "АдрПунктНазн", "АдрВыдГруз", card.unloading_address)
    _party(body, card.customer, "СвКлнт")
    _party(body, card.forwarder, "СвЭксп")
    contract = SubElement(body, "ДогТрЭксп", {
        "РеквНаимДок": (card.contract_name or "").strip() or "Договор транспортной экспедиции",
        "РеквНомерДок": card.contract_number.strip(),
        "РеквДатаДок": shown_date(card.contract_date),
    })
    _contract_side(contract, card.customer)
    _contract_side(contract, card.forwarder)
    signature = SubElement(document, "ПодпИнфКлнт", {"СпосПодтПолном": "1"})
    add_fio(signature, card.customer)
    return prettify(root, "UTF-8")


def _party(parent, party, tag: str) -> None:
    node = SubElement(parent, tag)
    add_identity(node, party)


def _point(parent, outer: str, inner: str, address: str) -> None:
    holder = SubElement(parent, outer)
    point = SubElement(holder, inner)
    address_node = SubElement(point, "Адрес")
    SubElement(address_node, "АдрИнф", {
        "КодСтр": "643",
        "НаимСтр": "Россия",
        "АдрТекст": address.strip(),
    })


def _contract_side(parent, party) -> None:
    side = SubElement(parent, "РеквИдРекСост")
    inn = "".join(ch for ch in (party.inn or "") if ch.isdigit())
    tag = "ИННФЛ" if party.is_individual else "ИННЮЛ"
    SubElement(side, tag).text = inn


def _delivery_window(card: ShipmentCard) -> dict:
    attrs = {}
    if card.unloading_date:
        text = shown_date(card.unloading_date)
        attrs["ДатДостГрС"] = text
        attrs["ДатДостГрПо"] = text
    start = clock(card.unloading_time_from)
    end = clock(card.unloading_time_to)
    if start and end:
        attrs["ВрДостГр"] = f"{start}-{end}+03:00"
    return attrs
