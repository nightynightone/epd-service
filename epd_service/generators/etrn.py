"""Титул грузоотправителя ЭТрН (ON_TRNACLGROT, КНД 1110339, windows-1251)."""

from datetime import datetime
from xml.etree.ElementTree import Element, SubElement

from ..models.shipment import Party, ShipmentCard
from .fns_xml import (
    PROGRAM,
    TARE_2,
    Gaps,
    add_fio,
    add_party_block,
    file_id,
    mass_method,
    phone,
    prettify,
    quantity,
    require_date,
    require_party,
    require_signer,
    norms,
    require_text,
    shown_date,
    signer_party,
    stamp_date,
    zone_datetime,
)

REDIRECT_NOTICE = "Электронное уведомление перевозчика о переадресовке"


def generate_etrn(
    card: ShipmentCard,
    carrier_box_id: str = "",
    consignee_box_id: str = "",
    forwarder_box_id: str = "",
) -> str:
    gaps = Gaps()
    require_text(gaps, card.number, "номер транспортной накладной")
    require_date(gaps, card.date, "дата транспортной накладной")
    require_text(gaps, card.contract_number or card.number, "номер заказа")
    order_date = card.contract_date or card.date
    require_date(gaps, order_date, "дата заказа")
    require_text(gaps, card.forwarder.name if card.forwarder else "", "наименование экспедитора")
    require_party(gaps, card.shipper, "грузоотправителя", kpp=True, phone_limit=255)
    require_party(gaps, card.consignee, "грузополучателя", kpp=True, phone_limit=255)
    require_party(gaps, card.carrier, "перевозчика", kpp=True, phone_limit=255)
    require_text(gaps, card.loading_address, "адрес погрузки")
    require_text(gaps, card.unloading_address, "адрес выгрузки")
    require_text(gaps, norms(card), "указания грузоотправителя по нормам перевозки")
    redirect = (card.redirect_party or "").strip()
    if redirect not in {"Грузоотправитель", "Грузополучатель"}:
        gaps.add("кто может переадресовать груз (грузоотправитель или грузополучатель)")
    planned = zone_datetime(None, card.loading_date, card.loading_time_from)
    require_text(gaps, planned, "заявленные дата и время подачи под погрузку")
    arrived = zone_datetime(card.loading_arrived_at)
    departed = zone_datetime(card.loading_departed_at)
    require_text(gaps, arrived, "фактические дата и время прибытия на погрузку")
    require_text(gaps, departed, "фактические дата и время убытия с погрузки")
    same_loader = (card.loader_same_as_go or "").strip()
    same_owner = (card.owner_same_as_go or "").strip()
    if same_loader not in {"1", "2"}:
        gaps.add("совпадает ли грузоотправитель с лицом, которое грузит (1 или 2)")
    if same_owner not in {"1", "2", "3"}:
        gaps.add("совпадает ли грузоотправитель с владельцем пункта погрузки (1, 2 или 3)")
    require_text(gaps, card.driver_last_name, "фамилия водителя")
    require_text(gaps, card.driver_first_name, "имя водителя")
    if not phone(card.driver_phone, 20):
        gaps.add("телефон водителя")
    plate = "".join((card.vehicle_plate or "").split())
    if not plate or len(plate) > 9:
        gaps.add("регистрационный номер транспортного средства (не длиннее 9 знаков)")
    if (card.vehicle_ownership or "").strip() not in {"1", "2", "3", "4", "5"}:
        gaps.add("тип владения транспортным средством (1–5)")
    require_text(gaps, card.vehicle_body_type or card.vehicle_kind, "тип транспортного средства")
    require_text(gaps, card.vehicle_make, "марка транспортного средства")
    if quantity(card.vehicle_capacity_t, 2, 5) == "" or card.vehicle_capacity_t is None:
        gaps.add("грузоподъёмность транспортного средства, т")
    if quantity(card.vehicle_volume_m3, 2, 4) == "" or card.vehicle_volume_m3 is None:
        gaps.add("вместимость транспортного средства, м³ (для ЭТрН не больше 99,99)")
    who = signer_party(card)
    require_signer(gaps, who, "подписанта грузоотправителя", position=False)
    if not card.cargo_items:
        gaps.add("груз")
    for item in card.cargo_items:
        title = (item.name or "").strip() or "груз"
        require_text(gaps, item.name, f"наименование груза «{title}»")
        require_text(gaps, item.condition, f"состояние груза «{title}»")
        require_text(gaps, item.packaging, f"способ упаковки груза «{title}»")
        if not TARE_2.fullmatch((item.package_code or "").strip().upper()):
            gaps.add(f"код тары груза «{title}» (ровно 2 символа)")
        if not item.places or item.places < 1:
            gaps.add(f"количество мест груза «{title}»")
        require_text(gaps, item.marking, f"маркировка груза «{title}»")
        if quantity(item.weight_gross, 3, 17) == "" or item.weight_gross is None:
            gaps.add(f"вес брутто груза «{title}»")
        if not mass_method(item.mass_method):
            gaps.add(f"метод определения массы груза «{title}» (01, 02 или 03)")
    gaps.raise_if_any()
    return _build(card, carrier_box_id, consignee_box_id, forwarder_box_id, who, plate)


def _build(
    card: ShipmentCard,
    carrier_box_id: str,
    consignee_box_id: str,
    forwarder_box_id: str,
    signer,
    plate: str,
) -> str:
    shown = shown_date(card.date)
    order_date = shown_date(card.contract_date or card.date)
    root = Element("Файл", {
        "ИдФайл": file_id(
            "ON_TRNACLGROT",
            [carrier_box_id, consignee_box_id, forwarder_box_id],
            stamp_date(card.date),
        ),
        "ВерсПрог": PROGRAM,
        "ВерсФорм": "5.01",
    })
    document = SubElement(root, "Документ", {
        "КНД": "1110339",
        "ПоФактХЖ": "Транспортная накладная, информация грузоотправителя",
        "ДатИнфГО": shown,
        "ВрИнфГО": datetime.now().strftime("%H:%M:%S"),
        "НаимЭкСубСост": card.forwarder.name.strip(),
    })
    body = SubElement(document, "СодИнфГО", {
        "СодОпер": (
            "Лицом, осуществляющим погрузку груза, при указанных обстоятельствах "
            "передан водителю груз с указанными характеристиками"
        ),
        "НомерТрН": (card.trn_number or card.number).strip(),
        "ДатаТрН": shown,
        "НомЗак": (card.contract_number or card.number).strip(),
        "ДатаЗак": order_date,
    })
    shipper = SubElement(body, "СвГО", {"ГОЭксп": "1" if card.go_is_forwarder else "0"})
    add_party_block(
        shipper, "РекИдентГО", card.shipper, contact_tag="Контакт", phone_limit=255, with_address=True
    )
    consignee = SubElement(body, "СвГП")
    add_party_block(
        consignee, "РекИдентГП", card.consignee, contact_tag="Контакт", phone_limit=255, with_address=True
    )
    _user_point(consignee, "АдресДостГр", card.unloading_address)
    cargo = SubElement(body, "СвГруз")
    for item in card.cargo_items:
        option = SubElement(cargo, "ОпГруз", {
            "НаимГруз": item.name.strip(),
            "СостГруз": item.condition.strip(),
            "СпУпак": item.packaging.strip(),
            "ВидТар": item.package_code.strip().upper(),
            "КолМестГр": str(item.places),
        })
        SubElement(option, "Марк").text = item.marking.strip()
        SubElement(option, "ПлМасГруз", {"МасБрутЗнач": quantity(item.weight_gross, 3, 17)})
    instructions = SubElement(body, "УказГО", {
        "УкНормПрвз": norms(card),
    })
    redirect = SubElement(instructions, "СвПА", {
        "ЛицоПА": card.redirect_party.strip(),
        "СпосПерУкПА": REDIRECT_NOTICE,
    })
    contact = SubElement(redirect, "КонтПА")
    redirect_party = card.shipper if card.redirect_party.strip() == "Грузоотправитель" else card.consignee
    SubElement(contact, "Тлф").text = phone(redirect_party.phone, 255)
    add_party_block(body, "СвПер", card.carrier, contact_tag="Контакт", phone_limit=255, with_address=True)
    driver = SubElement(body, "СвВодит")
    SubElement(driver, "Тлф").text = phone(card.driver_phone, 20)
    attrs = {"Фамилия": card.driver_last_name.strip(), "Имя": card.driver_first_name.strip()}
    if (card.driver_middle_name or "").strip():
        attrs["Отчество"] = card.driver_middle_name.strip()
    SubElement(driver, "ФИО", attrs)
    vehicle = SubElement(body, "СвТС")
    truck = SubElement(vehicle, "ТС", {
        "РегНомер": plate,
        "ТипВлад": card.vehicle_ownership.strip(),
    })
    SubElement(truck, "ПарТС", {
        "Тип": (card.vehicle_body_type or card.vehicle_kind).strip(),
        "Марка": card.vehicle_make.strip(),
        "Грузопод": quantity(card.vehicle_capacity_t, 2, 5),
        "Вместим": quantity(card.vehicle_volume_m3, 2, 4),
    })
    loading = SubElement(body, "СвПогруз", {
        "ЗаявПогр": zone_datetime(None, card.loading_date, card.loading_time_from),
        "НалКоорТочВрЗаяв": "0",
        "ФДатВрПриб": zone_datetime(card.loading_arrived_at),
        "НалКоорТочВрФПогр": "0",
        "ФДатВрУбыт": zone_datetime(card.loading_departed_at),
        "НалКоорТочВрФУбыт": "0",
        "МасБрутОтгр": quantity(card.cargo_items[0].weight_gross, 3, 17),
        "МетОпрМасс": mass_method(card.cargo_items[0].mass_method),
        "КолМестПрием": str(card.cargo_items[0].places),
    })
    _user_point(loading, "ФАдресПогр", card.loading_address)
    loader = SubElement(loading, "СвЛицПогрГр", {"СовпГОП": card.loader_same_as_go.strip()})
    if card.loader_same_as_go.strip() == "1":
        _shipper_inn(loader, card.shipper)
    owner = SubElement(loading, "ВладИнфр", {"СовпГОВ": card.owner_same_as_go.strip()})
    if card.owner_same_as_go.strip() == "1":
        _shipper_inn(owner, card.shipper)
    signature_attrs = {"СтатПодп": "1"}
    if (signer.signer_position or "").strip():
        signature_attrs["Должн"] = signer.signer_position.strip()
    signature = SubElement(document, "Подписант", signature_attrs)
    add_fio(signature, signer)
    return prettify(root, "windows-1251")


def _user_point(parent, tag: str, address: str) -> None:
    point = SubElement(parent, tag)
    SubElement(point, "АдресИнф", {"КодСтр": "643", "АдрТекст": address.strip()})


def _shipper_inn(parent, party: Party) -> None:
    node = SubElement(parent, "ИдентРекГО")
    inn = "".join(ch for ch in (party.inn or "") if ch.isdigit())
    SubElement(node, "ИННФЛ" if party.is_individual else "ИННЮЛ").text = inn
