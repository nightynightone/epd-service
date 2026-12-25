"""Титул грузоотправителя ЭТрН (ON_TRNACLGROT, КНД 1110339, windows-1251)."""

from datetime import datetime
from xml.etree.ElementTree import Element, SubElement

from ..company_rules import apply_company_rules, split_fio
from ..models.shipment import Party, ShipmentCard
from .fns_xml import (
    PROGRAM,
    TARE_2,
    Gaps,
    add_fio,
    add_party_block,
    fio_of,
    file_id,
    mass_method,
    observer_id,
    participant_id,
    phone,
    prettify,
    quantity,
    require_bool_choice,
    require_choice,
    require_country_code,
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
    apply_company_rules(card)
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
    arrived = zone_datetime(card.loading_arrived_at) or planned
    departed = zone_datetime(card.loading_departed_at) or planned
    require_text(
        gaps, planned,
        "заявленные дата и время подачи под погрузку (ячейка «Погрузка: время с» или B18 листа «1. Поручение»)",
    )
    require_text(
        gaps, arrived,
        "фактические дата и время прибытия на погрузку (ячейка «Фактическое прибытие на погрузку»)",
    )
    require_text(
        gaps, departed,
        "фактические дата и время убытия с погрузки (ячейка «Фактическое убытие с погрузки»)",
    )
    same_loader = (card.loader_same_as_go or "").strip()
    same_owner = (card.owner_same_as_go or "").strip()
    same_loader = require_choice(
        gaps, same_loader, {"1", "2"},
        "совпадает ли грузоотправитель с лицом, которое грузит (1 или 2)",
    )
    same_owner = require_choice(
        gaps, same_owner, {"1", "2", "3"},
        "совпадает ли грузоотправитель с владельцем пункта погрузки (1, 2 или 3)",
    )
    require_text(gaps, card.driver_last_name, "фамилия водителя")
    require_text(gaps, card.driver_first_name, "имя водителя")
    if not phone(card.driver_phone, 20):
        gaps.add("телефон водителя")
    plate = "".join((card.vehicle_plate or "").split())
    if not plate or len(plate) > 9:
        gaps.add("регистрационный номер транспортного средства (не длиннее 9 знаков)")
    ownership = (card.vehicle_ownership or "").strip()
    if ownership not in {"1", "2", "3", "4", "5"}:
        gaps.add("тип владения транспортным средством (1–5)")
        ownership = ""
    lease = None
    if ownership in {"3", "4", "5"}:
        lease_name = (card.lease_doc_name or "").strip()
        lease_number = (card.lease_doc_number or "").strip()
        lease_date = shown_date(card.lease_doc_date)
        if not lease_name or not lease_number or not lease_date:
            gaps.add("основание владения ТС (наименование, номер и дата)")
        else:
            lease = {"НаимДок": lease_name, "НомерДок": lease_number, "ДатаДок": lease_date}
    require_text(gaps, card.vehicle_body_type or card.vehicle_kind, "тип транспортного средства")
    require_text(gaps, card.vehicle_make, "марка транспортного средства")
    if quantity(card.vehicle_capacity_t, 2, 5) == "" or card.vehicle_capacity_t is None:
        gaps.add("грузоподъёмность транспортного средства, т")
    if quantity(card.vehicle_volume_m3, 2, 4) == "" or card.vehicle_volume_m3 is None:
        gaps.add("вместимость транспортного средства, м³ (для ЭТрН не больше 99,99)")
    who = signer_party(card)
    require_signer(gaps, who, "подписанта грузоотправителя", position=False)
    require_text(gaps, card.operation_text, "содержание операции")
    require_text(gaps, card.fact_title, "наименование по факту хозяйственной жизни")
    country = require_country_code(gaps, card.address_country_code, "код страны адреса (3 цифры)")
    forwarder_flag = require_bool_choice(
        gaps, card.go_is_forwarder, "грузоотправитель является экспедитором"
    )
    customer_order = False
    observer = ""
    carrier_id = participant_id(carrier_box_id) or participant_id(
        card.carrier.edo_id if card.carrier else ""
    )
    consignee_id = participant_id(consignee_box_id) or participant_id(
        card.consignee.edo_id if card.consignee else ""
    )
    forwarder_id = participant_id(forwarder_box_id) or participant_id(
        card.forwarder.edo_id if card.forwarder else ""
    )
    if forwarder_flag == "1":
        # Schematron: СвГО/@ГОЭксп=1 requires СвЗак. Missing customer data is a gap,
        # not a warning that still lets the incomplete XML download.
        customer_order = True
        require_party(gaps, card.customer, "заказчика", kpp=False, phone_limit=255)
        require_text(gaps, card.contract_number, "номер договора для блока СвЗак")
        require_date(gaps, card.contract_date, "дата договора для блока СвЗак")
        observer = observer_id(card.customer.edo_id if card.customer else "")
        named = {item for item in (carrier_id, consignee_id, forwarder_id) if item}
        if observer and observer in named:
            observer = ""
        elif not observer:
            raw = participant_id(card.customer.edo_id if card.customer else "")
            if raw:
                note = (
                    "ЭТрН: заказчик не указан как иной получатель — "
                    "идентификатор ЭДО заказчика не подходит для ИдПолИной."
                )
            else:
                note = (
                    "ЭТрН: заказчик не указан как иной получатель — "
                    "нет идентификатора ЭДО заказчика."
                )
            if note not in card.warnings:
                card.warnings.append(note)
    if same_loader == "2" and not _loader_worker(card)[0]:
        gaps.add("работник погрузки: ФИО и должность (контакт грузоотправителя или его подписант)")
    status = require_choice(
        gaps, card.signer_status, {"1", "2", "3", "4", "5", "6"},
        "статус подписанта (1–6)", {"2", "5"},
    )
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
    return _build(card, carrier_box_id, consignee_box_id, forwarder_box_id, who, plate, {
        "country": country,
        "forwarder": forwarder_flag,
        "customer_order": customer_order,
        "observer": observer,
        "carrier_id": carrier_id,
        "consignee_id": consignee_id,
        "forwarder_id": forwarder_id,
        "loader": same_loader,
        "owner": same_owner,
        "ownership": ownership,
        "lease": lease,
        "status": status,
        "planned": planned,
        "arrived": arrived,
        "departed": departed,
    })


def _build(
    card: ShipmentCard,
    carrier_box_id: str,
    consignee_box_id: str,
    forwarder_box_id: str,
    signer,
    plate: str,
    chosen: dict,
) -> str:
    shown = shown_date(card.date)
    order_date = shown_date(card.contract_date or card.date)
    observer = chosen.get("observer") or ""
    root = Element("Файл", {
        "ИдФайл": file_id(
            "ON_TRNACLGROT",
            [chosen["carrier_id"], chosen["consignee_id"], chosen["forwarder_id"]],
            stamp_date(card.date),
            other_recipients=bool(observer),
        ),
        "ВерсПрог": PROGRAM,
        "ВерсФорм": "5.01",
    })
    if observer:
        SubElement(root, "ИдПолИной").text = observer
    document = SubElement(root, "Документ", {
        "КНД": "1110339",
        "ПоФактХЖ": card.fact_title.strip(),
        "ДатИнфГО": shown,
        "ВрИнфГО": datetime.now().strftime("%H:%M:%S"),
        "НаимЭкСубСост": card.forwarder.name.strip(),
    })
    body = SubElement(document, "СодИнфГО", {
        "СодОпер": card.operation_text.strip(),
        "НомерТрН": (card.trn_number or card.number).strip(),
        "ДатаТрН": shown,
        "НомЗак": (card.contract_number or card.number).strip(),
        "ДатаЗак": order_date,
    })
    go_party = card.forwarder if chosen["forwarder"] == "1" else card.shipper
    shipper = SubElement(body, "СвГО", {"ГОЭксп": chosen["forwarder"]})
    add_party_block(
        shipper, "РекИдентГО", go_party, contact_tag="Контакт", phone_limit=255, with_address=True,
        country_code=chosen["country"],
    )
    if chosen["forwarder"] == "1" and chosen.get("customer_order"):
        _customer_order(body, card, chosen)
    consignee = SubElement(body, "СвГП")
    add_party_block(
        consignee, "РекИдентГП", card.consignee, contact_tag="Контакт", phone_limit=255, with_address=True,
        country_code=chosen["country"],
    )
    _user_point(consignee, "АдресДостГр", card.unloading_address, chosen["country"])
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
    instruction_attrs = {"УкНормПрвз": norms(card)}
    delivery = zone_datetime(None, card.unloading_date, card.unloading_time_from)
    if delivery:
        instruction_attrs["ДатВрДостГр"] = delivery
        instruction_attrs["НалКоорТочВрДост"] = "0"
    instructions = SubElement(body, "УказГО", instruction_attrs)
    redirect = SubElement(instructions, "СвПА", {
        "ЛицоПА": card.redirect_party.strip(),
        "СпосПерУкПА": REDIRECT_NOTICE,
    })
    contact = SubElement(redirect, "КонтПА")
    redirect_party = go_party if card.redirect_party.strip() == "Грузоотправитель" else card.consignee
    redirect_phone = phone(redirect_party.phone, 255) if redirect_party is not None else ""
    if not redirect_phone and card.redirect_party.strip() == "Грузоотправитель" and card.shipper is not None:
        redirect_phone = phone(card.shipper.phone, 255)
    SubElement(contact, "Тлф").text = redirect_phone
    add_party_block(
        body, "СвПер", card.carrier, contact_tag="Контакт", phone_limit=255, with_address=True,
        country_code=chosen["country"],
    )
    driver = SubElement(body, "СвВодит")
    SubElement(driver, "Тлф").text = phone(card.driver_phone, 20)
    attrs = {"Фамилия": card.driver_last_name.strip(), "Имя": card.driver_first_name.strip()}
    if (card.driver_middle_name or "").strip():
        attrs["Отчество"] = card.driver_middle_name.strip()
    SubElement(driver, "ФИО", attrs)
    vehicle = SubElement(body, "СвТС")
    truck = SubElement(vehicle, "ТС", {
        "РегНомер": plate,
        "ТипВлад": chosen["ownership"],
    })
    SubElement(truck, "ПарТС", {
        "Тип": (card.vehicle_body_type or card.vehicle_kind).strip(),
        "Марка": card.vehicle_make.strip(),
        "Грузопод": quantity(card.vehicle_capacity_t, 2, 5),
        "Вместим": quantity(card.vehicle_volume_m3, 2, 4),
    })
    if chosen["lease"]:
        lease = SubElement(truck, "ОснАрЛиз", chosen["lease"])
        side = SubElement(lease, "ИдРекСост")
        inn = "".join(ch for ch in ((card.carrier.inn if card.carrier else "") or "") if ch.isdigit())
        person = bool(card.carrier and card.carrier.is_individual)
        SubElement(side, "ИННФЛ" if person else "ИННЮЛ").text = inn
    loading = SubElement(body, "СвПогруз", {
        "ЗаявПогр": chosen["planned"],
        "НалКоорТочВрЗаяв": "0",
        "ФДатВрПриб": chosen["arrived"],
        "НалКоорТочВрФПогр": "0",
        "ФДатВрУбыт": chosen["departed"],
        "НалКоорТочВрФУбыт": "0",
        "МасБрутОтгр": quantity(card.cargo_items[0].weight_gross, 3, 17),
        "МетОпрМасс": mass_method(card.cargo_items[0].mass_method),
        "КолМестПрием": str(card.cargo_items[0].places),
    })
    _user_point(loading, "ФАдресПогр", card.loading_address, chosen["country"])
    loader = SubElement(loading, "СвЛицПогрГр", {"СовпГОП": chosen["loader"]})
    if chosen["loader"] == "1":
        _shipper_inn(loader, go_party)
    elif chosen["loader"] == "2":
        _loading_person(loader, card, chosen)
    owner = SubElement(loading, "ВладИнфр", {"СовпГОВ": chosen["owner"]})
    if chosen["owner"] == "1":
        _shipper_inn(owner, go_party)
    elif chosen["owner"] == "2":
        add_party_block(
            owner, "РекВладИнф", card.shipper, contact_tag="Контакт", phone_limit=255,
            with_address=True, country_code=chosen["country"],
        )
    signature_attrs = {"СтатПодп": chosen["status"]}
    if (signer.signer_position or "").strip():
        signature_attrs["Должн"] = signer.signer_position.strip()
    signature = SubElement(document, "Подписант", signature_attrs)
    add_fio(signature, signer)
    return prettify(root, "windows-1251")


def _user_point(parent, tag: str, address: str, country: str) -> None:
    point = SubElement(parent, tag)
    SubElement(point, "АдресИнф", {"КодСтр": country, "АдрТекст": address.strip()})


def _customer_order(body, card: ShipmentCard, chosen: dict) -> None:
    order = SubElement(body, "СвЗак")
    add_party_block(
        order, "РекИдентЗак", card.customer, contact_tag="Контакт", phone_limit=255,
        with_address=True, country_code=chosen["country"],
    )
    basis = SubElement(order, "ДогУслПер", {
        "НаимДок": (card.contract_name or "Договор транспортной экспедиции").strip(),
        "НомерДок": card.contract_number.strip(),
        "ДатаДок": shown_date(card.contract_date),
    })
    for party in (card.customer, card.forwarder):
        _inn_side(basis, party)


def _loading_person(parent, card: ShipmentCard, chosen: dict) -> None:
    add_party_block(
        parent, "РекЛицПогрГр", card.shipper, contact_tag="Контакт", phone_limit=255,
        with_address=True, country_code=chosen["country"],
    )
    shown = shown_date(card.date)
    basis = SubElement(parent, "ОснПогрГр", {
        "НаимДок": f"Поручение экспедитору № {card.number.strip()} от {shown}",
        "НомерДок": card.number.strip(),
        "ДатаДок": shown,
    })
    for party in (card.customer, card.forwarder):
        _inn_side(basis, party)
    found, position = _loader_worker(card)
    worker = SubElement(parent, "РабЛицПогрГр", {"Должность": position})
    SubElement(worker, "ОДолжОб").text = "должностные обязанности"
    last_name, first_name, middle_name = found
    attrs = {"Фамилия": last_name, "Имя": first_name}
    if middle_name:
        attrs["Отчество"] = middle_name
    SubElement(worker, "ФИО", attrs)


def _loader_worker(card: ShipmentCard) -> tuple[tuple[str, str, str] | None, str]:
    shipper = card.shipper
    if shipper is None:
        return None, ""
    position = (shipper.signer_position or "").strip()
    found = split_fio(shipper.contact_person or "") or split_fio(shipper.signer or "") or fio_of(shipper)
    if not found or not position:
        return None, position
    return found, position


def _inn_side(parent, party: Party | None) -> None:
    if party is None:
        return
    inn = "".join(ch for ch in (party.inn or "") if ch.isdigit())
    if not inn:
        return
    side = SubElement(parent, "ИдРекСост")
    SubElement(side, "ИННФЛ" if party.is_individual else "ИННЮЛ").text = inn


def _shipper_inn(parent, party: Party) -> None:
    node = SubElement(parent, "ИдентРекГО")
    inn = "".join(ch for ch in (party.inn or "") if ch.isdigit())
    SubElement(node, "ИННФЛ" if party.is_individual else "ИННЮЛ").text = inn
