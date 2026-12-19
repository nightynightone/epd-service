"""Заказ и заявка грузоотправителя (ON_ZAKZVGO, КНД 1110361, windows-1251)."""

from datetime import datetime
from xml.etree.ElementTree import Element, SubElement

from ..company_rules import apply_company_rules
from ..models.shipment import ShipmentCard
from .fns_xml import (
    PROGRAM,
    TARE_2,
    Gaps,
    add_fio,
    add_party_block,
    file_id,
    flag01,
    mass_method,
    prettify,
    quantity,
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


def generate_ezz(card: ShipmentCard, carrier_box_id: str = "", forwarder_box_id: str = "") -> str:
    apply_company_rules(card)
    gaps = Gaps()
    require_text(gaps, card.number, "номер заказа")
    require_date(gaps, card.date, "дата заказа")
    require_text(gaps, card.forwarder.name if card.forwarder else "", "наименование экспедитора")
    require_party(gaps, card.shipper, "грузоотправителя", kpp=True, phone_limit=255)
    require_party(gaps, card.carrier, "перевозчика", kpp=True, phone_limit=255)
    submitted = zone_datetime(card.pickup_datetime, card.loading_date, card.loading_time_from)
    require_text(
        gaps, submitted,
        "дата и время подачи транспортного средства (ячейка «Погрузка: время с» или B18 листа «1. Поручение»)",
    )
    require_text(gaps, card.pickup_address or card.loading_address, "адрес пункта подачи")
    require_text(gaps, card.loading_address, "адрес погрузки")
    require_text(gaps, card.unloading_address, "адрес выгрузки")
    require_text(gaps, norms(card), "указания по нормам перевозки")
    require_text(gaps, card.cargo_items[0].food_flag if card.cargo_items else "", "сведения о пищевой продукции")
    vehicle_type = (card.vehicle_body_type or card.vehicle_kind or "").strip()
    require_text(gaps, vehicle_type, "тип транспортного средства")
    if quantity(card.vehicle_capacity_t, 2, 5) == "" or card.vehicle_capacity_t is None:
        gaps.add("грузоподъёмность транспортного средства, т")
    if quantity(card.vehicle_volume_m3, 2, 5) == "" or card.vehicle_volume_m3 is None:
        gaps.add("вместимость транспортного средства, м³")
    who = signer_party(card)
    require_signer(gaps, who, "подписанта грузоотправителя", position=True)
    function = require_choice(gaps, card.doc_func, {"Заказ", "Заявка"}, "функция документа (Заказ или Заявка)")
    if function == "Заявка":
        require_text(gaps, card.contract_name, "наименование договора организатора перевозки")
        require_text(gaps, card.contract_number, "номер договора организатора перевозки")
        require_date(gaps, card.contract_date, "дата договора организатора перевозки")
    country = require_country_code(gaps, card.address_country_code, "код страны адреса (3 цифры)")
    authority = require_choice(
        gaps, card.signer_authority, {"1", "2", "3", "4", "5", "6"},
        "полномочия подписанта (1–6)", {"3", "5"},
    )
    if not card.cargo_items:
        gaps.add("груз")
    for item in card.cargo_items:
        title = (item.name or "").strip() or "груз"
        require_text(gaps, item.name, f"наименование груза «{title}»")
        require_text(gaps, item.condition, f"состояние груза «{title}»")
        if not TARE_2.fullmatch((item.package_code or "").strip().upper()):
            gaps.add(f"код тары груза «{title}» (ровно 2 символа)")
        if not item.places or item.places < 1:
            gaps.add(f"количество мест груза «{title}»")
        if not mass_method(item.mass_method):
            gaps.add(f"метод определения массы груза «{title}» (01, 02 или 03)")
        if quantity(item.volume, 2, 5) == "" or item.volume is None:
            gaps.add(f"объём груза «{title}», м³")
        if not flag01(item.distributable):
            gaps.add(f"возможность распределения груза «{title}» (да или нет)")
        if not flag01(item.divisible):
            gaps.add(f"делимость груза «{title}» (да или нет)")
        if quantity(item.weight_gross, 3, 17) == "" or item.weight_gross is None:
            gaps.add(f"вес брутто груза «{title}»")
        for value, label in (
            (item.height_m, "высота"),
            (item.length_m, "длина"),
            (item.width_m, "ширина"),
        ):
            if quantity(value, 3, 5) == "" or value is None:
                gaps.add(f"{label} грузового места «{title}», м")
    gaps.raise_if_any()
    return _build(card, carrier_box_id, forwarder_box_id, who, {
        "function": function,
        "country": country,
        "authority": authority,
    })


def _build(card: ShipmentCard, carrier_box_id: str, forwarder_box_id: str, signer, chosen: dict) -> str:
    shown = shown_date(card.date)
    function = chosen["function"]
    root = Element("Файл", {
        "ИдФайл": file_id("ON_ZAKZVGO", [carrier_box_id, forwarder_box_id], stamp_date(card.date)),
        "ВерсПрог": PROGRAM,
        "ВерсФорм": "5.01",
    })
    document = SubElement(root, "Документ", {
        "КНД": "1110361",
        "Функция": function,
        "ДатИнфГО": shown,
        "ВрИнфГО": datetime.now().strftime("%H:%M:%S"),
        "НаимЭкСубСост": card.forwarder.name.strip(),
    })
    if function == "Заявка":
        contract = SubElement(document, "ДогОргПрвз", {
            "НаимДок": card.contract_name.strip(),
            "НомерДок": card.contract_number.strip(),
            "ДатаДок": shown_date(card.contract_date),
        })
        for party in (card.shipper, card.forwarder):
            side = SubElement(contract, "ИдРекСост")
            inn = "".join(ch for ch in (party.inn or "") if ch.isdigit())
            SubElement(side, "ИННФЛ" if party.is_individual else "ИННЮЛ").text = inn
    body = SubElement(document, "СодИнфГО", {
        "СодОпер": "Предоставление заказа и заявки на перевозку груза автомобильным транспортом",
        "НомЗак": card.number.strip(),
        "ДатаЗак": shown,
        "УкНормПрвз": norms(card),
        "ПрвзПищПрод": card.cargo_items[0].food_flag.strip(),
    })
    add_party_block(
        body, "СвГО", card.shipper, contact_tag="Конт", phone_limit=255, with_address=True,
        country_code=chosen["country"],
    )
    add_party_block(
        body, "СвПрв", card.carrier, contact_tag="Конт", phone_limit=255, with_address=True,
        country_code=chosen["country"],
    )
    submission = SubElement(body, "ПунктПод", {
        "ДатВрПод": zone_datetime(card.pickup_datetime, card.loading_date, card.loading_time_from),
        "НалКоорТочВрПод": "0",
    })
    _user_address(
        submission, "АдрПунктПод", card.pickup_address or card.loading_address, chosen["country"]
    )
    _operation_point(body, "Погрузка", card.loading_address, card.shipper, chosen["country"])
    delivery = zone_datetime(None, card.unloading_date, card.unloading_time_from)
    _operation_point(
        body, "Выгрузка", card.unloading_address, None, chosen["country"], when=delivery
    )
    for item in card.cargo_items:
        option = SubElement(body, "ОпГруз", {
            "НаимГруз": item.name.strip(),
            "СостГруз": item.condition.strip(),
            "ВидТар": item.package_code.strip().upper(),
            "КолГрМест": str(item.places),
            "МетОпрМасс": mass_method(item.mass_method),
            "Объем": quantity(item.volume, 2, 5),
            "РаспрГр": flag01(item.distributable),
            "ДелГр": flag01(item.divisible),
        })
        SubElement(option, "МасГруз", {"МасБрутЗнач": quantity(item.weight_gross, 3, 17)})
        SubElement(option, "РазмерГрМест", {
            "ВысЗнач": quantity(item.height_m, 3, 5),
            "ДлЗнач": quantity(item.length_m, 3, 5),
            "ШирЗнач": quantity(item.width_m, 3, 5),
        })
    SubElement(body, "ПарТСПрвз", {
        "Тип": (card.vehicle_body_type or card.vehicle_kind).strip(),
        "Грузопод": quantity(card.vehicle_capacity_t, 2, 5),
        "Вместим": quantity(card.vehicle_volume_m3, 2, 5),
    })
    signature = SubElement(document, "ПодпИнфГО", {
        "Должн": signer.signer_position.strip(),
        "СпосПодтПолном": chosen["authority"],
    })
    add_fio(signature, signer)
    return prettify(root, "windows-1251")


def _user_address(parent, tag: str, address: str, country: str) -> None:
    point = SubElement(parent, tag)
    holder = SubElement(point, "Адрес")
    SubElement(holder, "АдрИнф", {"КодСтр": country, "АдрТекст": address.strip()})


def _operation_point(
    parent, operation: str, address: str, owner, country: str, *, when: str = ""
) -> None:
    attrs = {"Опер": operation}
    if when:
        attrs["ДатВрОпер"] = when
        attrs["НалКоорТочВрОпер"] = "0"
    point = SubElement(parent, "АдрПункт", attrs)
    _user_address(point, "АдресПункт", address, country)
    if owner is None:
        return
    inn = "".join(ch for ch in (owner.inn or "") if ch.isdigit())
    SubElement(point, "ОргВладИнфр", {
        "НаимВладИнфр": owner.name.strip(),
        "ИННВладИнфр": inn,
    })
