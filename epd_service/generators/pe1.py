"""Поручение экспедитору, информация клиента (ON_POREXPKLT, КНД 1110486)."""

import re
from datetime import datetime
from xml.etree.ElementTree import Element, SubElement

from ..company_rules import apply_company_rules
from ..models.shipment import ShipmentCard
from ..fields import vehicle_kind_code
from .fns_xml import (
    PROGRAM,
    Gaps,
    add_fio,
    add_identity,
    clock,
    file_id,
    fio_of,
    prettify,
    quantity,
    require_bool_choice,
    require_choice,
    require_country_code,
    require_date,
    require_party,
    require_signer,
    require_text,
    shown_date,
    stamp_date,
)


def generate_pe1(card: ShipmentCard, expeditor_box_id: str = "", client_box_id: str = "") -> str:
    apply_company_rules(card)
    gaps = Gaps()
    require_text(gaps, card.number, "номер поручения")
    require_date(gaps, card.date, "дата поручения")
    require_date(gaps, card.loading_date, "дата отгрузки")
    require_text(gaps, card.loading_address, "адрес погрузки")
    require_text(gaps, card.unloading_address, "адрес выгрузки")
    require_party(gaps, card.customer, "заказчика", kpp=False)
    require_party(gaps, card.forwarder, "экспедитора", kpp=False)
    require_party(gaps, card.shipper, "грузоотправителя", kpp=False)
    require_party(gaps, card.consignee, "грузополучателя", kpp=False)
    require_text(gaps, card.contract_number, "номер договора транспортной экспедиции")
    require_date(gaps, card.contract_date, "дата договора транспортной экспедиции")
    draft_signer = not fio_of(card.customer)
    if draft_signer:
        if "draft: пустой подписант" not in card.warnings:
            card.warnings.append("draft: пустой подписант")
    else:
        require_signer(gaps, card.customer, "подписанта заказчика", position=False)
    require_text(gaps, card.contract_name, "наименование договора транспортной экспедиции")
    kind = vehicle_kind_code(card.vehicle_kind) or (
        card.vehicle_type if card.vehicle_type in {"1", "2", "3", "4", "5"} else ""
    )
    if not kind:
        gaps.add("вид транспортного средства (1–5)")
    country = require_country_code(gaps, card.address_country_code, "код страны адреса (3 цифры)")
    require_text(gaps, card.address_country_name, "наименование страны адреса")
    cargo_docs = require_choice(gaps, card.cargo_docs, {"0", "1"}, "документы на груз (0 или 1)", {"1"})
    notify = require_bool_choice(
        gaps, card.notify_on_arrival, "уведомление сторон о прибытии", block_true=True
    )
    transport = require_choice(
        gaps, card.transport_sign, {"0", "1", "2"}, "признак контейнера (0, 1 или 2)", {"1", "2"}
    )
    authority = require_choice(
        gaps, card.signer_authority, {"1", "2", "3", "4", "5", "6"},
        "полномочия подписанта (1–6)", {"3", "5"},
    )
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
        require_country_code(gaps, item.country_code, f"код страны происхождения груза «{title}»")
        require_text(gaps, item.origin_country_name, f"страна происхождения груза «{title}»")
        require_choice(gaps, item.dangerous, {"0", "1"}, f"опасный груз «{title}» (0 или 1)", {"1"})
        require_choice(gaps, item.restricted, {"0", "1"}, f"изъятые вещества груза «{title}» (0 или 1)")
        require_choice(
            gaps, item.state_system, {"0", "1", "2"}, f"учет в государственной системе груза «{title}»", {"1"}
        )
        require_choice(gaps, item.has_packaging, {"0", "1"}, f"наличие упаковки груза «{title}»", {"1"})
        hs = require_choice(gaps, item.has_hs_code, {"0", "1"}, f"код ТН ВЭД груза «{title}» (0 или 1)")
        if hs == "1":
            require_text(gaps, item.hs_code, f"код ТН ВЭД груза «{title}»")
    gaps.raise_if_any()
    return _build(card, expeditor_box_id, client_box_id, {
        "kind": kind,
        "country": country,
        "country_name": (card.address_country_name or "").strip(),
        "cargo_docs": cargo_docs,
        "notify": notify,
        "transport": transport,
        "authority": authority,
        "draft_signer": draft_signer,
    })


def _build(card: ShipmentCard, expeditor_box_id: str, client_box_id: str, chosen: dict) -> str:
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
        "ДокГруз": chosen["cargo_docs"],
    })
    cargo_attrs = {
        "ПрУведСторон": chosen["notify"],
        "ДатОтгрС": shown_date(card.loading_date),
        "ДатОтгрПо": shown_date(card.loading_date_to or card.loading_date),
        "ПрзПрвз": chosen["transport"],
    }
    cargo_attrs.update(_delivery_window(card))
    cargo_attrs["ОтмПрием"] = "1"
    load_from = clock(card.loading_time_from)
    load_to = clock(card.loading_time_to)
    if load_from and load_to:
        cargo_attrs["ВрОтгр"] = f"{load_from}-{load_to}+03:00"
    cargo = SubElement(body, "СвГруз", cargo_attrs)
    _party(cargo, card.consignee, "СвГП")
    _party(cargo, card.shipper, "СвГО")
    SubElement(cargo, "СвТС", {"ВидТС": chosen["kind"]})
    for item in card.cargo_items:
        option = SubElement(cargo, "ОпГруз", {
            "НаимГруз": item.name.strip(),
            "КолМестГр": str(item.places),
            "ПрзОпаснГруз": (item.dangerous or "").strip(),
            "ПрзИзъятВещ": (item.restricted or "").strip(),
            "УказОбъем": "1" if item.volume is not None else "0",
            "УчГосСист": (item.state_system or "").strip(),
            "НалУпак": (item.has_packaging or "").strip(),
            "НалКодТовНом": (item.has_hs_code or "").strip(),
        })
        if (item.has_hs_code or "").strip() == "1" and (item.hs_code or "").strip():
            option.set("КодТовНом", item.hs_code.strip())
        volume = quantity(item.volume, 3, 17) if item.volume is not None else ""
        if volume:
            option.set("Объем", volume)
        SubElement(option, "Марк").text = item.marking.strip()
        SubElement(option, "СвСтрПроисх", {
            "КодСтр": item.country_code.strip(),
            "НаимСтран": (item.origin_country_name or "").strip(),
        })
        SubElement(option, "ВесГруз", {
            "ВесНетто": quantity(item.weight_net, 3, 17),
            "ВесБрутто": quantity(item.weight_gross, 3, 17),
        })
        if item is card.cargo_items[0]:
            _declared_value(option, card)
    _point(cargo, "АдрГруз", "АдрПриемГруз", card.loading_address, chosen)
    _point(cargo, "АдрПунктНазн", "АдрВыдГруз", card.unloading_address, chosen)
    _party(body, card.customer, "СвКлнт", chosen)
    _party(body, card.forwarder, "СвЭксп", chosen)
    contract = SubElement(body, "ДогТрЭксп", {
        "РеквНаимДок": card.contract_name.strip(),
        "РеквНомерДок": card.contract_number.strip(),
        "РеквДатаДок": shown_date(card.contract_date),
    })
    _contract_side(contract, card.customer)
    _contract_side(contract, card.forwarder)
    signature = SubElement(document, "ПодпИнфКлнт", {"СпосПодтПолном": chosen["authority"]})
    add_fio(signature, card.customer, empty=bool(chosen.get("draft_signer")))
    return prettify(root, "UTF-8")


def _party(parent, party, tag: str, chosen: dict | None = None) -> None:
    node = SubElement(parent, tag)
    add_identity(node, party, ogrn=True)
    if chosen and (party.address or "").strip():
        address_node = SubElement(node, "Адрес")
        SubElement(address_node, "АдрИнф", {
            "КодСтр": chosen["country"],
            "НаимСтр": chosen["country_name"],
            "АдрТекст": party.address.strip(),
        })
    if (party.phone or "").strip():
        contact = SubElement(node, "Контакт")
        SubElement(contact, "Тлф").text = party.phone.strip()


def _declared_value(option, card: ShipmentCard) -> None:
    money = quantity(card.cargo_value, 2, 19) if card.cargo_value is not None else ""
    if not money:
        return
    code = re.sub(r"\D", "", (card.cargo_items[0].currency_code if card.cargo_items else "") or "")
    if len(code) != 3:
        code = "643"
    names = {"643": "Российский рубль"}
    SubElement(option, "ОбъявлСтГруз", {
        "КодОКВ": code,
        "НаимОКВ": names.get(code, "Валюта"),
        "СтГр": money,
    })


def _point(parent, outer: str, inner: str, address: str, chosen: dict) -> None:
    holder = SubElement(parent, outer)
    point = SubElement(holder, inner)
    address_node = SubElement(point, "Адрес")
    SubElement(address_node, "АдрИнф", {
        "КодСтр": chosen["country"],
        "НаимСтр": chosen["country_name"],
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
