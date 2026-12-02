import uuid
from datetime import datetime
from xml.etree.ElementTree import Element, SubElement, tostring
from xml.dom import minidom

from ..models.shipment import ShipmentCard, Party


def prettify(elem):
    rough = tostring(elem, encoding="unicode")
    reparsed = minidom.parseString(rough)
    return reparsed.toprettyxml(indent="  ", encoding="UTF-8").decode("UTF-8")


def _party_to_xml(parent, party: Party, tag: str):
    if party is None or not party.name:
        party = Party(name="Не указано")
    wrapper = SubElement(parent, tag)
    idsv = SubElement(wrapper, "ИдСв")

    if party.is_individual:
        attrs = {"ИННФЛ": party.inn or "000000000000"}
        if party.ogrn:
            attrs["ОГРНИП"] = party.ogrn
        svip = SubElement(idsv, "СвИП", attrs)
        if party.last_name and party.first_name:
            SubElement(svip, "ФИО", {
                "Фамилия": party.last_name,
                "Имя": party.first_name,
                "Отчество": party.middle_name or ""
            })
    else:
        SubElement(idsv, "СвЮЛУч", {
            "НаимОрг": party.name,
            "ИННЮЛ": party.inn or "0000000000",
            "КПП": party.kpp or "000000000"
        })


def generate_pe1(card: ShipmentCard, expeditor_box_id: str = "2BM-PLACEHOLDER-EXPEDITOR", client_box_id: str = "2BM-PLACEHOLDER-CLIENT") -> str:
    doc_date = card.date or datetime.now().date()
    number = card.number or "Без номера"
    file_id = (
        f"ON_POREXPKLT_{expeditor_box_id}_{client_box_id}_0_"
        f"{doc_date.strftime('%Y%m%d')}_{uuid.uuid4()}"
    )
    root = Element("Файл", {
        "ИдФайл": file_id,
        "ВерсПрог": "EPD-Service 0.1",
        "ВерсФорм": "5.01"
    })

    doc = SubElement(root, "Документ", {
        "КНД": "1110486",
        "НаимДок": "электронное поручение экспедитору, информация клиента",
        "ДатИнфКлнт": doc_date.strftime("%d.%m.%Y"),
        "ВрИнфКлнт": datetime.now().strftime("%H:%M:%S")
    })

    sod = SubElement(doc, "СодИнфКлнт", {
        "СодОпер": "представление электронного поручения экспедитору",
        "НомДок": number,
        "ДатаДок": doc_date.strftime("%d.%m.%Y"),
        "ДокГруз": "0"
    })

    svgruz = SubElement(sod, "СвГруз", {
        "ПрУведСторон": "0",
        "ДатОтгрС": (card.loading_date or doc_date).strftime("%d.%m.%Y"),
        "ДатОтгрПо": (card.loading_date or doc_date).strftime("%d.%m.%Y"),
        "ПрзПрвз": "0"
    })

    _party_to_xml(svgruz, card.consignee, "СвГП")
    _party_to_xml(svgruz, card.shipper, "СвГО")
    SubElement(svgruz, "СвТС", {"ВидТС": card.vehicle_type})

    for item in card.cargo_items:
        op = SubElement(svgruz, "ОпГруз", {
            "НаимГруз": item.name or "Груз",
            "КолМестГр": str(item.places or 1),
            "ПрзОпаснГруз": "0",
            "ПрзИзъятВещ": "0",
            "УказОбъем": "1" if item.volume else "0",
            "УчГосСист": "0",
            "НалУпак": "0",
            "НалКодТовНом": "0"
        })
        if item.volume:
            op.set("Объем", str(item.volume))
        SubElement(op, "Марк").text = "Отсутствует"
        SubElement(op, "СвСтрПроисх", {"КодСтр": item.country_code, "НаимСтран": "Россия"})
        weight = item.weight_gross or item.weight_net or 0
        SubElement(op, "ВесГруз", {
            "ВесНетто": str(item.weight_net or weight),
            "ВесБрутто": str(item.weight_gross or weight)
        })

    adr_gruz = SubElement(svgruz, "АдрГруз")
    adr_priem = SubElement(adr_gruz, "АдрПриемГруз")
    adr = SubElement(adr_priem, "Адрес")
    SubElement(adr, "АдрИнф", {
        "КодСтр": "643",
        "НаимСтр": "Россия",
        "АдрТекст": card.loading_address or ""
    })

    adr_nazn = SubElement(svgruz, "АдрПунктНазн")
    adr_vyd = SubElement(adr_nazn, "АдрВыдГруз")
    adr2 = SubElement(adr_vyd, "Адрес")
    SubElement(adr2, "АдрИнф", {
        "КодСтр": "643",
        "НаимСтр": "Россия",
        "АдрТекст": card.unloading_address or ""
    })

    _party_to_xml(sod, card.customer, "СвКлнт")
    _party_to_xml(sod, card.forwarder, "СвЭксп")

    if card.contract_number:
        dog = SubElement(sod, "ДогТрЭксп", {
            "РеквНаимДок": "Договор транспортной экспедиции",
            "РеквНомерДок": card.contract_number,
            "РеквДатаДок": (card.contract_date or doc_date).strftime("%d.%m.%Y")
        })
        rek1 = SubElement(dog, "РеквИдРекСост")
        if card.customer.is_individual:
            SubElement(rek1, "ИННФЛ").text = card.customer.inn or ""
        else:
            SubElement(rek1, "ИННЮЛ").text = card.customer.inn or ""
        rek2 = SubElement(dog, "РеквИдРекСост")
        if card.forwarder.is_individual:
            SubElement(rek2, "ИННФЛ").text = card.forwarder.inn or ""
        else:
            SubElement(rek2, "ИННЮЛ").text = card.forwarder.inn or ""

    podp = SubElement(doc, "ПодпИнфКлнт", {"СпосПодтПолном": "1"})
    if card.customer.last_name and card.customer.first_name:
        SubElement(podp, "ФИО", {
            "Фамилия": card.customer.last_name,
            "Имя": card.customer.first_name,
            "Отчество": card.customer.middle_name or ""
        })

    return prettify(root)
