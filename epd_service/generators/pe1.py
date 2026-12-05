import uuid
from datetime import datetime
from xml.etree.ElementTree import Element, SubElement, tostring
from xml.dom import minidom

from ..company import box_id
from ..models.shipment import ShipmentCard, Party


def _dmy(value) -> str:
    return value.strftime("%d.%m.%Y") if value else ""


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


def generate_pe1(card: ShipmentCard, expeditor_box_id: str = "", client_box_id: str = "") -> str:
    shown = _dmy(card.date)
    stamp = card.date.strftime("%Y%m%d") if card.date else "00000000"
    number = card.number or "Без номера"
    file_id = (
        f"ON_POREXPKLT_{box_id(expeditor_box_id)}_{box_id(client_box_id)}_0_"
        f"{stamp}_{uuid.uuid4()}"
    )
    root = Element("Файл", {
        "ИдФайл": file_id,
        "ВерсПрог": "EPD-Service 0.1",
        "ВерсФорм": "5.01"
    })

    doc = SubElement(root, "Документ", {
        "КНД": "1110486",
        "НаимДок": "электронное поручение экспедитору, информация клиента",
        "ДатИнфКлнт": shown,
        "ВрИнфКлнт": datetime.now().strftime("%H:%M:%S")
    })

    sod = SubElement(doc, "СодИнфКлнт", {
        "СодОпер": "представление электронного поручения экспедитору",
        "НомДок": number,
        "ДатаДок": shown,
        "ДокГруз": "0"
    })

    cargo_attrs = {
        "ПрУведСторон": "0",
        "ПрзПрвз": "0",
    }
    if card.loading_date:
        loading = card.loading_date.strftime("%d.%m.%Y")
        cargo_attrs["ДатОтгрС"] = loading
        cargo_attrs["ДатОтгрПо"] = loading
    cargo_attrs.update(_delivery_window(card))
    svgruz = SubElement(sod, "СвГруз", cargo_attrs)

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
        weights = {}
        if item.weight_net is not None:
            weights["ВесНетто"] = _amount(item.weight_net)
        if item.weight_gross is not None:
            weights["ВесБрутто"] = _amount(item.weight_gross)
        if weights:
            SubElement(op, "ВесГруз", weights)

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

    if card.contract_number and card.contract_date:
        dog = SubElement(sod, "ДогТрЭксп", {
            "РеквНаимДок": "Договор транспортной экспедиции",
            "РеквНомерДок": card.contract_number,
            "РеквДатаДок": card.contract_date.strftime("%d.%m.%Y")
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
    fio = _signer_fio(card.customer)
    if fio:
        last_name, first_name, middle_name = fio
        attrs = {"Фамилия": last_name, "Имя": first_name}
        if middle_name:
            attrs["Отчество"] = middle_name
        SubElement(podp, "ФИО", attrs)

    return prettify(root)


def _amount(value) -> str:
    number = float(value)
    if number.is_integer():
        return str(int(number))
    return f"{number:.3f}".rstrip("0").rstrip(".")


def _signer_fio(party: Party):
    if party is None:
        return None
    if party.last_name and party.first_name:
        return party.last_name, party.first_name, party.middle_name or ""
    parts = [part for part in (party.signer or "").split() if part]
    if len(parts) < 2:
        return None
    return parts[0], parts[1], " ".join(parts[2:])


def _delivery_window(card: ShipmentCard) -> dict:
    """Optional delivery attributes from the order.

    ``ВрДостГр`` is ``ЧЧ:ММ-ЧЧ:ММ±ЧЧ:ММ``. ``+03:00`` is the Moscow offset
    this generator writes; the order does not carry a timezone.
    """
    attrs = {}
    if card.unloading_date:
        text = card.unloading_date.strftime("%d.%m.%Y")
        attrs["ДатДостГрС"] = text
        attrs["ДатДостГрПо"] = text
    start = _clock(card.unloading_time_from)
    end = _clock(card.unloading_time_to)
    if start and end:
        attrs["ВрДостГр"] = f"{start}-{end}+03:00"
    return attrs


def _clock(value) -> str:
    text = (value or "").strip()
    if not text:
        return ""
    parts = text.replace(".", ":").split(":")
    if len(parts) == 1:
        parts.append("00")
    try:
        hours = int(parts[0])
        minutes = int(parts[1])
    except ValueError:
        return ""
    return f"{hours:02d}:{minutes:02d}"
