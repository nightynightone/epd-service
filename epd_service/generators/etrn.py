"""Генератор ЭТрН (ON_TRNACLGROT) — черновик на основе эталона Shaul."""
import uuid
from datetime import datetime
from xml.etree.ElementTree import Element, SubElement, tostring
from xml.dom import minidom
from ..models.shipment import ShipmentCard


def _prettify(elem):
    rough = tostring(elem, encoding="unicode")
    reparsed = minidom.parseString(rough)
    return reparsed.toprettyxml(indent="  ", encoding="windows-1251").decode("windows-1251")


def generate_etrn(card: ShipmentCard, carrier_box_id: str = "2BM-PLACEHOLDER-PEREVOZCHIK", consignee_box_id: str = "2BM-PLACEHOLDER-GP") -> str:
    """Генерирует XML ЭТрН (Титул 1) из карточки. Структура по эталону Shaul."""
    doc_date = card.date or datetime.now().date()
    number = card.number or "Без номера"
    forwarder_name = "ООО «Образец-экспедитор»"
    if card.forwarder is not None and card.forwarder.name:
        forwarder_name = card.forwarder.name
    file_id = (
        f"ON_TRNACLGROT_{carrier_box_id}_{consignee_box_id}_"
        f"2BM-0000000018-000000001-201801010101010101001_0_"
        f"{datetime.now().strftime('%Y%m%d')}_{uuid.uuid4()}"
    )
    root = Element("Файл", {
        "ИдФайл": file_id,
        "ВерсПрог": "EPD-Service 0.1",
        "ВерсФорм": "5.01"
    })
    doc = SubElement(root, "Документ", {
        "КНД": "1110339",
        "ПоФактХЖ": "Транспортная накладная, информация грузоотправителя",
        "ДатИнфГО": datetime.now().strftime("%d.%m.%Y"),
        "ВрИнфГО": datetime.now().strftime("%H:%M:%S"),
        "НаимЭкСубСост": forwarder_name
    })
    sod = SubElement(doc, "СодИнфГО", {
        "СодОпер": "Лицом, осуществляющим погрузку груза, при указанных обстоятельствах передан водителю груз с указанными характеристиками",
        "НомерТрН": number,
        "ДатаТрН": doc_date.strftime("%d.%m.%Y")
    })
    SubElement(sod, "СвГО", {"ГОЭксп": "1"})
    SubElement(sod, "СвПер")
    SubElement(doc, "Подписант", {"СтатПодп": "1", "Должн": "PLACEHOLDER-DOLZHN"})
    return _prettify(root)
