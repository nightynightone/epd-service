"""Генератор ЭЗЗ (ON_ZAKZVGO) — черновик на основе эталона Shaul."""
import uuid
from datetime import datetime
from xml.etree.ElementTree import Element, SubElement, tostring
from xml.dom import minidom
from ..company import box_id
from ..models.shipment import ShipmentCard


def _prettify(elem):
    rough = tostring(elem, encoding="unicode")
    reparsed = minidom.parseString(rough)
    return reparsed.toprettyxml(indent="  ", encoding="windows-1251").decode("windows-1251")


def generate_ezz(card: ShipmentCard, carrier_box_id: str = "", forwarder_box_id: str = "") -> str:
    """Генерирует XML ЭЗЗ (Титул 1) из карточки. Структура по эталону Shaul."""
    shown = card.date.strftime("%d.%m.%Y") if card.date else ""
    stamp = card.date.strftime("%Y%m%d") if card.date else "00000000"
    number = card.number or "Без номера"
    forwarder_name = card.forwarder.name if card.forwarder is not None and card.forwarder.name else ""
    file_id = (
        f"ON_ZAKZVGO_{box_id(carrier_box_id)}_"
        f"{box_id(forwarder_box_id)}_0_"
        f"{stamp}_{uuid.uuid4()}"
    )
    root = Element("Файл", {
        "ИдФайл": file_id,
        "ВерсПрог": "EPD-Service 0.1",
        "ВерсФорм": "5.01"
    })
    doc = SubElement(root, "Документ", {
        "КНД": "1110361",
        "Функция": "Заказ",
        "ДатИнфГО": shown,
        "ВрИнфГО": datetime.now().strftime("%H:%M:%S"),
        "НаимЭкСубСост": forwarder_name
    })
    sod = SubElement(doc, "СодИнфГО", {
        "СодОпер": "Предоставление заказа и заявки на перевозку груза автомобильным транспортом",
        "НомЗак": number,
        "ДатаЗак": shown,
        "УкНормПрвз": "Отсутствуют",
        "ПрвзПищПрод": "Отсутствуют"
    })
    SubElement(sod, "СвГО")
    SubElement(sod, "СвПрв")
    SubElement(doc, "ПодпИнфГО", {"Должн": "PLACEHOLDER-DOLZHN", "СпосПодтПолном": "1", "ТипПодпис": "1"})
    return _prettify(root)
