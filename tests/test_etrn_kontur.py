"""ЭТрН for Контур: СвЗак, phones, observer, and the carrier slot in ИдФайл."""

import pytest

from epd_service.adapters.epd_sheet import card_from_mapping, document_check_keys
from epd_service.generators.etrn import generate_etrn
from epd_service.generators.fns_xml import DocumentIncomplete, phone
from epd_service.intake.assemble import prepare
from epd_service.intake.order_parser import parse_order_text
from epd_service.xsd_check import validate_xml
from tests.test_xsd_documents import _card, _party

CARRIER_EDO = "2BM-7700000001-770001001-202001010000000000001"
CONSIGNEE_EDO = "2BM-7700000002-770001001-202001010000000000002"
FORWARDER_EDO = "2BM-7700000003-770001001-202001010000000000003"
CUSTOMER_EDO = "2BM-9696000254-969602001-202001010000000000004"


def _forwarder_card(**overrides):
    customer = _party("ООО «ПРИМЕР-заказчик»", "9696000254", "969602001")
    customer.edo_id = CUSTOMER_EDO
    customer.phone = "8 (900) 000-00-01"
    carrier = _party("ООО «ПРИМЕР-перевозчик»", "9696000409", "969604001")
    carrier.edo_id = CARRIER_EDO
    consignee = _party("ООО «ПРИМЕР-получатель»", "9696000328", "969603001")
    consignee.edo_id = CONSIGNEE_EDO
    forwarder = _party("ООО «ПРИМЕР-экспедитор»", "9696000180", "969601001")
    forwarder.edo_id = FORWARDER_EDO
    shipper = _party("ООО «ПРИМЕР-склад»", "9696000575", "969605001")
    data = {
        "go_is_forwarder": True,
        "customer": customer,
        "carrier": carrier,
        "consignee": consignee,
        "forwarder": forwarder,
        "shipper": shipper,
        "loader_same_as_go": "2",
        "owner_same_as_go": "2",
        "driver_phone": "89000000003",
    }
    data.update(overrides)
    return _card(**data)


def _file_id(xml: str) -> str:
    return xml.split('ИдФайл="', 1)[1].split('"', 1)[0]


def test_russian_phones_become_plus7_without_separators():
    assert phone("+7-000-000-00-01", 255) == "+70000000001"
    assert phone("8 (900) 000-00-01", 255) == "+79000000001"
    assert phone("9000000001", 20) == "+79000000001"
    assert phone("+79000000001", 20) == "+79000000001"
    assert phone("12-34", 20) == "12-34"
    assert phone("+49 30 123456", 255) == "+49 30 123456"


def test_forwarder_as_shipper_writes_svzak_observer_and_w1():
    card = _forwarder_card()
    xml = generate_etrn(card)
    result = validate_xml("etrn", xml, "windows-1251")
    assert result["ok"] is True, result["errors"]
    assert 'ГОЭксп="1"' in xml
    assert "<СвЗак>" in xml
    svzak = xml.split("<СвЗак>", 1)[1].split("</СвЗак>", 1)[0]
    assert "+79000000001" in svzak
    assert "+7-000" not in xml
    assert "8 (900)" not in xml
    assert f"<ИдПолИной>{CUSTOMER_EDO}</ИдПолИной>" in xml
    file_id = _file_id(xml)
    assert file_id.startswith(
        f"ON_TRNACLGROT_{CARRIER_EDO}_{CONSIGNEE_EDO}_{FORWARDER_EDO}_1_"
    )
    assert xml.index("<ИдПолИной>") < xml.index("<Документ")
    driver = xml.split("<СвВодит>", 1)[1].split("</СвВодит>", 1)[0]
    assert "+79000000003" in driver


def test_missing_customer_phone_blocks_svzak_download():
    card = _forwarder_card()
    card.customer.phone = ""
    with pytest.raises(DocumentIncomplete) as caught:
        generate_etrn(card)
    assert "телефон заказчика" in str(caught.value)


def test_missing_customer_contract_blocks_svzak_download():
    card = _forwarder_card(contract_number=None, contract_date=None)
    with pytest.raises(DocumentIncomplete) as caught:
        generate_etrn(card)
    text = str(caught.value)
    assert "номер договора для блока СвЗак" in text
    assert "дата договора для блока СвЗак" in text


def test_missing_customer_edo_warns_and_keeps_w0():
    card = _forwarder_card()
    card.customer.edo_id = ""
    xml = generate_etrn(card)
    assert "<СвЗак>" in xml
    assert "<ИдПолИной>" not in xml
    assert f"_{FORWARDER_EDO}_0_" in _file_id(xml)
    assert any("идентификатора ЭДО заказчика" in warning for warning in card.warnings)
    assert validate_xml("etrn", xml, "windows-1251")["ok"] is True


def test_short_customer_edo_is_not_written():
    card = _forwarder_card()
    card.customer.edo_id = "2BM"
    xml = generate_etrn(card)
    assert "<ИдПолИной>" not in xml
    assert any("не подходит для ИдПолИной" in warning for warning in card.warnings)


def test_carrier_edo_from_the_card_fills_slot_a():
    card = _forwarder_card()
    xml = generate_etrn(card)
    assert _file_id(xml).startswith(f"ON_TRNACLGROT_{CARRIER_EDO}_")
    passed = generate_etrn(card, CARRIER_EDO, CONSIGNEE_EDO, FORWARDER_EDO)
    assert _file_id(passed).startswith(f"ON_TRNACLGROT_{CARRIER_EDO}_")


def test_missing_carrier_edo_leaves_an_empty_slot_a():
    card = _forwarder_card()
    card.carrier.edo_id = ""
    xml = generate_etrn(card)
    file_id = _file_id(xml)
    assert file_id.startswith(f"ON_TRNACLGROT__{CONSIGNEE_EDO}_{FORWARDER_EDO}_")
    assert validate_xml("etrn", xml, "windows-1251")["ok"] is True


def test_shipper_is_not_forwarder_omits_svzak_and_observer():
    card = _card(go_is_forwarder=False)
    xml = generate_etrn(card, CARRIER_EDO, CONSIGNEE_EDO, FORWARDER_EDO)
    assert 'ГОЭксп="0"' in xml
    assert "<СвЗак>" not in xml
    assert "<ИдПолИной>" not in xml
    assert _file_id(xml).startswith(
        f"ON_TRNACLGROT_{CARRIER_EDO}_{CONSIGNEE_EDO}_{FORWARDER_EDO}_0_"
    )
    assert validate_xml("etrn", xml, "windows-1251")["ok"] is True


def test_client_phone_is_required_when_forwarder_is_the_shipper():
    required = document_check_keys("etrn", {"roles.go_is_forwarder": "1"})
    assert "client.phone" in required
    skipped = document_check_keys("etrn", {"roles.go_is_forwarder": "0"})
    assert "client.phone" not in skipped


def test_customer_phone_and_edo_survive_parse_directory_and_card_edit():
    parsed = parse_order_text(
        "Заказчик: ООО «ПРИМЕР-заказчик», ИНН 9696000254, КПП 969602001, "
        "Адрес: г. Примерск, ул. Учебная, д. 1, тел. +7-000-000-00-11, "
        f"ЭДО {CUSTOMER_EDO}\n"
        "Грузополучатель: ООО «ПРИМЕР-получатель», ИНН 9696000328, КПП 969603001\n"
        "Адрес погрузки: г. Примерск, ул. Образцовая, д. 8\n"
        "Адрес разгрузки: г. Образцов, ул. Учебная, д. 2\n"
        "Груз: оборудование\n"
    )
    assert parsed["parties"]["client"]["phone"]
    directory = {
        "counterparties": [{
            "name": "ООО «ПРИМЕР-заказчик»",
            "inn": "9696000254",
            "kpp": "969602001",
            "edo_id": "2BM-9696000254-969602001-202001010000000000099",
        }],
        "drivers": [],
    }
    prepared = prepare(
        {
            "parties": {
                "client": parsed["parties"]["client"],
                "carrier": {
                    "name": "ООО «ПРИМЕР-перевозчик»",
                    "inn": "9696000409",
                    "edo_id": "2BM-9696000409-969604001-202001010000000000001",
                },
            },
            "shipment": {},
        },
        directory,
        use_profile=False,
    )
    assert prepared["parties"]["client"]["phone"] == parsed["parties"]["client"]["phone"]
    assert prepared["parties"]["client"]["edo_id"] == CUSTOMER_EDO
    values = dict(prepared["projected"])
    values.update({
        "client.phone": "+7 900 000-00-11",
        "client.edo_id": CUSTOMER_EDO,
        "carrier.edo_id": "2BM-9696000409-969604001-202001010000000000001",
        "roles.go_is_forwarder": "1",
    })
    card = card_from_mapping(values)
    assert card.customer.phone == "+7 900 000-00-11"
    assert card.customer.edo_id == CUSTOMER_EDO
    assert card.carrier is not None
    assert card.carrier.edo_id == "2BM-9696000409-969604001-202001010000000000001"
