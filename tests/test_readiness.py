"""ПЭ readiness against the published order, and the official schemas we do have."""

from datetime import date

import pytest
from fastapi.testclient import TestClient

from epd_service.adapters.epd_sheet import document_check_keys, ensure_document_ready
from epd_service.adapters.excel import ExcelTemplateError
from epd_service.api.main import app
from epd_service.generators.ezz import generate_ezz
from epd_service.generators.fns_xml import DocumentIncomplete
from epd_service.generators.pe1 import generate_pe1
from epd_service.intake.assemble import prepare
from epd_service.intake.common import classify_party, needs_ip_confirm, party_from_blob
from epd_service.models.shipment import CargoItem, Party, ShipmentCard
from epd_service.xsd_check import official_status, validate_xml

# Twelve zeros. Not a taxpayer id; it only has the length the old rule treated as ИП.
FAKE_INN = "000000000000"


def _party(**kwargs) -> Party:
    data = {"name": "ООО «Образец»"}
    data.update(kwargs)
    return Party(**data)


def _card(**kwargs) -> ShipmentCard:
    party = _party()
    data = {
        "number": "ОБРАЗЕЦ-1",
        "date": date(2026, 12, 1),
        "customer": party,
        "forwarder": party,
        "shipper": party,
        "consignee": party,
        "loading_address": "г. Примерск, ул. Образцовая, д. 1",
        "unloading_address": "г. Образцов, ул. Учебная, д. 2",
        "cargo_items": [CargoItem(name="Образец груза", weight_gross=480)],
        "schema_version": "EPD-SHEET v1",
        "source_keys": {},
    }
    data.update(kwargs)
    return ShipmentCard(**data)


def _ready_card(**kwargs) -> ShipmentCard:
    """A fictional card whose ПЭ has every element the official schema requires."""
    company = {
        "inn": "9696000180",
        "kpp": "969601001",
        "signer": "Образцов Артём Учебнович",
    }
    data = {
        "customer": _party(signer="Образцов Пётр Учебнович", inn="9696000254", kpp="969602001"),
        "forwarder": _party(**company),
        "shipper": _party(inn="9696000575", kpp="969605001", signer="Образцов Артём Учебнович"),
        "consignee": _party(inn="9696000328", kpp="969603001"),
        "loading_date": date(2026, 12, 1),
        "contract_number": "ТЕО-ОБРАЗЕЦ",
        "contract_name": "Договор транспортной экспедиции",
        "contract_date": date(2026, 1, 15),
        "vehicle_type": "1",
        "vehicle_kind": "1",
        "address_country_code": "643",
        "address_country_name": "Россия",
        "cargo_docs": "0",
        "transport_sign": "0",
        "signer_authority": "1",
        "notify_on_arrival": False,
        "cargo_items": [CargoItem(
            name="Образец груза",
            places=1,
            weight_gross=480,
            weight_net=400,
            marking="Отсутствует",
            country_code="643",
            origin_country_name="Россия",
            dangerous="0",
            restricted="0",
            state_system="0",
            has_packaging="0",
            has_hs_code="0",
        )],
    }
    data.update(kwargs)
    return _card(**data)


def test_netto_is_gross_minus_ten_kilograms():
    xml = generate_pe1(_ready_card(cargo_items=[CargoItem(
        name="Образец груза",
        places=1,
        weight_gross=480,
        marking="Отсутствует",
        country_code="643",
        origin_country_name="Россия",
        dangerous="0",
        restricted="0",
        state_system="0",
        has_packaging="0",
        has_hs_code="0",
    )]))
    assert 'ВесНетто="470"' in xml
    assert 'ВесНетто="480"' not in xml


def test_unload_window_is_written():
    xml = generate_pe1(_ready_card(
        unloading_date=date(2026, 12, 2),
        unloading_time_from="10:00",
        unloading_time_to="16:00",
    ))
    assert 'ДатДостГрС="02.12.2026"' in xml
    assert 'ДатДостГрПо="02.12.2026"' in xml
    assert 'ВрДостГр="10:00-16:00+03:00"' in xml


def test_contract_and_signer_are_required_and_emitted_when_present():
    bare = _card()
    with pytest.raises(ExcelTemplateError) as exc:
        ensure_document_ready(bare, "pe1")
    text = str(exc.value)
    assert "Заказчик → Номер договора ТЭО" in text
    assert "Заказчик → Дата договора ТЭО" in text
    assert "Заказчик → Подписант" not in text
    assert "Груз → Масса нетто, кг" not in text
    assert "contract.number" not in text

    filled = _ready_card(
        customer=_party(
            inn="9696000254",
            kpp="969602001",
            signer="Иванов Иван Иванович",
        ),
        contract_number="ТЕО-ОБРАЗЕЦ",
        contract_date=date(2026, 1, 15),
        cargo_items=[CargoItem(
            name="Образец груза",
            places=1,
            weight_gross=480,
            weight_net=400,
            marking="Отсутствует",
            country_code="643",
            origin_country_name="Россия",
            dangerous="0",
            restricted="0",
            state_system="0",
            has_packaging="0",
            has_hs_code="0",
        )],
        source_keys={
            **{key: "заполнено" for key in document_check_keys("pe1")},
            "doc.number": "ОБРАЗЕЦ-1",
            "doc.date": "01.12.2026",
            "client.name": "ООО «Образец»",
            "client.inn": "пример",
            "client.signatory_fio": "Иванов Иван Иванович",
            "forwarder.name": "ООО «Образец»",
            "forwarder.inn": "пример",
            "shipper.name": "ООО «Образец»",
            "shipper.inn": "пример",
            "consignee.name": "ООО «Образец»",
            "consignee.inn": "пример",
            "load.address": "г. Примерск",
            "unload.address": "г. Образцов",
            "cargo.name": "Образец груза",
            "cargo.weight_net_kg": "400",
            "contract.number": "ТЕО-ОБРАЗЕЦ",
            "contract.date": "15.01.2026",
        },
    )
    ensure_document_ready(filled, "pe1")
    xml = generate_pe1(filled)
    assert "ДогТрЭксп" in xml
    assert "ТЕО-ОБРАЗЕЦ" in xml
    assert 'РеквДатаДок="15.01.2026"' in xml
    assert 'Фамилия="Иванов"' in xml
    assert 'Имя="Иван"' in xml
    assert 'ВесНетто="400"' in xml
    assert 'ВесБрутто="480"' in xml


def test_twelve_digits_do_not_make_an_ip():
    parsed = party_from_blob(f"Петров Пётр Петрович, ИНН {FAKE_INN}")
    assert parsed["type"] == ""
    assert needs_ip_confirm(parsed["name"], parsed["inn"], parsed["type"])
    assert classify_party("ИП Петров Пётр", FAKE_INN) == "ИП"
    assert classify_party("ООО «Образец»", FAKE_INN) == "ЮЛ"

    prepared = prepare({
        "parties": {"client": parsed},
        "shipment": {"cargo.name": "Образец груза", "unload.address": "г. Образцов, ул. Учебная, д. 2"},
        "driver": {},
    })
    rows = {row["key"]: row for row in prepared["checks"]["pe1"]["rows"]}
    assert rows["client.type"]["state"] == "confirm"
    assert rows["client.type"]["source"] == "подтвердите ИП"
    assert rows["cargo.weight_net_kg"]["source"] == "не найдено в заявке"
    assert rows["unload.address"]["source"] == "заявка"
    assert prepared["checks"]["pe1"]["ready"] is False


def test_official_schemas_are_only_the_fns_files():
    pe1 = official_status("pe1")
    assert pe1["available"] is True
    assert pe1["filename"] == "ON_POREXPKLT_1_958_05_05_01_01.xsd"
    etrn = official_status("etrn")
    assert etrn["available"] is True
    assert etrn["filename"] == "ON_TRNACLGROT_1_973_01_05_01_02.xsd"

    ezz = official_status("ezz")
    assert ezz["available"] is True
    assert ezz["filename"] == "ON_ZAKZVGO_1_969_01_05_01_01.xsd"
    with pytest.raises(DocumentIncomplete):
        generate_ezz(_card())
    passed = validate_xml("pe1", generate_pe1(_ready_card()))
    assert passed["available"] is True
    assert passed["ok"] is True


def test_intake_page_has_one_check_panel():
    with TestClient(app) as client:
        page = client.get("/intake")
    assert page.status_code == 200
    assert "Что проверить для" in page.text
    assert "Карточка собрана" not in page.text
    assert 'id="missing"' not in page.text
    assert "Для " + "ПЭ не хватает" not in page.text
