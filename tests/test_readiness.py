"""ПЭ readiness against the published order, and the official schemas we do have."""

from datetime import date

import pytest
from fastapi.testclient import TestClient

from epd_service.adapters.epd_sheet import ensure_document_ready
from epd_service.adapters.excel import ExcelTemplateError
from epd_service.api.main import app
from epd_service.generators.ezz import generate_ezz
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


def test_netto_is_not_copied_from_brutto():
    xml = generate_pe1(_card())
    assert 'ВесБрутто="480"' in xml
    assert "ВесНетто" not in xml


def test_unload_window_is_written():
    xml = generate_pe1(_card(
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
    assert "contract.number" in text
    assert "contract.date" in text
    assert "client.signatory_fio" in text
    assert "cargo.weight_net_kg" in text

    filled = _card(
        customer=_party(signer="Иванов Иван Иванович"),
        contract_number="ТЕО-ОБРАЗЕЦ",
        contract_date=date(2026, 1, 15),
        cargo_items=[CargoItem(name="Образец груза", weight_gross=480, weight_net=400)],
        source_keys={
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
    assert rows["unload.address"]["source"] == "взят из заявки"
    assert prepared["checks"]["pe1"]["ready"] is False


def test_official_schemas_are_only_the_fns_files():
    pe1 = official_status("pe1")
    assert pe1["available"] is False
    assert pe1["filename"] == "ON_POREXPKLT_1_958_05_05_01_01.xsd"
    etrn = official_status("etrn")
    assert etrn["available"] is False
    assert etrn["filename"] == "ON_TRNACLGROT_1_973_01_05_01_01.xsd"

    ezz = official_status("ezz")
    assert ezz["available"] is True
    assert ezz["filename"] == "ON_ZAKZVGO_1_969_01_05_01_01.xsd"
    result = validate_xml("ezz", generate_ezz(_card()), "windows-1251")
    assert result["ok"] is False
    assert result["errors"]

    missed = validate_xml("pe1", generate_pe1(_card()))
    assert missed["available"] is False
    assert missed["errors"] == []


def test_intake_page_has_one_check_panel():
    with TestClient(app) as client:
        page = client.get("/intake")
    assert page.status_code == 200
    assert "Что проверить для" in page.text
    assert "Карточка собрана" not in page.text
    assert 'id="missing"' not in page.text
    assert "Для " + "ПЭ не хватает" not in page.text
