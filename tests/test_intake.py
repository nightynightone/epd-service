"""Intake: client order, carrier card, driver, directory and УФЗ round-trip."""

from __future__ import annotations

import io
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook
from pypdf import PdfWriter

from epd_service.adapters.excel import excel_to_card
from epd_service.api.main import app, shipments
from epd_service.generators.pe1 import generate_pe1
from epd_service.intake.assemble import prepare, render_xlsm
from epd_service.intake.carrier_parser import choose_entity, parse_carrier_file
from epd_service.intake.common import SCAN_WARNING
from epd_service.intake.directory import load_directory
from epd_service.intake.driver_parser import parse_driver_file, parse_driver_text
from epd_service.intake.order_parser import parse_order_file, parse_order_text

FIXTURES = Path(__file__).resolve().parent / "fixtures"
ORDER_XLS = FIXTURES / "sample_client_order_1000001.xls"
CARRIER_PDF = FIXTURES / "carrier_kardashova_pelikan.pdf"
TEMPLATE = Path(__file__).resolve().parents[1] / "epd_service" / "templates" / "UFZ_2027_universal_v2.xlsm"
EDO = "2BM-000000000184-000000000000000000000000001"
DRIVER_TEXT = """
Водитель: Образцов Андрей Учебнович
Телефон: 8-000-000-00-11
Дата рождения: 12.04.1988
Паспорт: серия 0002 номер 000002, выдан УМВД России по Ивановской области 14.03.2022, код подразделения 370-002
Водительское удостоверение: 37 01 123456, выдано 20.05.2015
Марка ТС: Peugeot Boxer
Собственник: Образцов Андрей Учебнович
Госномер: A000AA77
СТС: 37УН 654321
"""


@pytest.fixture()
def client(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    shipments.clear()
    with TestClient(app) as test_client:
        yield test_client
    shipments.clear()


def test_client_order_xls_1000001():
    parsed = parse_order_file(str(ORDER_XLS))
    client = parsed["parties"]["client"]
    shipper = parsed["parties"]["shipper"]
    consignee = parsed["parties"]["consignee"]
    forwarder = parsed["parties"]["forwarder"]
    shipment = parsed["shipment"]

    assert parsed["order_date"] == "2026-11-17"
    assert "Образец-заказчик" in client["name"]
    assert client["inn"] == "0000000025"
    assert client["kpp"] == "000000002"
    assert "199106" in client["address"]
    assert shipper["inn"] == "0000000025"
    assert "Иван" in shipper["contact_person"] and "Николай" in shipper["contact_person"]
    assert shipper["phone"]
    assert "Образец-получатель" in consignee["name"]
    assert consignee["inn"] == "0000000032"
    assert consignee["ogrn"] == "0000000000003"
    assert "менделеева" in consignee["address"].casefold()
    assert forwarder["inn"] == "0000000018"
    assert "00000000000000000099" not in str(forwarder)
    assert "ОБРАЗЕЦ" not in str(forwarder).upper()
    assert shipment["doc.city"] == "г. Образцов"
    assert "Образцов" in shipment["doc.route"]
    assert "Переславль" in shipment["doc.route"]
    assert "Образцовая" in shipment["load.address"]
    assert shipment["load.date_from"] == "2026-11-18"
    assert shipment["load.time_from"] == "11:00"
    assert shipment["load.time_to"] == "17:00"
    assert "Учебная" in shipment["unload.address"]
    assert shipment["unload.date_from"] == "2026-11-20"
    assert shipment["unload.time_from"] == "08:00"
    assert shipment["cargo.name"] == "оборудование"
    assert shipment["cargo.places"] == 2
    assert shipment["cargo.weight_gross_kg"] == 280
    assert shipment["cargo.volume_m3"] == 3
    assert "120*80*150" in shipment["cargo.dimensions"]
    assert shipment["cargo.loading_method"] == "Задняя"
    assert "паллет" in shipment["cargo.packaging"]
    assert parsed["client_rate"] is None
    assert "cargo.value_rub" not in shipment
    warnings = "\n".join(parsed["warnings"])
    assert "Образец" in warnings or "образец" in warnings.lower()
    assert "НДС 18%" in warnings
    assert "обед" in warnings
    assert "до" in warnings
    assert "ОГРН" in warnings
    assert "КПП" in warnings


def test_order_text_xlsx_and_blank_pdf(tmp_path):
    text = """
Заказчик: ООО "Образец-заказчик", Юр. адрес: 199106, г. Образцов, ул. Пример, д. 1, ИНН 0000000025, КПП 000000002
Грузополучатель: ООО «Образец-получатель» Адрес: 152023, г. Переславль-Залесский, пл. Учебная, д. 2Р, ИНН 0000000032, ОГРН 0000000000003
Адрес погрузки: Образцов, Образцовая проток 14 к. 8
Дата/время погрузки: 18.11.26 с 11-17 обед 13-14
Вес/объем: 280 кг / 3 м.куб.
НДС 18%
Расчётный счёт 00000000000000000099, БИК 000000099, ОБРАЗЕЦ-БАНК
"""
    parsed = parse_order_text(text)
    assert parsed["parties"]["client"]["inn"] == "0000000025"
    assert parsed["parties"]["consignee"]["ogrn"] == "0000000000003"
    assert parsed["shipment"]["cargo.weight_gross_kg"] == 280
    assert parsed["shipment"]["load.time_from"] == "11:00"
    joined = "\n".join(parsed["warnings"])
    assert "НДС 18%" in joined
    assert "Образец" in joined
    assert "00000000000000000099" not in str(parsed["parties"])

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "ПЭ (клиент ТЭ)"
    sheet["A4"] = datetime(2026, 11, 17)
    sheet["D4"] = "г. Образцов"
    sheet["A5"] = "Заказчик"
    sheet["B5"] = 'ООО "Образец-заказчик", ИНН 0000000025, КПП 000000002, адрес 199106, г. Образцов'
    sheet["A6"] = "Грузоотправитель"
    sheet["A7"] = "Адрес погрузки"
    sheet["B7"] = "Образцовая проток 14 к. 8"
    path = tmp_path / "order.xlsx"
    workbook.save(path)
    workbook.close()
    from_xlsx = parse_order_file(str(path))
    assert from_xlsx["order_date"] == "2026-11-17"
    assert from_xlsx["parties"]["client"]["kpp"] == "000000002"
    assert "Образцовая" in from_xlsx["shipment"]["load.address"]

    blank = tmp_path / "scan.pdf"
    writer = PdfWriter()
    writer.add_blank_page(width=300, height=300)
    with blank.open("wb") as handle:
        writer.write(handle)
    from_pdf = parse_order_file(str(blank))
    assert from_pdf["parties"]["client"] == {}
    assert any("без текстового слоя" in item for item in from_pdf["warnings"])


def test_carrier_pdf_both_entities_and_2bm_match():
    parsed = parse_carrier_file(str(CARRIER_PDF), edo_id=EDO)
    by_inn = {entity["inn"]: entity for entity in parsed["entities"]}
    assert set(by_inn) == {"000000000579", "0000000040"}
    ip = by_inn["000000000579"]
    ooo = by_inn["0000000040"]
    assert "Образцова" in ip["name"]
    assert ip["ogrn"] == "000000000000001"
    assert ip["bank_account"] == "00000000000000000002"
    assert ip["bank_bik"] == "000000002"
    assert ip["bank_corr"] == "00000000000000000002"
    assert "Образец-банк" in ip["bank_name"]
    assert "Образцов" in ip["address"]
    assert ip["ati_code"] == "0000001"
    assert ip["signatory_position"] == "Индивидуальный предприниматель"
    assert ooo["kpp"] == "000000004"
    assert ooo["ogrn"] == "0000000000002"
    assert ooo["address"].startswith("125167")
    assert "Образцова" in ooo["signatory_fio"]
    assert parsed["selected_inn"] == "000000000579"
    assert any("ОРГНИП" in item for item in parsed["warnings"])
    chosen = choose_entity(parsed)
    assert chosen["inn"] == "000000000579"
    assert chosen["edo_id"] == EDO
    other = choose_entity(parsed, inn="0000000040")
    assert other["inn"] == "0000000040"
    assert other["edo_id"] == ""


def test_driver_text_and_scan_pdf(tmp_path):
    parsed = parse_driver_text(DRIVER_TEXT)
    driver = parsed["driver"]
    assert driver["last_name"] == "Образцов"
    assert driver["first_name"] == "Андрей"
    assert driver["middle_name"] == "Викторович"
    assert driver["phone"] == "8-000-000-00-11"
    assert driver["birth_date"] == "1988-04-12"
    assert driver["passport_series"] == "2421"
    assert driver["passport_number"] == "000002"
    assert driver["passport_issued_by"] == "УМВД России по Ивановской области"
    assert driver["passport_issued_date"] == "2022-03-14"
    assert driver["passport_dept_code"] == "370-002"
    assert driver["license_series"] == "3701"
    assert driver["license_number"] == "123456"
    assert driver["license_date"] == "2015-05-20"
    assert driver["make"] == "Peugeot Boxer"
    assert driver["plate"] == "А000АА77"
    assert driver["sts"] == "37УН 654321"
    assert any("кириллическ" in item for item in parsed["warnings"])

    blank = tmp_path / "scan.pdf"
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    with blank.open("wb") as handle:
        writer.write(handle)
    scan = parse_driver_file(str(blank))
    assert scan["scan_without_text"] is True
    assert scan["driver"] == {}
    assert SCAN_WARNING in scan["warnings"]
    assert scan["driver"].get("last_name", "") == ""

    excel = tmp_path / "driver.xlsx"
    openpyxl.Workbook().save(excel)
    excel_result = parse_driver_file(str(excel))
    assert excel_result["driver"] == {}
    assert any("Excel" in item for item in excel_result["warnings"])


def test_directory_auto_enrichment_keeps_existing_values():
    directory = load_directory()
    assert len(directory["counterparties"]) == 10
    assert len(directory["drivers"]) == 3
    order = parse_order_file(str(ORDER_XLS))
    carrier = choose_entity(parse_carrier_file(str(CARRIER_PDF), edo_id=EDO))
    driver = parse_driver_text(DRIVER_TEXT)["driver"]
    payload = _payload(order, carrier, driver)
    prepared = prepare(payload, directory)

    assert prepared["matches"]["client"]["status"] == "new"
    assert prepared["matches"]["client"]["label"] == "новый — будет добавлен"
    assert prepared["matches"]["forwarder"]["status"] == "found"
    assert prepared["matches"]["forwarder"]["label"] == "найден в справочнике"
    assert prepared["matches"]["consignee"]["status"] == "new"
    assert prepared["matches"]["carrier"]["status"] == "new"
    assert prepared["driver_match"]["status"] == "new"
    assert prepared["driver_match"]["key"] == "Образцов А.В. А000АА77"
    assert prepared["missing"]["pe1"]["fields"] == []
    assert any(item["key"] == "vehicle.ownership" for item in prepared["missing"]["etrn"]["fields"])

    parties = prepared["directory"]["counterparties"]
    inns = [item.get("inn") for item in parties]
    assert inns.count("0000000025") == 1
    assert inns.count("0000000032") == 1
    assert inns.count("000000000579") == 1
    forwarder = next(item for item in parties if item.get("inn") == "0000000018")
    assert forwarder["bank_account"] == "00000000000000000001"
    assert "Образец-банк" in forwarder["bank_name"]
    assert forwarder["edo_id"].startswith("2BM-0000000018")
    assert "00000000000000000099" not in str(parties)
    nord = next(item for item in parties if item.get("inn") == "0000000025")
    assert "Иван" in nord["contact_person"]
    assert any("склад" in item.lower() for item in prepared["warnings"])

    again = prepare(payload, prepared["directory"])
    assert [item.get("inn") for item in again["directory"]["counterparties"]].count("0000000025") == 1
    assert again["matches"]["client"]["status"] == "found"
    assert again["driver_match"]["status"] == "found"

    seeded = {
        "counterparties": [{
            "short_name": "Образцова",
            "name": "ИП Образцова Мария Учебна",
            "inn": "000000000579",
            "edo_id": "2BM-KEEP",
            "bank_account": "00000000000000000002",
            "phone": "8-900-000-00-00",
        }],
        "drivers": [],
    }
    incoming = {
        "doc_number": "1",
        "parties": {"carrier": {"name": "ИП Образцова", "inn": "000000000579", "phone": "8-901-111-11-11", "edo_id": EDO}},
        "driver": {},
        "shipment": {},
    }
    kept = prepare(incoming, seeded)
    stored = kept["directory"]["counterparties"][0]
    assert stored["edo_id"] == "2BM-KEEP"
    assert stored["phone"] == "8-900-000-00-00"
    incoming["edited_fields"] = {"carrier": ["phone"]}
    edited = prepare(incoming, seeded)
    assert edited["directory"]["counterparties"][0]["phone"] == "8-901-111-11-11"
    assert edited["directory"]["counterparties"][0]["edo_id"] == "2BM-KEEP"


def test_xlsm_keeps_workbook_and_round_trips_to_xml(tmp_path):
    order = parse_order_file(str(ORDER_XLS))
    carrier = choose_entity(parse_carrier_file(str(CARRIER_PDF), edo_id=EDO))
    driver = parse_driver_text(DRIVER_TEXT)["driver"]
    prepared, blob = render_xlsm(_payload(order, carrier, driver), load_directory())
    assert len(blob) > 1_000_000

    template = zipfile.ZipFile(TEMPLATE)
    filled = zipfile.ZipFile(io.BytesIO(blob))
    assert filled.namelist() == template.namelist()
    assert filled.read("xl/vbaProject.bin") == template.read("xl/vbaProject.bin")
    workbook_xml = filled.read("xl/workbook.xml")
    assert workbook_xml == template.read("xl/workbook.xml")
    text = workbook_xml.decode("utf-8")
    assert "<definedName></definedName>" not in text
    assert "<definedName/>" not in text
    assert "_xlfn_SINGLE" not in text
    assert "__xlfn_SINGLE" not in text
    assert "Excel_BuiltIn_Criteria" not in text or "#REF!" not in text
    assert "#REF!" not in text
    assert "xl/drawings/drawing1.xml" in filled.namelist()

    workbook = load_workbook(io.BytesIO(blob), keep_vba=True)
    assert workbook.sheetnames == [
        "ДАННЫЕ", "1. Поручение", "форма ЭПЭ", "2. Эксп.расписка", "3. Доверенность",
        "4. ТН стр.1-2", "Договор-заявка ТЭ", "Договор-заявка ИПК", "Заявление", ".",
        "Контрагенты", "Водители_и_ТС",
    ]
    data = workbook["ДАННЫЕ"]
    formula = _value(data, "client.name")
    assert isinstance(formula, str) and "INDEX" in formula and "MATCH" in formula
    assert _value(data, "doc.number").startswith("=")
    assert workbook["1. Поручение"]["E1"].value == 1000001
    assert workbook["Договор-заявка ТЭ"]["A27"].value == 15000
    inns = {str(row[4]) for row in workbook["Контрагенты"].iter_rows(min_row=2, max_col=5, values_only=True)}
    assert "0000000025" in inns and "000000000579" in inns
    driver_keys = {row[0] for row in workbook["Водители_и_ТС"].iter_rows(min_row=2, max_col=1, values_only=True)}
    assert "Образцов А.В. А000АА77" in driver_keys
    workbook.close()

    cached = load_workbook(io.BytesIO(blob), data_only=True)
    data_only = cached["ДАННЫЕ"]
    assert _value(data_only, "client.name") == 'ООО "Образец-заказчик"'
    assert _value(data_only, "client.inn") == "0000000025"
    assert _value(data_only, "consignee.inn") == "0000000032"
    assert _value(data_only, "carrier.inn") == "000000000579"
    assert _value(data_only, "carrier.edo_id") == EDO
    assert _value(data_only, "forwarder.bank_account") == "00000000000000000001"
    assert _value(data_only, "driver.last_name") == "Образцов"
    assert _value(data_only, "vehicle.plate") == "А000АА77"
    assert _value(data_only, "cargo.weight_gross_kg") == 280
    assert _value(data_only, "load.lat") in (None, "")
    assert _value(data_only, "cargo.value_rub") in (None, "")
    cached.close()

    path = tmp_path / "filled.xlsm"
    path.write_bytes(blob)
    card = excel_to_card(str(path))
    assert card.number == "1000001"
    assert str(card.date).startswith("2026-11-18")
    assert card.customer.inn == "0000000025"
    assert card.consignee.inn == "0000000032"
    assert card.consignee.ogrn == "0000000000003"
    assert card.carrier.inn == "000000000579"
    assert card.carrier.edo_id == EDO
    assert card.carrier.is_individual is True
    assert card.vehicle_plate == "А000АА77"
    assert card.cargo_items[0].weight_gross == 280
    assert card.cargo_value is None
    assert card.load_lat is None
    xml = generate_pe1(card)
    assert "0000000025" in xml
    assert "0000000032" in xml
    assert "1000001" in xml
    assert "00000000000000000099" not in blob.decode("latin1", errors="ignore")
    assert prepared["values"]["sel.carrier"]


def test_intake_api_pages_review_xlsm_and_xml(client):
    root = client.get("/")
    assert root.status_code == 200
    assert root.json()["intake"] == "/intake"
    page = client.get("/intake")
    assert page.status_code == 200
    assert "Скачать заполненный УФЗ (.xlsm)" in page.text
    assert "Сгенерировать XML" in page.text
    assert client.get("/intake/").status_code == 200
    excel = client.get("/excel")
    assert 'href="/intake"' in excel.text

    order = client.post(
        "/intake/parse/order",
        files={"file": ("order.xls", ORDER_XLS.read_bytes(), "application/vnd.ms-excel")},
    )
    assert order.status_code == 200
    assert order.json()["parties"]["client"]["inn"] == "0000000025"
    carrier = client.post(
        "/intake/parse/carrier",
        data={"edo_id": EDO},
        files={"file": ("card.pdf", CARRIER_PDF.read_bytes(), "application/pdf")},
    )
    assert carrier.status_code == 200
    assert carrier.json()["selected_inn"] == "000000000579"
    driver = client.post("/intake/parse/driver", data={"text": DRIVER_TEXT})
    assert driver.status_code == 200
    assert driver.json()["driver"]["plate"] == "А000АА77"
    blank = io.BytesIO()
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    writer.write(blank)
    scan = client.post(
        "/intake/parse/driver",
        files={"file": ("scan.pdf", blank.getvalue(), "application/pdf")},
    )
    assert scan.status_code == 200
    assert scan.json()["scan_without_text"] is True
    assert "без текстового слоя" in scan.json()["warnings"][0]

    directory = client.get("/intake/directory")
    assert directory.status_code == 200
    assert len(directory.json()["counterparties"]) == 10
    saved = client.put("/intake/directory", json=directory.json())
    assert saved.status_code == 200
    assert saved.json()["counterparties"] == 10

    body = _payload(order.json(), choose_entity(carrier.json()), driver.json()["driver"])
    body["notices"] = order.json()["warnings"] + carrier.json()["warnings"] + driver.json()["warnings"]
    review = client.post("/intake/review", json=body)
    assert review.status_code == 200
    assert review.json()["matches"]["forwarder"]["label"] == "найден в справочнике"
    assert review.json()["matches"]["carrier"]["label"] == "новый — будет добавлен"
    assert review.json()["missing"]["pe1"]["fields"] == []

    xlsm = client.post("/intake/xlsm", json=body)
    assert xlsm.status_code == 200
    assert "UFZ_1000001.xlsm" in xlsm.headers["content-disposition"]
    assert zipfile.ZipFile(io.BytesIO(xlsm.content)).read("xl/vbaProject.bin")
    stored = client.get("/intake/directory").json()
    assert any(item.get("inn") == "000000000579" for item in stored["counterparties"])

    xml = client.post("/intake/xml?document=pe1", json=body)
    assert xml.status_code == 200
    assert b"0000000025" in xml.content
    assert xml.headers["x-shipment-id"]
    etrn = client.post("/intake/xml?document=etrn", json=body)
    assert etrn.status_code == 400
    assert "Тип владения ТС" in etrn.json()["detail"]
    assert client.post("/intake/parse/order").status_code == 400


def _payload(order, carrier, driver) -> dict:
    return {
        "doc_number": "1000001",
        "doc_date": "2026-11-18",
        "client_rate": 35502,
        "vat_percent": 22,
        "carrier_rate": 15000,
        "accompanying_documents": "ТН, ТТН",
        "shipment": order["shipment"],
        "parties": {**order["parties"], "carrier": carrier},
        "driver": driver,
    }


def _value(worksheet, key):
    for row in range(1, worksheet.max_row + 1):
        if worksheet.cell(row, 1).value == key:
            return worksheet.cell(row, 3).value
    raise AssertionError(key)
