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
from pypdf import PdfReader, PdfWriter

from epd_service.adapters.excel import excel_to_card
from epd_service.api.main import app, shipments
from epd_service.generators.pe1 import generate_pe1
from epd_service.intake.assemble import prepare, render_xlsm
from epd_service.intake.carrier_parser import choose_entity, parse_carrier_file, parse_carrier_text
from epd_service.intake.common import SCAN_WARNING
from epd_service.intake.directory import load_directory
from epd_service.intake.driver_parser import parse_driver_file, parse_driver_text
from epd_service.intake.order_parser import parse_order_file, parse_order_text

FIXTURES = Path(__file__).resolve().parent / "fixtures"
ORDER_XLS = FIXTURES / "sample_client_order.xlsx"
CARRIER_PDF = FIXTURES / "sample_carrier.pdf"
TEMPLATE = Path(__file__).resolve().parents[1] / "epd_service" / "templates" / "UFZ_2027_universal_v2.xlsm"
EDO = "2BM-000000000184-000000000000000000000000001"
DRIVER_TEXT = """
Водитель: Образцов Андрей Учебнович
Телефон: 8-000-000-00-11
Дата рождения: 01.02.1991
Паспорт: серия 0002 номер 000002, выдан Учебным пунктом 02.02.2012, код подразделения 000-002
Водительское удостоверение: 00 02 000003, выдано 03.03.2013
Марка ТС: ГАЗ
Собственник: Образцов Андрей Учебнович
Госномер: A000AA77
СТС: 00УН 000002
"""


@pytest.fixture()
def client(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    shipments.clear()
    with TestClient(app) as test_client:
        from tests.session_login import login_work
        login_work(test_client, monkeypatch)
        yield test_client
    shipments.clear()


def test_client_order_sample():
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
    assert "000000" in client["address"]
    assert shipper["inn"] == "0000000025"
    assert "Образцов" in shipper["contact_person"] and "Иван" in shipper["contact_person"]
    assert shipper["phone"]
    assert "Образец-получатель" in consignee["name"]
    assert consignee["inn"] == "0000000032"
    assert consignee["ogrn"] == "0000000000001"
    assert "учебная" in consignee["address"].casefold()
    assert forwarder["inn"] == "0000000018"
    assert "00000000000000000099" not in str(forwarder)
    assert "ОБРАЗЕЦ-БАНК" not in str(forwarder).upper()
    assert shipment["doc.city"] == "г. Образцов"
    assert "Примерск" in shipment["doc.route"]
    assert "Образцов" in shipment["doc.route"]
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
    assert "Реквизиты банка" in warnings
    assert "НДС 18%" in warnings
    assert "обед" in warnings
    assert "до" in warnings
    assert "ОГРН" in warnings
    assert "КПП" in warnings


def test_order_text_xlsx_and_blank_pdf(tmp_path):
    text = """
Заказчик: ООО "Образец-заказчик", Юр. адрес: 000000, г. Примерск, ул. Образцовая, д. 1, ИНН 0000000025, КПП 000000002
Грузополучатель: ООО «Образец-получатель» Адрес: 000002, г. Образцов, ул. Учебная, д. 2, ИНН 0000000032, ОГРН 0000000000001
Адрес погрузки: г. Примерск, ул. Образцовая, д. 8
Дата/время погрузки: 18.11.26 с 11-17 обед 13-14
Вес/объем: 280 кг / 3 м.куб.
НДС 18%
Расчётный счёт 00000000000000000099, БИК 000000099, ОБРАЗЕЦ-БАНК
"""
    parsed = parse_order_text(text)
    assert parsed["parties"]["client"]["inn"] == "0000000025"
    assert parsed["parties"]["consignee"]["ogrn"] == "0000000000001"
    assert parsed["shipment"]["cargo.weight_gross_kg"] == 280
    assert parsed["shipment"]["load.time_from"] == "11:00"
    joined = "\n".join(parsed["warnings"])
    assert "НДС 18%" in joined
    assert "Реквизиты банка" in joined
    assert "00000000000000000099" not in str(parsed["parties"])

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "ПЭ (клиент ТЭ)"
    sheet["A4"] = datetime(2026, 11, 17)
    sheet["D4"] = "г. Образцов"
    sheet["A5"] = "Заказчик"
    sheet["B5"] = 'ООО "Образец-заказчик", ИНН 0000000025, КПП 000000002, адрес 000000, г. Примерск'
    sheet["A6"] = "Грузоотправитель"
    sheet["A7"] = "Адрес погрузки"
    sheet["B7"] = "ул. Образцовая, д. 8"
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
    assert set(by_inn) == {"000000000184", "0000000040"}
    ip = by_inn["000000000184"]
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
    assert ooo["address"].startswith("000005")
    assert "Образцова" in ooo["signatory_fio"]
    assert parsed["selected_inn"] == "000000000184"
    assert any("ОРГНИП" in item for item in parsed["warnings"])
    chosen = choose_entity(parsed)
    assert chosen["inn"] == "000000000184"
    assert chosen["edo_id"] == EDO
    other = choose_entity(parsed, inn="0000000040")
    assert other["inn"] == "0000000040"
    assert other["edo_id"] == ""


def test_driver_text_and_scan_pdf(tmp_path):
    parsed = parse_driver_text(DRIVER_TEXT)
    driver = parsed["driver"]
    assert driver["last_name"] == "Образцов"
    assert driver["first_name"] == "Андрей"
    assert driver["middle_name"] == "Учебнович"
    assert driver["phone"] == "8-000-000-00-11"
    assert driver["birth_date"] == "1991-02-01"
    assert driver["passport_series"] == "0002"
    assert driver["passport_number"] == "000002"
    assert driver["passport_issued_by"] == "Учебным пунктом"
    assert driver["passport_issued_date"] == "2012-02-02"
    assert driver["passport_dept_code"] == "000-002"
    assert driver["license_series"] == "0002"
    assert driver["license_number"] == "000003"
    assert driver["license_date"] == "2013-03-03"
    assert driver["make"] == "ГАЗ"
    assert driver["plate"] == "А000АА77"
    assert driver["sts"] == "00УН 000002"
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
    assert prepared["matches"]["client"]["label"] == "только в этом рейсе"
    assert prepared["matches"]["forwarder"]["status"] == "found"
    assert prepared["matches"]["forwarder"]["label"] == "найден в справочнике"
    assert prepared["matches"]["consignee"]["status"] == "new"
    assert prepared["matches"]["carrier"]["status"] == "new"
    assert prepared["driver_match"]["status"] == "new"
    assert prepared["driver_match"]["key"] == "Образцов А.У. А000АА77"
    missing_keys = {item["key"] for item in prepared["missing"]["pe1"]["fields"]}
    assert {"contract.number", "contract.date"} <= missing_keys
    assert "client.signatory_fio" not in missing_keys
    assert "cargo.weight_net_kg" not in missing_keys
    etrn_missing = {item["key"] for item in prepared["missing"]["etrn"]["fields"]}
    assert "vehicle.ownership" not in etrn_missing
    assert not str(prepared["projected"].get("vehicle.ownership") or "").strip()
    assert not str(prepared["driver"].get("ownership") or "").strip()
    assert prepared["projected"].get("vehicle.body_type") != "грузовой"

    parties = prepared["directory"]["counterparties"]
    inns = [item.get("inn") for item in parties]
    assert "0000000025" not in inns
    assert "0000000032" not in inns
    assert "000000000184" not in inns
    forwarder = next(item for item in parties if item.get("inn") == "0000000018")
    assert forwarder["bank_account"] == "00000000000000000001"
    assert "Образец-банк" in forwarder["bank_name"]
    assert forwarder["edo_id"].startswith("2BM-0000000018")
    assert "00000000000000000099" not in str(parties)
    assert "Иван" in prepared["parties"]["shipper"]["contact_person"]
    assert any("склад" in item.lower() for item in prepared["warnings"])

    again = prepare(payload, prepared["directory"])
    assert "0000000025" not in [item.get("inn") for item in again["directory"]["counterparties"]]
    assert again["matches"]["client"]["status"] == "new"
    assert again["driver_match"]["status"] == "new"

    seeded = {
        "counterparties": [{
            "short_name": "Образцова",
            "name": "ИП Образцова Мария Учебна",
            "inn": "000000000184",
            "edo_id": "2BM-KEEP",
            "bank_account": "00000000000000000002",
            "phone": "8-900-000-00-00",
        }],
        "drivers": [],
    }
    incoming = {
        "doc_number": "1",
        "parties": {"carrier": {"name": "ИП Образцова", "inn": "000000000184", "phone": "8-000-000-00-12", "edo_id": EDO}},
        "driver": {},
        "shipment": {},
    }
    kept = prepare(incoming, seeded)
    stored = kept["directory"]["counterparties"][0]
    assert stored["edo_id"] == "2BM-KEEP"
    assert stored["phone"] == "8-900-000-00-00"
    incoming["edited_fields"] = {"carrier": ["phone"]}
    edited = prepare(incoming, seeded)
    assert edited["directory"]["counterparties"][0]["phone"] == "8-900-000-00-00"
    assert edited["parties"]["carrier"]["phone"] == "8-000-000-00-12"
    assert edited["directory"]["counterparties"][0]["edo_id"] == "2BM-KEEP"


def test_xlsm_keeps_workbook_and_round_trips_to_xml(tmp_path):
    order = parse_order_file(str(ORDER_XLS))
    carrier = choose_entity(parse_carrier_file(str(CARRIER_PDF), edo_id=EDO))
    driver = parse_driver_text(DRIVER_TEXT)["driver"]
    prepared, blob = render_xlsm(_payload(order, carrier, driver), load_directory())
    assert len(blob) > 1_000_000

    template = zipfile.ZipFile(TEMPLATE)
    filled = zipfile.ZipFile(io.BytesIO(blob))
    assert "xl/worksheets/sheet3.xml" not in filled.namelist()
    assert filled.namelist() == [n for n in template.namelist() if n != "xl/worksheets/sheet3.xml"]
    assert filled.read("xl/vbaProject.bin") == template.read("xl/vbaProject.bin")
    workbook_xml = filled.read("xl/workbook.xml")
    assert "форма ЭПЭ" not in workbook_xml.decode("utf-8")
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
        "ДАННЫЕ", "1. Поручение", "2. Эксп.расписка", "3. Доверенность",
        "4. ТН стр.1-2", "Договор-заявка ТЭ", "Договор-заявка ИПК", "Заявление", ".",
        "Контрагенты", "Водители_и_ТС",
    ]
    data = workbook["ДАННЫЕ"]
    formula = _value(data, "client.name")
    assert isinstance(formula, str) and "INDEX" in formula and "MATCH" in formula
    assert _value(data, "doc.number").startswith("=")
    assert workbook["1. Поручение"]["E1"].value == 1001
    assert workbook["Договор-заявка ТЭ"]["A27"].value == 15000
    inns = {str(row[4]) for row in workbook["Контрагенты"].iter_rows(min_row=2, max_col=5, values_only=True)}
    assert "0000000025" in inns and "000000000184" in inns
    driver_keys = {row[0] for row in workbook["Водители_и_ТС"].iter_rows(min_row=2, max_col=1, values_only=True)}
    assert "Образцов А.У. А000АА77" in driver_keys
    workbook.close()

    cached = load_workbook(io.BytesIO(blob), data_only=True)
    data_only = cached["ДАННЫЕ"]
    assert _value(data_only, "client.name") == 'ООО «Образец-заказчик»'
    assert _value(data_only, "client.inn") == "0000000025"
    assert _value(data_only, "consignee.inn") == "0000000032"
    assert _value(data_only, "carrier.inn") == "000000000184"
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
    assert card.number == "1001"
    assert str(card.date).startswith("2026-11-18")
    assert card.customer.inn == "0000000025"
    assert card.consignee.inn == "0000000032"
    assert card.consignee.ogrn == "0000000000001"
    assert card.carrier.inn == "000000000184"
    assert card.carrier.edo_id == EDO
    assert card.carrier.is_individual is True
    assert card.vehicle_plate == "А000АА77"
    assert card.cargo_items[0].weight_gross == 280
    assert card.cargo_value is None
    assert card.load_lat is None
    from epd_service.generators.fns_xml import DocumentIncomplete
    with pytest.raises(DocumentIncomplete) as exc:
        generate_pe1(card)
    assert "не проходит шаблон XSD" in str(exc.value)
    assert "0000000000" not in str(exc.value)
    assert "00000000000000000099" not in blob.decode("latin1", errors="ignore")
    assert prepared["values"]["sel.carrier"]


def test_intake_api_pages_review_xlsm_and_xml(client):
    root = client.get("/")
    assert root.status_code == 200
    assert root.json()["intake"] == "/intake"
    page = client.get("/intake")
    assert page.status_code == 200
    assert "Скачать заполненный УФЗ (.xlsm)" in page.text
    assert "Скачать ПЭ" in page.text
    assert client.get("/intake/").status_code == 200
    excel = client.get("/excel")
    assert 'href="/intake"' in excel.text

    order = client.post(
        "/intake/parse/order",
        files={"file": ("order.xlsx", ORDER_XLS.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert order.status_code == 200
    assert order.json()["parties"]["client"]["inn"] == "0000000025"
    carrier = client.post(
        "/intake/parse/carrier",
        data={"edo_id": EDO},
        files={"file": ("card.pdf", CARRIER_PDF.read_bytes(), "application/pdf")},
    )
    assert carrier.status_code == 200
    assert carrier.json()["selected_inn"] == "000000000184"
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
    assert review.json()["matches"]["carrier"]["label"] == "только в этом рейсе"
    missing_keys = {item["key"] for item in review.json()["missing"]["pe1"]["fields"]}
    assert "contract.number" in missing_keys
    assert "client.signatory_fio" not in missing_keys
    assert "cargo.weight_net_kg" not in missing_keys

    xlsm = client.post("/intake/xlsm", json=body)
    assert xlsm.status_code == 200
    assert "UFZ_1001.xlsm" in xlsm.headers["content-disposition"]
    assert zipfile.ZipFile(io.BytesIO(xlsm.content)).read("xl/vbaProject.bin")
    stored = client.get("/intake/directory").json()
    assert not any(item.get("inn") == "000000000184" for item in stored["counterparties"])

    xml = client.post("/intake/xml?document=pe1", json=body)
    assert xml.status_code == 400
    assert "Заказчик → Номер договора ТЭО" in xml.json()["detail"]
    assert "Груз → Масса нетто, кг" not in xml.json()["detail"]
    assert "contract.number" not in xml.json()["detail"]
    etrn = client.post("/intake/xml?document=etrn", json=body)
    assert etrn.status_code == 400
    detail = etrn.json()["detail"]
    assert "vehicle.ownership" not in detail
    assert "карточка рейса (/intake)" in detail
    assert client.post("/intake/parse/order").status_code == 400


KIRILCHUK_TEXT = (
    "ИП Образцов Пётр Учебнович, ИНН 000000000258 Адрес: 000002, "
    "г. Образцов, ул. Учебная, д. 2, тел. +7-000-000-00-02"
)
MH_EDO = "2MH-OBRAZEC-000000000000000000000000"
SPRINTER_TEXT = """
ГАЗ 3302
А000АА77
Учебнов Иван Образцович
Серия 0001 номер 000001 выдан Учебным пунктом
Код подразделения 000-000
в/у 00 01 000002
+7-000-000-00-07
"""
OLD_UFZ = FIXTURES / "sample_legacy_order.xlsx"
ORDER2_XLS = FIXTURES / "sample_client_order_2.xlsx"
DRIVER_PDF = FIXTURES / "sample_driver.pdf"
PAPER_CONTRACT = FIXTURES / "sample_paper_contract.pdf"


def test_kirilchuk_single_line_carrier_and_mh_edo():
    parsed = parse_carrier_text(KIRILCHUK_TEXT, edo_id=MH_EDO)
    assert parsed["selected_inn"] == "000000000258"
    assert len(parsed["entities"]) == 1
    entity = parsed["entities"][0]
    assert entity["name"] == "ИП Образцов Пётр Учебнович"
    assert entity["inn"] == "000000000258"
    assert "Учебная" in entity["address"]
    assert "+7-000-000-00-02" in entity["phone"]
    assert entity["edo_id"] == MH_EDO
    chosen = choose_entity(parsed)
    assert chosen["edo_id"] == MH_EDO
    assert chosen["inn"] == "000000000258"

    prepared = prepare(
        {"parties": {"carrier": chosen}, "driver": {}, "shipment": {}},
        load_directory(),
    )
    assert prepared["matches"]["carrier"]["status"] == "found"
    assert prepared["parties"]["carrier"]["short_name"] == "ИП Образцов П.У."
    assert prepared["parties"]["carrier"]["edo_id"] == MH_EDO


def test_unlabeled_sprinter_driver_block():
    parsed = parse_driver_text(SPRINTER_TEXT)
    driver = parsed["driver"]
    assert driver["last_name"] == "Учебнов"
    assert driver["first_name"] == "Иван"
    assert driver["middle_name"] == "Образцович"
    assert driver["passport_series"] == "0001"
    assert driver["passport_number"] == "000001"
    assert driver["passport_dept_code"] == "000-000"
    assert "Учебн" in driver["passport_issued_by"]
    assert driver["license_series"] == "0001"
    assert driver["license_number"] == "000002"
    assert driver["phone"] == "+7-000-000-00-07"
    assert driver["make"] == "ГАЗ 3302"
    assert driver["plate"] == "А000АА77"


def test_legacy_order_parses_order_fields():
    parsed = parse_order_file(str(OLD_UFZ))
    assert parsed["order_number"] == "1003"
    assert parsed["order_date"] == "2026-11-30"
    assert parsed["client_rate"] == 15000
    client = parsed["parties"]["client"]
    assert client["inn"] == "0000000089"
    assert client["kpp"] == "000000008"
    assert "Образец-отправка" in client["name"]
    assert parsed["parties"]["shipper"]["inn"] == "0000000089"
    assert parsed["parties"]["consignee"]["inn"] == "0000000106"
    shipment = parsed["shipment"]
    assert "Образцов" in shipment["doc.route"]
    assert "Образцовый" in shipment["load.address"]
    assert "Учебная" in shipment["unload.address"]
    assert shipment["load.date_from"] == "2026-11-30"
    assert shipment["load.time_from"] == "09:00"
    assert shipment["load.time_to"] == "18:00"
    assert shipment["unload.date_from"] == "2026-11-30"
    assert shipment["unload.time_from"] == "09:00"
    assert shipment["unload.time_to"] == "18:00"
    assert shipment["cargo.name"] == "календари образец 10 шт"
    assert shipment["cargo.weight_gross_kg"] == 450
    assert shipment["cargo.places"] == 2


def test_epd_sheet_v1_upload_fills_order(tmp_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "ДАННЫЕ"
    rows = {
        "meta.schema": "EPD-SHEET v1",
        "doc.number": "1001",
        "doc.date": "03.12.2026",
        "doc.route": "Склад А - Склад Б",
        "client.name": "ООО Клиент",
        "client.inn": "0000000025",
        "forwarder.name": 'ООО «Образец-экспедитор»',
        "forwarder.inn": "0000000018",
        "shipper.name": "ООО Клиент",
        "shipper.inn": "0000000025",
        "consignee.name": "ООО Получатель",
        "consignee.inn": "0000000032",
        "load.address": "Склад А",
        "load.date_from": "04.12.2026",
        "load.time_from": "09:00",
        "unload.address": "Склад Б",
        "unload.date_from": "05.12.2026",
        "cargo.name": "коробки",
        "rate.amount": 1500,
    }
    for index, (key, value) in enumerate(rows.items(), start=1):
        sheet.cell(index, 1).value = key
        sheet.cell(index, 3).value = value
    path = tmp_path / "epd.xlsx"
    workbook.save(path)
    workbook.close()

    parsed = parse_order_file(str(path))
    assert parsed["order_number"] == "1001"
    assert parsed["parties"]["client"]["inn"] == "0000000025"
    assert parsed["parties"]["shipper"]["inn"] == "0000000025"
    assert parsed["parties"]["consignee"]["inn"] == "0000000032"
    assert parsed["shipment"]["doc.route"] == "Склад А - Склад Б"
    assert parsed["shipment"]["load.date_from"] == "2026-12-04"
    assert parsed["shipment"]["load.time_from"] == "09:00"
    assert parsed["shipment"]["cargo.name"] == "коробки"
    assert parsed["client_rate"] == 1500


def test_sample_driver_pdf_parses_every_field():
    parsed = parse_driver_file(str(DRIVER_PDF))
    driver = parsed["driver"]
    assert driver["last_name"] == "Образцов"
    assert driver["first_name"] == "Дмитрий"
    assert driver["middle_name"] == "Учебнович"
    assert driver["phone"] == "+7-000-000-00-03"
    assert driver["birth_date"] == "1990-01-01"
    assert driver["passport_series"] == "0001"
    assert driver["passport_number"] == "000001"
    assert driver["passport_issued_date"] == "2010-01-01"
    assert driver["passport_issued_by"] == "Учебным пунктом"
    assert "Образцов" in driver["registration"]
    assert "Учебная" in driver["registration"]
    assert driver["license_series"] == "0001"
    assert driver["license_number"] == "000002"
    assert driver["make"] == "ГАЗ"
    assert driver["owner_name"] == "Образцова Мария Учебна"
    assert driver["plate"] == "А000АА03"
    assert driver["sts"] == "00 00 000001"


def test_second_live_files_review_xlsm_and_pe1_xml(client):
    page = client.get("/intake")
    assert page.status_code == 200
    assert "Идентификатор ЭДО (2BM-..., 2MH...)" in page.text
    assert ".xlsm или PDF" in page.text
    assert 'id="download-status"' in page.text

    order = client.post(
        "/intake/parse/order",
        files={"file": ("client_order_2.xlsx", ORDER2_XLS.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert order.status_code == 200
    order_body = order.json()
    assert order_body["order_number"] == "1002"
    assert order_body["parties"]["client"]["inn"] == "0000000064"
    assert order_body["parties"]["shipper"]["inn"] == "0000000064"
    assert order_body["parties"]["consignee"]["inn"] == "0000000071"
    assert order_body["parties"]["consignee"]["kpp"] == "000000007"
    assert order_body["shipment"]["load.time_from"] == "16:00"
    assert order_body["shipment"]["load.time_to"] == "17:00"

    carrier = client.post(
        "/intake/parse/carrier",
        data={"edo_id": EDO},
        files={"file": ("card.pdf", CARRIER_PDF.read_bytes(), "application/pdf")},
    )
    assert carrier.status_code == 200
    assert carrier.json()["selected_inn"] == "000000000184"

    driver = client.post(
        "/intake/parse/driver",
        files={"file": ("driver.pdf", DRIVER_PDF.read_bytes(), "application/pdf")},
    )
    assert driver.status_code == 200
    assert driver.json()["driver"]["plate"] == "А000АА03"
    assert driver.json()["driver"]["make"] == "ГАЗ"
    assert driver.json()["driver"]["phone"] == "+7-000-000-00-03"

    body = {
        "doc_number": order_body["order_number"],
        "doc_date": order_body["order_date"],
        "order_date": order_body["order_date"],
        "client_rate": order_body["client_rate"],
        "vat_percent": 22,
        "carrier_rate": 12000,
        "accompanying_documents": "ТН, ТТН",
        "shipment": order_body["shipment"],
        "parties": {**order_body["parties"], "carrier": choose_entity(carrier.json())},
        "driver": driver.json()["driver"],
        "notices": order_body["warnings"] + carrier.json()["warnings"] + driver.json()["warnings"],
    }
    body["shipment"]["contract.number"] = "ТЕО-ОБРАЗЕЦ"
    body["shipment"]["contract.date"] = "2026-01-15"
    body["shipment"]["contract.name"] = "Договор ТЭО"
    body["shipment"]["cargo.weight_net_kg"] = 400
    body["shipment"].update({
        "cargo.marking": "Отсутствует",
        "cargo.origin_country": "643",
        "cargo.origin_country_name": "Россия",
        "address.country_code": "643",
        "address.country_name": "Россия",
        "vehicle.kind": "1",
        "doc.cargo_docs": "0",
        "roles.notify_on_arrival": "0",
        "cargo.transport_sign": "0",
        "cargo.dangerous": "0",
        "cargo.restricted": "0",
        "cargo.state_system": "0",
        "cargo.has_packaging": "0",
        "cargo.has_hs_code": "0",
        "signer.authority": "1",
    })
    body["driver"]["kind"] = "1"
    body["parties"]["client"]["signatory_fio"] = "Образцов Артём Учебнович"
    review = client.post("/intake/review", json=body)
    assert review.status_code == 200
    reviewed = review.json()
    assert reviewed["missing"]["pe1"]["fields"] == []
    assert reviewed["parties"]["consignee"]["inn"] == "0000000071"
    assert reviewed["driver"]["last_name"] == "Образцов"
    assert reviewed["driver"]["plate"] == "А000АА03"
    assert reviewed["matches"]["carrier"]["status"] == "new"

    xlsm = client.post("/intake/xlsm", json=body)
    assert xlsm.status_code == 200
    assert "UFZ_1002.xlsm" in xlsm.headers["content-disposition"]
    assert zipfile.ZipFile(io.BytesIO(xlsm.content)).read("xl/vbaProject.bin")

    xml = client.post("/intake/xml?document=pe1", json=body)
    assert xml.status_code == 400, xml.text
    detail = xml.json()["detail"]
    assert "не проходит шаблон XSD" in detail
    assert "0000000000" not in detail
    assert "0000000064" in detail


def test_print_sheets_fill_driver_and_carrier(client):
    paper = "\n".join(page.extract_text() or "" for page in PdfReader(str(PAPER_CONTRACT)).pages)
    assert "000000000184" in paper
    assert "000000000000001" in paper
    assert "А000АА03" in paper
    assert "0001" in paper and "000001" in paper

    order = client.post(
        "/intake/parse/order",
        files={"file": ("client_order_2.xlsx", ORDER2_XLS.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    ).json()
    carrier = client.post(
        "/intake/parse/carrier",
        data={"edo_id": EDO},
        files={"file": ("card.pdf", CARRIER_PDF.read_bytes(), "application/pdf")},
    ).json()
    driver = client.post(
        "/intake/parse/driver",
        files={"file": ("driver.pdf", DRIVER_PDF.read_bytes(), "application/pdf")},
    ).json()
    body = {
        "doc_number": order["order_number"],
        "doc_date": order["order_date"],
        "order_date": order["order_date"],
        "client_rate": order["client_rate"],
        "vat_percent": 22,
        "carrier_rate": 8000,
        "accompanying_documents": "ТН, ТТН",
        "shipment": order["shipment"],
        "parties": {**order["parties"], "carrier": choose_entity(carrier)},
        "driver": driver["driver"],
    }
    xlsm = client.post("/intake/xlsm", json=body)
    assert xlsm.status_code == 200
    cached = load_workbook(io.BytesIO(xlsm.content), data_only=True)
    formulas = load_workbook(io.BytesIO(xlsm.content), keep_vba=True)
    order_sheet = cached["1. Поручение"]
    order_formulas = formulas["1. Поручение"]
    assert "А000АА03" in order_sheet["B34"].value
    assert order_sheet["B35"].value == "Образцов Дмитрий Учебнович"
    assert "0001" in order_sheet["B36"].value and "000001" in order_sheet["B36"].value
    assert "Учебн" in order_sheet["B36"].value
    assert "в/у:" in order_sheet["B36"].value
    # B36:D37 is one merged passport cell, so row 37 has no value of its own.
    # The phone sits on B38, next to the «Телефон:» label.
    assert "B36:D37" in {str(item) for item in order_formulas.merged_cells.ranges}
    assert order_sheet["B38"].value == "+7-000-000-00-03"
    assert order_formulas["B36"].value == "=G37"
    assert order_formulas["G38"].value == '=IF(ДАННЫЕ!$C$145="","",ДАННЫЕ!$C$145)'
    assert "в/у:" in order_formulas["G37"].value

    contract = cached["Договор-заявка ТЭ"]
    contract_formulas = formulas["Договор-заявка ТЭ"]
    requisites = contract["D5"].value
    assert "ОБРАЗЦОВА" in requisites
    assert "000000000184" in requisites
    assert "000000000000001" in requisites
    assert "Учебная" in requisites
    assert "D5:D6" in {str(item) for item in contract_formulas.merged_cells.ranges}
    assert contract_formulas["D5"].value.startswith('=IF(ДАННЫЕ!$C$130="","",UPPER(ДАННЫЕ!$C$130)')
    assert "А000АА03" in contract["B31"].value
    assert contract["B32"].value == "Образцов Дмитрий Учебнович"
    assert contract["B33"].value == order_sheet["B36"].value
    assert contract["B35"].value == "+7-000-000-00-03"
    assert contract["A27"].value == 8000
    assert cached["Договор-заявка ИПК"]["D5"].value == requisites
    assert "000000000184" in cached["4. ТН стр.1-2"]["B50"].value
    assert cached["3. Доверенность"]["A14"].value == "ФИО: Образцов Дмитрий Учебнович"
    assert order_formulas["C4"].value == '=IF(ДАННЫЕ!$C$17="","",ДАННЫЕ!$C$17)'
    assert order_formulas["D4"].value == '=IF(ДАННЫЕ!$C$18="","",ДАННЫЕ!$C$18)'
    assert order_formulas["B4"].value == '=IF(ДАННЫЕ!$C$170="","",ДАННЫЕ!$C$170&" №/от")'
    cached.close()
    formulas.close()


def _payload(order, carrier, driver) -> dict:
    return {
        "doc_number": "1001",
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
