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
ORDER_XLS = FIXTURES / "sample_client_order_4424075.xls"
CARRIER_PDF = FIXTURES / "carrier_kardashova_pelikan.pdf"
TEMPLATE = Path(__file__).resolve().parents[1] / "epd_service" / "templates" / "UFZ_2027_universal_v2.xlsm"
EDO = "2BM-500119477193-20260728080157127462500000000"
DRIVER_TEXT = """
Водитель: Морозов Андрей Викторович
Телефон: 8-915-824-62-75
Дата рождения: 12.04.1988
Паспорт: серия 2421 номер 078677, выдан УМВД России по Ивановской области 14.03.2022, код подразделения 370-002
Водительское удостоверение: 37 01 123456, выдано 20.05.2015
Марка ТС: Peugeot Boxer
Собственник: Морозов Андрей Викторович
Госномер: B589PY37
СТС: 37УН 654321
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


def test_client_order_xls_4424075():
    parsed = parse_order_file(str(ORDER_XLS))
    client = parsed["parties"]["client"]
    shipper = parsed["parties"]["shipper"]
    consignee = parsed["parties"]["consignee"]
    forwarder = parsed["parties"]["forwarder"]
    shipment = parsed["shipment"]

    assert parsed["order_date"] == "2026-11-17"
    assert "Нордвестлаб" in client["name"]
    assert client["inn"] == "7801698277"
    assert client["kpp"] == "780101001"
    assert "199106" in client["address"]
    assert shipper["inn"] == "7801698277"
    assert "Иван" in shipper["contact_person"] and "Николай" in shipper["contact_person"]
    assert shipper["phone"]
    assert "ПолиЭР" in consignee["name"]
    assert consignee["inn"] == "7608008775"
    assert consignee["ogrn"] == "1027601050729"
    assert "менделеева" in consignee["address"].casefold()
    assert forwarder["inn"] == "7813242538"
    assert "40702810432130003742" not in str(forwarder)
    assert "АЛЬФА" not in str(forwarder).upper()
    assert shipment["doc.city"] == "г. Санкт-Петербург"
    assert "Санкт-Петербург" in shipment["doc.route"]
    assert "Переславль" in shipment["doc.route"]
    assert "Шкиперский" in shipment["load.address"]
    assert shipment["load.date_from"] == "2026-11-18"
    assert shipment["load.time_from"] == "11:00"
    assert shipment["load.time_to"] == "17:00"
    assert "Менделеева" in shipment["unload.address"]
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
    assert "Альфа" in warnings or "альфа" in warnings.lower()
    assert "НДС 18%" in warnings
    assert "обед" in warnings
    assert "до" in warnings
    assert "ОГРН" in warnings
    assert "КПП" in warnings


def test_order_text_xlsx_and_blank_pdf(tmp_path):
    text = """
Заказчик: ООО "Нордвестлаб", Юр. адрес: 199106, г. Санкт-Петербург, ул. Пример, д. 1, ИНН 7801698277, КПП 780101001
Грузополучатель: ООО «ПолиЭР» Адрес: 152023, г. Переславль-Залесский, пл. Менделеева, д. 2Р, ИНН 7608008775, ОГРН 1027601050729
Адрес погрузки: Санкт-Петербург, Шкиперский проток 14 к. 8
Дата/время погрузки: 18.11.26 с 11-17 обед 13-14
Вес/объем: 280 кг / 3 м.куб.
НДС 18%
Расчётный счёт 40702810432130003742, БИК 044030786, АЛЬФА-БАНК
"""
    parsed = parse_order_text(text)
    assert parsed["parties"]["client"]["inn"] == "7801698277"
    assert parsed["parties"]["consignee"]["ogrn"] == "1027601050729"
    assert parsed["shipment"]["cargo.weight_gross_kg"] == 280
    assert parsed["shipment"]["load.time_from"] == "11:00"
    joined = "\n".join(parsed["warnings"])
    assert "НДС 18%" in joined
    assert "Альфа" in joined
    assert "40702810432130003742" not in str(parsed["parties"])

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "ПЭ (клиент ТЭ)"
    sheet["A4"] = datetime(2026, 11, 17)
    sheet["D4"] = "г. Санкт-Петербург"
    sheet["A5"] = "Заказчик"
    sheet["B5"] = 'ООО "Нордвестлаб", ИНН 7801698277, КПП 780101001, адрес 199106, г. Санкт-Петербург'
    sheet["A6"] = "Грузоотправитель"
    sheet["A7"] = "Адрес погрузки"
    sheet["B7"] = "Шкиперский проток 14 к. 8"
    path = tmp_path / "order.xlsx"
    workbook.save(path)
    workbook.close()
    from_xlsx = parse_order_file(str(path))
    assert from_xlsx["order_date"] == "2026-11-17"
    assert from_xlsx["parties"]["client"]["kpp"] == "780101001"
    assert "Шкиперский" in from_xlsx["shipment"]["load.address"]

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
    assert set(by_inn) == {"500119477193", "9714056559"}
    ip = by_inn["500119477193"]
    ooo = by_inn["9714056559"]
    assert "Кардашова" in ip["name"]
    assert ip["ogrn"] == "324508100116916"
    assert ip["bank_account"] == "40802810638000397859"
    assert ip["bank_bik"] == "044525225"
    assert ip["bank_corr"] == "30101810400000000225"
    assert "Сбербанк" in ip["bank_name"]
    assert "Химки" in ip["address"]
    assert ip["ati_code"] == "8819323"
    assert ip["signatory_position"] == "Индивидуальный предприниматель"
    assert ooo["kpp"] == "771401001"
    assert ooo["ogrn"] == "1247700547401"
    assert ooo["address"].startswith("125167")
    assert "Кардашова" in ooo["signatory_fio"]
    assert parsed["selected_inn"] == "500119477193"
    assert any("ОРГНИП" in item for item in parsed["warnings"])
    chosen = choose_entity(parsed)
    assert chosen["inn"] == "500119477193"
    assert chosen["edo_id"] == EDO
    other = choose_entity(parsed, inn="9714056559")
    assert other["inn"] == "9714056559"
    assert other["edo_id"] == ""


def test_driver_text_and_scan_pdf(tmp_path):
    parsed = parse_driver_text(DRIVER_TEXT)
    driver = parsed["driver"]
    assert driver["last_name"] == "Морозов"
    assert driver["first_name"] == "Андрей"
    assert driver["middle_name"] == "Викторович"
    assert driver["phone"] == "8-915-824-62-75"
    assert driver["birth_date"] == "1988-04-12"
    assert driver["passport_series"] == "2421"
    assert driver["passport_number"] == "078677"
    assert driver["passport_issued_by"] == "УМВД России по Ивановской области"
    assert driver["passport_issued_date"] == "2022-03-14"
    assert driver["passport_dept_code"] == "370-002"
    assert driver["license_series"] == "3701"
    assert driver["license_number"] == "123456"
    assert driver["license_date"] == "2015-05-20"
    assert driver["make"] == "Peugeot Boxer"
    assert driver["plate"] == "В589РУ37"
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
    assert prepared["driver_match"]["key"] == "Морозов А.В. В589РУ37"
    missing_keys = {item["key"] for item in prepared["missing"]["pe1"]["fields"]}
    assert {"contract.number", "contract.date", "client.signatory_fio", "cargo.weight_net_kg"} <= missing_keys
    assert any(item["key"] == "vehicle.ownership" for item in prepared["missing"]["etrn"]["fields"])

    parties = prepared["directory"]["counterparties"]
    inns = [item.get("inn") for item in parties]
    assert inns.count("7801698277") == 1
    assert inns.count("7608008775") == 1
    assert inns.count("500119477193") == 1
    forwarder = next(item for item in parties if item.get("inn") == "7813242538")
    assert forwarder["bank_account"] == "40702810703500029162"
    assert "Точка" in forwarder["bank_name"]
    assert forwarder["edo_id"].startswith("2BM-7813242538")
    assert "40702810432130003742" not in str(parties)
    nord = next(item for item in parties if item.get("inn") == "7801698277")
    assert "Иван" in nord["contact_person"]
    assert any("склад" in item.lower() for item in prepared["warnings"])

    again = prepare(payload, prepared["directory"])
    assert [item.get("inn") for item in again["directory"]["counterparties"]].count("7801698277") == 1
    assert again["matches"]["client"]["status"] == "found"
    assert again["driver_match"]["status"] == "found"

    seeded = {
        "counterparties": [{
            "short_name": "Кардашова",
            "name": "ИП Кардашова Маргарита Александровна",
            "inn": "500119477193",
            "edo_id": "2BM-KEEP",
            "bank_account": "40802810638000397859",
            "phone": "8-900-000-00-00",
        }],
        "drivers": [],
    }
    incoming = {
        "doc_number": "1",
        "parties": {"carrier": {"name": "ИП Кардашова", "inn": "500119477193", "phone": "8-901-111-11-11", "edo_id": EDO}},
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
    assert workbook["1. Поручение"]["E1"].value == 4424075
    assert workbook["Договор-заявка ТЭ"]["A27"].value == 15000
    inns = {str(row[4]) for row in workbook["Контрагенты"].iter_rows(min_row=2, max_col=5, values_only=True)}
    assert "7801698277" in inns and "500119477193" in inns
    driver_keys = {row[0] for row in workbook["Водители_и_ТС"].iter_rows(min_row=2, max_col=1, values_only=True)}
    assert "Морозов А.В. В589РУ37" in driver_keys
    workbook.close()

    cached = load_workbook(io.BytesIO(blob), data_only=True)
    data_only = cached["ДАННЫЕ"]
    assert _value(data_only, "client.name") == 'ООО "Нордвестлаб"'
    assert _value(data_only, "client.inn") == "7801698277"
    assert _value(data_only, "consignee.inn") == "7608008775"
    assert _value(data_only, "carrier.inn") == "500119477193"
    assert _value(data_only, "carrier.edo_id") == EDO
    assert _value(data_only, "forwarder.bank_account") == "40702810703500029162"
    assert _value(data_only, "driver.last_name") == "Морозов"
    assert _value(data_only, "vehicle.plate") == "В589РУ37"
    assert _value(data_only, "cargo.weight_gross_kg") == 280
    assert _value(data_only, "load.lat") in (None, "")
    assert _value(data_only, "cargo.value_rub") in (None, "")
    cached.close()

    path = tmp_path / "filled.xlsm"
    path.write_bytes(blob)
    card = excel_to_card(str(path))
    assert card.number == "4424075"
    assert str(card.date).startswith("2026-11-18")
    assert card.customer.inn == "7801698277"
    assert card.consignee.inn == "7608008775"
    assert card.consignee.ogrn == "1027601050729"
    assert card.carrier.inn == "500119477193"
    assert card.carrier.edo_id == EDO
    assert card.carrier.is_individual is True
    assert card.vehicle_plate == "В589РУ37"
    assert card.cargo_items[0].weight_gross == 280
    assert card.cargo_value is None
    assert card.load_lat is None
    xml = generate_pe1(card)
    assert "7801698277" in xml
    assert "7608008775" in xml
    assert "4424075" in xml
    assert "40702810432130003742" not in blob.decode("latin1", errors="ignore")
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
    assert order.json()["parties"]["client"]["inn"] == "7801698277"
    carrier = client.post(
        "/intake/parse/carrier",
        data={"edo_id": EDO},
        files={"file": ("card.pdf", CARRIER_PDF.read_bytes(), "application/pdf")},
    )
    assert carrier.status_code == 200
    assert carrier.json()["selected_inn"] == "500119477193"
    driver = client.post("/intake/parse/driver", data={"text": DRIVER_TEXT})
    assert driver.status_code == 200
    assert driver.json()["driver"]["plate"] == "В589РУ37"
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
    missing_keys = {item["key"] for item in review.json()["missing"]["pe1"]["fields"]}
    assert "contract.number" in missing_keys
    assert "client.signatory_fio" in missing_keys
    assert "cargo.weight_net_kg" in missing_keys

    xlsm = client.post("/intake/xlsm", json=body)
    assert xlsm.status_code == 200
    assert "UFZ_4424075.xlsm" in xlsm.headers["content-disposition"]
    assert zipfile.ZipFile(io.BytesIO(xlsm.content)).read("xl/vbaProject.bin")
    stored = client.get("/intake/directory").json()
    assert any(item.get("inn") == "500119477193" for item in stored["counterparties"])

    xml = client.post("/intake/xml?document=pe1", json=body)
    assert xml.status_code == 400
    assert "contract.number" in xml.json()["detail"]
    assert "cargo.weight_net_kg" in xml.json()["detail"]
    etrn = client.post("/intake/xml?document=etrn", json=body)
    assert etrn.status_code == 400
    assert "Тип владения ТС" in etrn.json()["detail"]
    assert client.post("/intake/parse/order").status_code == 400


KIRILCHUK_TEXT = (
    "ИП Кирильчук Анатолий Анатольевич, ИНН 781007127551 Адрес: 196070, "
    "Санкт-Петербург, Московский пр., д. 165, кв. 102, тел. (812) 387-81-40"
)
MH_EDO = "2MH019FF0CCC9A1743185401B488C4AAF7A"
SPRINTER_TEXT = """
MERCEDES SPRINTER 213 CDI
О590ТА98
Кирильчук Анатолий Анатольевич
Серия 4017 номер 928962 выдан ТП #50 отдела УФМС России по Санкт-Петербургу и Ленинградской области в Московском районе г.Санкт-Петербурга
Код подразделения 780-050
в/у 99 21 208254
+79052679891
"""
OLD_UFZ = FIXTURES / "old_ufz_4424092.xlsm"
ORDER2_XLS = FIXTURES / "client_order_2.xls"
DRIVER_KARDASHOV_PDF = FIXTURES / "driver_kardashov.pdf"
PAPER_CONTRACT = FIXTURES / "dogovor_zayavka_TE_4424098.pdf"


def test_kirilchuk_single_line_carrier_and_mh_edo():
    parsed = parse_carrier_text(KIRILCHUK_TEXT, edo_id=MH_EDO)
    assert parsed["selected_inn"] == "781007127551"
    assert len(parsed["entities"]) == 1
    entity = parsed["entities"][0]
    assert entity["name"] == "ИП Кирильчук Анатолий Анатольевич"
    assert entity["inn"] == "781007127551"
    assert entity["address"] == "196070, Санкт-Петербург, Московский пр., д. 165, кв. 102"
    assert entity["phone"] == "(812) 387-81-40"
    assert entity["edo_id"] == MH_EDO
    chosen = choose_entity(parsed)
    assert chosen["edo_id"] == MH_EDO
    assert chosen["inn"] == "781007127551"

    prepared = prepare(
        {"parties": {"carrier": chosen}, "driver": {}, "shipment": {}},
        load_directory(),
    )
    assert prepared["matches"]["carrier"]["status"] == "found"
    assert prepared["parties"]["carrier"]["short_name"] == "ИП Кирильчук А.А."
    assert prepared["parties"]["carrier"]["edo_id"] == MH_EDO


def test_unlabeled_sprinter_driver_block():
    parsed = parse_driver_text(SPRINTER_TEXT)
    driver = parsed["driver"]
    assert driver["last_name"] == "Кирильчук"
    assert driver["first_name"] == "Анатолий"
    assert driver["middle_name"] == "Анатольевич"
    assert driver["passport_series"] == "4017"
    assert driver["passport_number"] == "928962"
    assert driver["passport_dept_code"] == "780-050"
    assert "УФМС" in driver["passport_issued_by"]
    assert driver["license_series"] == "9921"
    assert driver["license_number"] == "208254"
    assert driver["phone"] == "+79052679891"
    assert driver["make"] == "MERCEDES SPRINTER 213 CDI"
    assert driver["plate"] == "О590ТА98"


def test_legacy_ufz_4424092_parses_order_fields():
    parsed = parse_order_file(str(OLD_UFZ))
    assert parsed["order_number"] == "4424092"
    assert parsed["order_date"] == "2026-11-30"
    assert parsed["client_rate"] == 51361
    client = parsed["parties"]["client"]
    assert client["inn"] == "7802581497"
    assert client["kpp"] == "780201001"
    assert "АКЦЕНТ" in client["name"]
    assert parsed["parties"]["shipper"]["inn"] == "7802581497"
    assert parsed["parties"]["consignee"]["inn"] == "7805291330"
    shipment = parsed["shipment"]
    assert "Петербург" in shipment["doc.route"]
    assert "Сампсониевский" in shipment["load.address"]
    assert "Двинская" in shipment["unload.address"]
    assert shipment["load.date_from"] == "2026-11-30"
    assert shipment["load.time_from"] == "09:00"
    assert shipment["load.time_to"] == "18:00"
    assert shipment["unload.date_from"] == "2026-11-30"
    assert shipment["unload.time_from"] == "09:00"
    assert shipment["unload.time_to"] == "18:00"
    assert shipment["cargo.name"] == "календари трио 1450 шт"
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
        "client.inn": "7801697467",
        "forwarder.name": 'ООО "Тройка Экспедишн"',
        "forwarder.inn": "7813242538",
        "shipper.name": "ООО Клиент",
        "shipper.inn": "7801697467",
        "consignee.name": "ООО Получатель",
        "consignee.inn": "5029009397",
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
    assert parsed["parties"]["client"]["inn"] == "7801697467"
    assert parsed["parties"]["shipper"]["inn"] == "7801697467"
    assert parsed["parties"]["consignee"]["inn"] == "5029009397"
    assert parsed["shipment"]["doc.route"] == "Склад А - Склад Б"
    assert parsed["shipment"]["load.date_from"] == "2026-12-04"
    assert parsed["shipment"]["load.time_from"] == "09:00"
    assert parsed["shipment"]["cargo.name"] == "коробки"
    assert parsed["client_rate"] == 1500


def test_driver_kardashov_pdf_parses_every_field():
    parsed = parse_driver_file(str(DRIVER_KARDASHOV_PDF))
    driver = parsed["driver"]
    assert driver["last_name"] == "Кардашов"
    assert driver["first_name"] == "Дмитрий"
    assert driver["middle_name"] == "Олегович"
    assert driver["phone"] == "+7 988 088 81 28"
    assert driver["birth_date"] == "1993-06-29"
    assert driver["passport_series"] == "0713"
    assert driver["passport_number"] == "786018"
    assert driver["passport_issued_date"] == "2013-07-20"
    assert driver["passport_issued_by"] == "ОУФМС России по Ставропольскому краю в Кировском районе"
    assert "Балашиха" in driver["registration"]
    assert "Майкла Лунна" in driver["registration"]
    assert driver["license_series"] == "9914"
    assert driver["license_number"] == "846755"
    assert driver["make"] == "ГАЗ"
    assert driver["owner_name"] == "Кардашова Маргарита Александровна"
    assert driver["plate"] == "О614ВК550"
    assert driver["sts"] == "99 72 953397"


def test_second_live_files_review_xlsm_and_pe1_xml(client):
    page = client.get("/intake")
    assert page.status_code == 200
    assert "Идентификатор ЭДО (2BM-..., 2MH...)" in page.text
    assert ".xlsm или PDF" in page.text
    assert 'id="download-status"' in page.text

    order = client.post(
        "/intake/parse/order",
        files={"file": ("client_order_2.xls", ORDER2_XLS.read_bytes(), "application/vnd.ms-excel")},
    )
    assert order.status_code == 200
    order_body = order.json()
    assert order_body["order_number"] == "4635948"
    assert order_body["parties"]["client"]["inn"] == "7801697467"
    assert order_body["parties"]["shipper"]["inn"] == "7801697467"
    assert order_body["parties"]["consignee"]["inn"] == "5029009397"
    assert order_body["parties"]["consignee"]["kpp"] == "502901001"
    assert order_body["shipment"]["load.time_from"] == "16:00"
    assert order_body["shipment"]["load.time_to"] == "17:00"

    carrier = client.post(
        "/intake/parse/carrier",
        data={"edo_id": EDO},
        files={"file": ("card.pdf", CARRIER_PDF.read_bytes(), "application/pdf")},
    )
    assert carrier.status_code == 200
    assert carrier.json()["selected_inn"] == "500119477193"

    driver = client.post(
        "/intake/parse/driver",
        files={"file": ("driver.pdf", DRIVER_KARDASHOV_PDF.read_bytes(), "application/pdf")},
    )
    assert driver.status_code == 200
    assert driver.json()["driver"]["plate"] == "О614ВК550"
    assert driver.json()["driver"]["make"] == "ГАЗ"
    assert driver.json()["driver"]["phone"] == "+7 988 088 81 28"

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
    body["shipment"]["cargo.weight_net_kg"] = 400
    body["parties"]["client"]["signatory_fio"] = "Иванов Иван Иванович"
    review = client.post("/intake/review", json=body)
    assert review.status_code == 200
    reviewed = review.json()
    assert reviewed["missing"]["pe1"]["fields"] == []
    assert reviewed["parties"]["consignee"]["inn"] == "5029009397"
    assert reviewed["driver"]["last_name"] == "Кардашов"
    assert reviewed["driver"]["plate"] == "О614ВК550"
    assert reviewed["matches"]["carrier"]["status"] == "new"

    xlsm = client.post("/intake/xlsm", json=body)
    assert xlsm.status_code == 200
    assert "UFZ_4635948.xlsm" in xlsm.headers["content-disposition"]
    assert zipfile.ZipFile(io.BytesIO(xlsm.content)).read("xl/vbaProject.bin")

    xml = client.post("/intake/xml?document=pe1", json=body)
    assert xml.status_code == 200, xml.text
    assert "xml" in xml.headers["content-type"]
    text = xml.content.decode("utf-8")
    assert text.lstrip().startswith("<?xml")
    assert "7801697467" in text
    assert "5029009397" in text
    assert "4635948" in text
    assert "<Файл" in text


def test_print_sheets_fill_driver_and_carrier(client):
    paper = "\n".join(page.extract_text() or "" for page in PdfReader(str(PAPER_CONTRACT)).pages)
    assert "500119477193" in paper
    assert "324508100116916" in paper
    assert "О614ВК550" in paper
    assert "0713" in paper and "786018" in paper

    order = client.post(
        "/intake/parse/order",
        files={"file": ("client_order_2.xls", ORDER2_XLS.read_bytes(), "application/vnd.ms-excel")},
    ).json()
    carrier = client.post(
        "/intake/parse/carrier",
        data={"edo_id": EDO},
        files={"file": ("card.pdf", CARRIER_PDF.read_bytes(), "application/pdf")},
    ).json()
    driver = client.post(
        "/intake/parse/driver",
        files={"file": ("driver.pdf", DRIVER_KARDASHOV_PDF.read_bytes(), "application/pdf")},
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
    passport = (
        "серия 0713 номер 786018 выдан ОУФМС России по Ставропольскому краю "
        "в Кировском районе 20.07.2013, к/п ; в/у: 99 14 846755"
    )
    assert order_sheet["B34"].value == "ГАЗ гос.№: О614ВК550"
    assert order_sheet["B35"].value == "Кардашов Дмитрий Олегович"
    assert order_sheet["B36"].value == passport
    # B36:D37 is one merged passport cell, so row 37 has no value of its own.
    # The phone sits on B38, next to the «Телефон:» label.
    assert "B36:D37" in {str(item) for item in order_formulas.merged_cells.ranges}
    assert order_sheet["B38"].value == "+7 988 088 81 28"
    assert order_formulas["B36"].value == "=G37"
    assert order_formulas["G38"].value == '=IF(ДАННЫЕ!$C$145="","",ДАННЫЕ!$C$145)'
    assert "в/у:" in order_formulas["G37"].value

    contract = cached["Договор-заявка ТЭ"]
    contract_formulas = formulas["Договор-заявка ТЭ"]
    requisites = (
        "ИП КАРДАШОВА МАРГАРИТА АЛЕКСАНДРОВНА; ИНН: 500119477193; "
        "ОГРНИП: 324508100116916; Адрес: 141406, Московская обл., г. Химки, "
        "ул. Совхозная, д. 13, кв. 240"
    )
    assert contract["D5"].value == requisites
    assert "D5:D6" in {str(item) for item in contract_formulas.merged_cells.ranges}
    assert contract_formulas["D5"].value.startswith('=IF(ДАННЫЕ!$C$130="","",UPPER(ДАННЫЕ!$C$130)')
    assert contract["B31"].value == "ГАЗ гос.№: О614ВК550"
    assert contract["B32"].value == "Кардашов Дмитрий Олегович"
    assert contract["B33"].value == passport
    assert contract["B35"].value == "+7 988 088 81 28"
    assert contract["A27"].value == 8000
    assert cached["Договор-заявка ИПК"]["D5"].value == requisites
    assert "500119477193" in cached["4. ТН стр.1-2"]["B50"].value
    assert cached["3. Доверенность"]["A14"].value == "ФИО: Кардашов Дмитрий Олегович"
    assert order_formulas["C4"].value == '=IF(ДАННЫЕ!$C$17="","",ДАННЫЕ!$C$17)'
    assert order_formulas["D4"].value == '=IF(ДАННЫЕ!$C$18="","",ДАННЫЕ!$C$18)'
    assert order_formulas["B4"].value == '=IF(ДАННЫЕ!$C$170="","",ДАННЫЕ!$C$170&" №/от")'
    cached.close()
    formulas.close()


def _payload(order, carrier, driver) -> dict:
    return {
        "doc_number": "4424075",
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
