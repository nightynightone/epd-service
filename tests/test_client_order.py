"""Client order page: text → review → Excel → intake, and the ПЭ draft."""

import json
import os
import re
import zipfile
from pathlib import Path
from urllib.parse import unquote
from xml.sax.saxutils import escape

import pytest
from fastapi.testclient import TestClient

from epd_service.api.main import app, shipments
from epd_service.intake.client_order import forwarder_party
from epd_service.intake.directory import load_directory


def _use_directory_company(monkeypatch):
    """Point the profile at the directory row the seed already has. The inn is not written here."""
    record = next(
        item for item in load_directory()["counterparties"]
        if "образец-экспедитор" in (item.get("short_name") or "").casefold()
    )
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps({"inn": record["inn"]}, ensure_ascii=False))
    return record

ORDER_TEXT = """
Номер заявки: КЛ-100
Дата документа: 04.12.2026
Заказчик: ООО "Образец-заказчик", ИНН 0000000025, КПП 000000002, Адрес: 000000, г. Примерск, ул. Образцовая, д. 1, тел. +7-000-000-00-25
Экспедитор: ООО «Чужой», ИНН 0000000096
Грузоотправитель: ООО "Образец-заказчик", ИНН 0000000025, КПП 000000002, Адрес: 000000, г. Примерск, склад, ул. Образцовая, д. 1
Контакт ГО: Образцов Николай
Телефон ГО: +7-000-000-00-26
Грузополучатель: ООО «Образец-получатель», ИНН 0000000032, КПП 000000003, ОГРН 0000000000001, Адрес: 000002, г. Образцов, ул. Учебная, д. 2
Адрес погрузки: г. Примерск, ул. Образцовая, д. 8
Адрес разгрузки: г. Образцов, ул. Учебная, д. 2
Дата/время погрузки: 04.12.2026 с 16:00 до 17:00
Дата/время разгрузки: 07.12.2026 с 10:00 до 16:00
Груз: оборудование
Вес/объем: 200 кг / 2 м.куб.
Габариты: 130*80*170 см
Мест: 1
Упаковка: паллет
Особые условия: выгрузка по времени
Маршрут: г. Примерск — г. Образцов
Договор ТЭО: ТЕО-100 от 01.12.2026
Подписант заказчика: Образцов Артём Учебнович
Вес нетто: 180 кг
"""

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@pytest.fixture()
def client(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    shipments.clear()
    with TestClient(app) as test_client:
        from tests.session_login import login_work
        login_work(test_client, monkeypatch)
        yield test_client
    shipments.clear()


def test_text_review_excel_round_trip(client, monkeypatch):
    record = _use_directory_company(monkeypatch)
    parsed = client.post("/client/parse", data={"text": ORDER_TEXT})
    assert parsed.status_code == 200
    review = parsed.json()
    forwarder = forwarder_party()
    assert forwarder["inn"] == record["inn"]
    assert review["order_number"] == "КЛ-100"
    assert review["order_date"] == "2026-12-04"
    assert review["parties"]["client"]["inn"] == "0000000025"
    assert review["parties"]["client"]["kpp"] == "000000002"
    assert review["parties"]["client"]["phone"]
    assert "Образцовая" in review["parties"]["client"]["address"]
    assert review["parties"]["shipper"]["phone"]
    assert "Николай" in review["parties"]["shipper"]["contact_person"]
    assert review["parties"]["consignee"]["inn"] == "0000000032"
    assert review["parties"]["consignee"]["ogrn"] == "0000000000001"
    assert review["parties"]["forwarder"]["inn"] == forwarder["inn"]
    assert review["parties"]["forwarder"]["inn"] != "0000000096"
    assert review["parties"]["forwarder"]["name"] == forwarder["name"]
    assert any("профиля компании" in item for item in review["warnings"])
    shipment = review["shipment"]
    assert "Образцовая" in shipment["load.address"]
    assert shipment["load.date_from"] == "2026-12-04"
    assert shipment["load.time_from"] == "16:00"
    assert shipment["load.time_to"] == "17:00"
    assert shipment["unload.date_from"] == "2026-12-07"
    assert shipment["unload.time_from"] == "10:00"
    assert shipment["cargo.name"] == "оборудование"
    assert shipment["cargo.weight_gross_kg"] == 200
    assert shipment["cargo.volume_m3"] == 2
    assert shipment["cargo.places"] == 1
    assert "паллет" in shipment["cargo.packaging"]
    assert shipment["cargo.dimensions"] == "130*80*170 см"
    assert shipment["cargo.special_conditions"] == "выгрузка по времени"
    assert "Образцов" in shipment["doc.route"]
    pe1_gap = review["missing"]["pe1"]["fields"]
    assert "cargo.name" not in {item["key"] for item in pe1_gap}
    assert "vehicle.kind" in {item["key"] for item in pe1_gap}

    review["shipment"]["cargo.special_conditions"] = "выгрузка по времени, пропуск на склад"
    excel = client.post("/client/excel", json=review)
    assert excel.status_code == 200
    assert "spreadsheetml" in excel.headers["content-type"]
    assert "КЛ-100" in unquote(excel.headers["content-disposition"])

    again = client.post(
        "/intake/parse/order",
        files={"file": ("Заявка-КЛ-100.xlsx", excel.content, XLSX)},
    )
    assert again.status_code == 200
    restored = again.json()
    assert restored["order_number"] == "КЛ-100"
    assert restored["order_date"] == "2026-12-04"
    assert restored["parties"]["client"]["inn"] == review["parties"]["client"]["inn"]
    assert restored["parties"]["client"]["name"] == review["parties"]["client"]["name"]
    assert restored["parties"]["client"]["kpp"] == "000000002"
    assert restored["parties"]["client"]["address"] == review["parties"]["client"]["address"]
    assert restored["parties"]["client"]["phone"] == review["parties"]["client"]["phone"]
    assert restored["parties"]["shipper"]["phone"] == review["parties"]["shipper"]["phone"]
    assert restored["parties"]["shipper"]["inn"] == review["parties"]["shipper"]["inn"]
    assert restored["parties"]["shipper"]["address"] == review["parties"]["shipper"]["address"]
    assert restored["parties"]["shipper"]["contact_person"] == review["parties"]["shipper"]["contact_person"]
    assert restored["parties"]["consignee"]["inn"] == "0000000032"
    assert restored["parties"]["consignee"]["ogrn"] == "0000000000001"
    assert restored["parties"]["forwarder"]["inn"] == forwarder["inn"]
    assert restored["parties"]["forwarder"]["kpp"] == forwarder["kpp"]
    assert restored["parties"]["forwarder"]["name"] == forwarder["name"]
    assert restored["parties"]["forwarder"]["address"] == forwarder["address"]
    got = restored["shipment"]
    assert got["load.address"] == shipment["load.address"]
    assert got["load.date_from"] == "2026-12-04"
    assert got["load.time_from"] == "16:00"
    assert got["load.time_to"] == "17:00"
    assert got["unload.address"] == shipment["unload.address"]
    assert got["unload.date_from"] == "2026-12-07"
    assert got["unload.time_from"] == "10:00"
    assert got["unload.time_to"] == "16:00"
    assert got["cargo.name"] == "оборудование"
    assert got["cargo.weight_gross_kg"] == 200
    assert got["cargo.volume_m3"] == 2
    assert got["cargo.places"] == 1
    assert got["cargo.packaging"] == shipment["cargo.packaging"]
    assert got["cargo.dimensions"] == "130*80*170 см"
    assert got["cargo.special_conditions"] == "выгрузка по времени, пропуск на склад"
    assert got["doc.route"] == shipment["doc.route"]
    assert "0000000096" not in str(restored["parties"]["forwarder"])


def test_client_xml_ok_and_missing(client, monkeypatch):
    _use_directory_company(monkeypatch)
    parsed = client.post("/client/parse", data={"text": ORDER_TEXT})
    review = parsed.json()
    pe1_missing = review["missing"]["pe1"]["fields"]
    assert pe1_missing
    assert "cargo.name" not in {item["key"] for item in pe1_missing}
    assert "vehicle.kind" in {item["key"] for item in pe1_missing}

    xml = client.post("/client/xml", json=review)
    assert xml.status_code == 400
    detail = xml.json()["detail"]
    assert "Не заполнены обязательные поля" in detail
    assert "карточка рейса (/intake)" in detail
    assert "0000000000" not in detail
    assert "000000000" not in detail
    assert shipments == {}
    store = os.environ["EPD_DIRECTORY_PATH"]
    assert not os.path.exists(store)

    broken = {
        "order_number": review["order_number"],
        "order_date": review["order_date"],
        "parties": review["parties"],
        "shipment": dict(review["shipment"]),
    }
    broken["shipment"]["cargo.name"] = ""
    refused = client.post("/client/xml", json=broken)
    assert refused.status_code == 400
    detail = refused.json()["detail"]
    assert "Груз → Наименование груза" in detail
    assert "заявка (/client)" in detail
    assert "карточка рейса (/intake)" in detail
    assert "cargo.name" not in detail
    assert "Не заполнены обязательные поля" in detail

    empty = client.post("/client/xml", json={})
    assert empty.status_code == 400
    empty_detail = empty.json()["detail"]
    assert "Заказчик → ИНН" in empty_detail
    assert "Груз → Наименование груза" in empty_detail
    assert "client.inn" not in empty_detail
    assert "forwarder.inn" not in empty_detail
    assert "forwarder.name" not in empty_detail
    assert not os.path.exists(store)


def test_sample_workbook_is_labelled_example(client):
    response = client.get("/client/sample")
    assert response.status_code == 200
    from openpyxl import load_workbook
    from io import BytesIO

    workbook = load_workbook(BytesIO(response.content), data_only=True)
    assert workbook.sheetnames == ["Заявка", "ДАННЫЕ"]
    human = "\n".join(
        str(cell)
        for row in workbook["Заявка"].iter_rows(values_only=True)
        for cell in row
        if cell
    )
    assert "ОБРАЗЕЦ" in human
    assert "ПРИМЕР" in human
    data = workbook["ДАННЫЕ"]
    found = {}
    for row in data.iter_rows(values_only=True):
        if row and row[0]:
            found[str(row[0])] = row[2] if len(row) > 2 else None
    assert str(found["meta.schema"]).startswith("EPD-SHEET")
    assert found["client.inn"] == "ПРИМЕР"
    assert found["client.kpp"] == "ПРИМЕР"
    assert found["forwarder.inn"] == "ПРИМЕР"
    assert "2BM-" not in response.content.decode("latin1", errors="ignore")
    workbook.close()


def test_client_page_and_forwarder(client):
    page = client.get("/client")
    assert page.status_code == 200
    assert "Вставьте текст заявки" in page.text
    assert "Скачайте Excel и отправьте его экспедитору" in page.text
    assert "В Контур.Диадок загрузите этот XML" in page.text
    assert "2BM-" not in page.text
    assert "Вводить их не нужно" not in page.text
    assert 'id="forwarder-card"' not in page.text
    assert 'href="/client/sample"' in page.text
    assert client.get("/client/").status_code == 200
    listed = client.get("/client/forwarder").json()
    assert listed["found"] is False
    assert not listed["party"].get("name")
    assert "inn" not in listed["party"]
    assert "bank_account" not in listed["party"]
    assert "2BM-" not in str(listed)


def test_docx_upload_uses_order_parser(client, tmp_path):
    path = tmp_path / "order.docx"
    lines = [
        "Заказчик: ООО \"Образец-заказчик\", ИНН 0000000025, КПП 000000002",
        "Грузополучатель: ООО «Образец-получатель», ИНН 0000000032, КПП 000000003",
        "Адрес погрузки: г. Примерск, ул. Образцовая, д. 8",
        "Адрес разгрузки: г. Образцов, ул. Учебная, д. 2",
        "Груз: оборудование",
        "Номер заявки: ДОК-1",
        "Дата документа: 04.12.2026",
    ]
    body = "".join(
        f"<w:p><w:r><w:t>{escape(line)}</w:t></w:r></w:p>" for line in lines
    )
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body}</w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", document)
    response = client.post(
        "/client/parse",
        files={"file": ("order.docx", path.read_bytes(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
    )
    assert response.status_code == 200
    payload = response.json()
    assert payload["parties"]["client"]["inn"] == "0000000025"
    assert payload["order_number"] == "ДОК-1"
    assert not payload["parties"]["forwarder"].get("inn")
    assert any("Профиль компании не задан" in item for item in payload["warnings"])


def test_client_sources_do_not_invent_tax_ids():
    root = Path(__file__).resolve().parents[1]
    for relative in (
        "epd_service/intake/client_order.py",
        "epd_service/api/client.py",
        "client.html",
    ):
        source = (root / relative).read_text(encoding="utf-8")
        assert "2BM-" not in source
        assert not re.search(r"\b\d{10}\b", source)
        assert not re.search(r"\b\d{12}\b", source)
        assert not re.search(r"\b\d{9}\b", source)


def test_client_workbook_round_trip_to_intake_pe(client, monkeypatch):
    from io import BytesIO

    from openpyxl import load_workbook

    monkeypatch.delenv("EPD_COMPANY_PROFILE", raising=False)
    text = (
        ORDER_TEXT.replace("0000000025", "9696000254").replace("000000002", "969602001")
        .replace("0000000032", "9696000328").replace("000000003,", "969603001,")
        .replace("ОГРН 0000000000001, ", "")
        .replace("ООО «Чужой», ИНН 0000000096", "ООО «Образец-экспедитор», ИНН/КПП: 9696000180/969601001, ЭДО-id: 2BM-9696000180-TEST")
        .replace("Габариты:", "Габариты груза:")
        .replace("Договор ТЭО: ТЕО-100 от", "Основание — договор ТЭО № ТЕО-100 от")
        + "\nКонтакт склада: Образцов Иван, +7-000-000-00-27"
    )
    parsed = client.post("/client/parse", data={"text": text})
    assert parsed.status_code == 200, parsed.text
    order = parsed.json()
    assert order["parties"]["forwarder"]["edo_id"] == "2BM-9696000180-TEST"
    assert order["parties"]["consignee"]["contact_person"] == "Образцов Иван"
    assert order["parties"]["consignee"]["phone"] == "+7-000-000-00-27"
    assert order["shipment"]["contract.number"] == "ТЕО-100"
    assert order["shipment"]["contract.date"] == "2026-12-01"
    assert order["shipment"]["cargo.dimensions"] == "130*80*170 см"
    order["shipment"].update({
        "vehicle.kind": "1", "contract.name": "Договор транспортной экспедиции",
        "cargo.marking": "Отсутствует", "cargo.origin_country": "643",
        "cargo.origin_country_name": "Россия", "address.country_code": "643",
        "address.country_name": "Россия", "doc.cargo_docs": "0",
        "roles.notify_on_arrival": "0", "cargo.transport_sign": "0",
        "cargo.dangerous": "0", "cargo.restricted": "0", "cargo.state_system": "0",
        "cargo.has_packaging": "0", "cargo.has_hs_code": "0", "signer.authority": "1",
    })
    order["parties"]["forwarder"].update({
        "address": "г. Образцов, ул. Учебная, д. 4",
        "phone": "+7-000-000-00-28",
        "signatory_fio": "Образцов Пётр Учебнович",
        "signatory_position": "Генеральный директор",
        "signatory_basis": "Устав",
    })
    with TestClient(app) as guest:
        direct = guest.post("/client/xml", json=order)
    assert direct.status_code == 200, direct.text
    assert direct.headers["X-Xsd-Validation"] == "passed"

    excel = client.post("/client/excel", json=order)
    assert excel.status_code == 200, excel.text
    imported = client.post("/intake/parse/order", files={"file": ("order.xlsx", excel.content, XLSX)})
    assert imported.status_code == 200, imported.text
    trip = imported.json()
    assert trip["parties"]["forwarder"]["edo_id"] == order["parties"]["forwarder"]["edo_id"]
    assert trip["parties"]["consignee"]["phone"] == "+7-000-000-00-27"

    driver = client.post("/intake/parse/driver", data={"text": (
        "Образцов Дмитрий Учебнович, 01.02.1980 г.р.\n"
        "Прописан: г. Образцов, д. 5\n"
        "Телефон: +7-000-000-00-03\nГАЗ 3302\nА000АА03"
    )}).json()["driver"]
    assert driver["birth_date"] == "1980-02-01"
    assert driver["registration"] == "г. Образцов, д. 5"
    carrier = client.post("/intake/parse/carrier", data={
        "text": "ИП Образцов Пётр Учебнович на УСН\nИНН 969600018425",
    }).json()["entities"][0]
    assert carrier["name"] == "ИП Образцов Пётр Учебнович"
    assert carrier["vat_mode"] == "УСН"
    trip.update(doc_number=trip["order_number"], doc_date=trip["order_date"], driver=driver)
    trip["parties"]["carrier"] = carrier
    ufz = client.post("/intake/xlsm", json=trip)
    assert ufz.status_code == 200, ufz.text
    workbook = load_workbook(BytesIO(ufz.content), data_only=True)
    with_order = workbook["1. Поручение"]
    assert "Плательщик:" in with_order["A45"].value
    assert with_order["B38"].value == "+7-000-000-00-03"
    assert with_order["B40"].value == trip["parties"]["client"]["signatory_fio"]
    assert "Образцов Пётр" in workbook["Договор-заявка ИПК"]["D42"].value
    workbook.close()

    xml = client.post("/intake/xml?document=pe1", json=trip)
    assert xml.status_code == 200, xml.text
    assert xml.headers["X-Xsd-Validation"] == "passed"
    assert "2BM-9696000180-TEST" in xml.headers["Content-Disposition"]


def test_guest_gets_only_public_forwarder_and_blank_workbook(client, monkeypatch):
    from io import BytesIO

    from openpyxl import load_workbook

    profile = {
        "name": "ООО «Образец-экспедитор»",
        "inn": "9696000180",
        "kpp": "969601001",
        "address": "г. Образцов, ул. Учебная, д. 4",
        "edo_id": "2BM-9696000180-TEST",
        "phone": "+7-000-000-00-98",
        "email": "internal@example.test",
        "signatory_basis": "Внутренний документ",
    }
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(profile))
    visible = {key: profile[key] for key in ("name", "inn", "kpp", "address", "edo_id")}
    with TestClient(app) as guest:
        assert guest.get("/client/forwarder").json()["party"] == visible
        parsed = guest.post("/client/parse", data={"text": "Груз: оборудование"})
        assert parsed.status_code == 200
        assert parsed.json()["parties"]["forwarder"] == visible

        excel = guest.post("/client/excel", json={"parties": {}})
        assert excel.status_code == 200
        book = load_workbook(BytesIO(excel.content))
        fields = {row[0]: row[2] for row in book["ДАННЫЕ"].values}
        assert fields["forwarder.edo_id"] == visible["edo_id"]
        assert "forwarder.phone" not in fields
        book.close()

        blank = guest.get("/client/blank")
        assert blank.status_code == 200
        book = load_workbook(BytesIO(blank.content))
        assert book.sheetnames == ["ДАННЫЕ"]
        fields = {row[0]: row[2] for row in book.active.values}
        for key in ("client.signatory_fio", "contract.number", "contract.date",
                    "cargo.weight_net_kg", "consignee.kpp", "consignee.edo_id"):
            assert key in fields and fields[key] is None
        assert all(cell.data_type != "f" for row in book.active for cell in row)
        book.close()


def test_legacy_excel_header_reads_explicit_tax_and_edo_fields(tmp_path):
    from openpyxl import load_workbook

    from epd_service.intake.order_parser import parse_order_file

    path = tmp_path / "Заявка 55.xlsx"
    workbook = load_workbook(Path(__file__).parent / "fixtures" / "sample_client_order.xlsx")
    sheet = workbook.active
    for cell, value in {
        "A6": "Договор ТЭО № ОБР-5 от 24.05.2021",
        "C6": "КПП",
        "D6": "969601001",
        "A7": "ЭПД id",
        "B7": "2BM-9696000254-TEST",
        "C7": "ЭПД id",
        "D7": "2BM-9696000180-TEST",
        "C10": "ЭПД id грузополучателя",
        "D10": "2BM-0000000032-969603001-TEST",
    }.items():
        sheet[cell] = value
    workbook.save(path)
    workbook.close()

    order = parse_order_file(str(path))
    assert order["shipment"]["contract.number"] == "ОБР-5"
    assert order["shipment"]["contract.date"] == "2021-05-24"
    assert order["parties"]["client"]["edo_id"] == "2BM-9696000254-TEST"
    assert order["parties"]["forwarder"]["edo_id"] == "2BM-9696000180-TEST"
    assert order["parties"]["forwarder"]["kpp"] == "969601001"
    assert order["parties"]["consignee"]["edo_id"] == "2BM-0000000032-969603001-TEST"
    assert order["parties"]["consignee"]["kpp"] == "969603001"


def test_linear_light_theme_and_client_ui_hooks(client):
    css = client.get("/theme.css")
    assert css.status_code == 200
    assert "text/css" in css.headers.get("content-type", "")
    assert "--bg-canvas: #F7F8F9" in css.text
    assert "--accent: #2563EB" in css.text

    page = client.get("/client")
    assert page.status_code == 200
    html = page.text
    assert 'href="/theme.css"' in html
    assert "fonts.googleapis.com" not in html
    assert "cdn.tailwindcss.com" not in html
    assert "Авторизован" not in html
    for nav_href in ('href="/intake"', 'href="/excel"', 'href="/client"'):
        assert nav_href in html
    for hook in (
        'id="source-text"',
        'id="source-file"',
        'id="recognize"',
        'id="clear-form"',
        'id="fill-sample"',
        'id="copy-shipper"',
        'id="excel"',
        'id="xml"',
        'id="download-status"',
        'id="doc-ready"',
        'src="/feedback.js"',
        'src="/version.js"',
    ):
        assert hook in html, hook


def test_linear_light_theme_on_intake_and_excel_pages(client):
    intake = client.get("/intake")
    assert intake.status_code == 200
    ih = intake.text
    assert 'href="/theme.css"' in ih
    assert 'class="epd-linear page-intake"' in ih
    assert "fonts.googleapis.com" not in ih
    for hook in (
        'id="access"',
        'id="login-form"',
        'id="defaults-panel"',
        'id="order-file"',
        'id="order-text"',
        'id="carrier-file"',
        'id="driver-file"',
        'id="build"',
        'id="review"',
        'id="check-panel"',
        'id="xlsm"',
        'id="xml-pe1"',
        'id="xml-ezz"',
        'id="xml-etrn"',
        'src="/feedback.js"',
        'src="/version.js"',
    ):
        assert hook in ih, hook

    excel = client.get("/excel")
    assert excel.status_code == 200
    eh = excel.text
    assert 'href="/theme.css"' in eh
    assert 'class="epd-linear page-excel"' in eh
    assert "fonts.googleapis.com" not in eh
    for hook in (
        'id="access"',
        'id="access-note"',
        'id="form"',
        'id="file"',
        'id="file-label"',
        'id="file-name"',
        'id="btn"',
        'id="results"',
        'id="docs"',
        'id="download-all"',
        'src="/version.js"',
    ):
        assert hook in eh, hook


def test_ux_auth_key_vat_hint_defaults_confirm_and_excel_signers(client, monkeypatch):
    monkeypatch.setenv("EPD_AUTH_TOKEN", "test-key-123")
    bad = client.post("/login", data={"password": "wrong"})
    assert bad.status_code == 401
    assert "ключ" in bad.json()["detail"].lower()

    intake_html = client.get("/intake").text
    assert 'placeholder="Ключ доступа"' in intake_html
    assert "Пароль рабочего режима" not in intake_html
    assert "✓ Вход выполнен" in intake_html
    assert "входящий в ставку перевозчику" in intake_html
    assert 'id="merge-defaults"' in intake_html
    assert "Добавить по умолчанию" in intake_html
    assert 'id="defaults-confirm-box"' in intake_html
    assert "Согласен" in intake_html

    excel_html = client.get("/excel").text
    assert "ключ" in excel_html.lower()
    for hook in (
        'id="signers-panel"',
        'id="override-signer-fio"',
        'id="override-signer-position"',
        'id="override-client-signer-fio"',
        'id="apply-signers"',
    ):
        assert hook in excel_html, hook
