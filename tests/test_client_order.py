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
        if "образец" in (item.get("short_name") or "").casefold()
    )
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps({"inn": record["inn"]}, ensure_ascii=False))
    return record

ORDER_TEXT = """
Номер заявки: КЛ-100
Дата документа: 04.12.2026
Заказчик: ООО "Образец-заказчик", ИНН 0000000025, КПП 000000002, Адрес: 199106, г. Образцов, ул. Пример, д. 1, тел. +7 (812) 123-45-67
Экспедитор: ООО «Чужой», ИНН 0000000018
Грузоотправитель: ООО "Образец-заказчик", ИНН 0000000025, КПП 000000002, Адрес: 199106, г. Образцов, склад, ул. Пример, д. 1
Контакт ГО: Кладовщик Николай
Телефон ГО: +7 (812) 123-00-02
Грузополучатель: ООО «Образец-получатель», ИНН 0000000032, КПП 000000002, ОГРН 0000000000003, Адрес: 152023, г. Переславль-Залесский, пл. Учебная, д. 2Р
Адрес погрузки: Образцов, Образцовая проток 14 к. 8
Адрес разгрузки: 152023, г. Переславль-Залесский, пл. Учебная, д. 2Р
Дата/время погрузки: 04.12.2026 с 16:00 до 17:00
Дата/время разгрузки: 07.12.2026 с 10:00 до 16:00
Груз: оборудование
Вес/объем: 200 кг / 2 м.куб.
Габариты: 130*80*170 см
Мест: 1
Упаковка: паллет
Особые условия: выгрузка по времени
Маршрут: Образцов — Переславль-Залесский
Договор ТЭО: ТЕО-100 от 01.12.2026
Подписант заказчика: Иванов Иван Иванович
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
    assert "Пример" in review["parties"]["client"]["address"]
    assert review["parties"]["shipper"]["phone"]
    assert "Николай" in review["parties"]["shipper"]["contact_person"]
    assert review["parties"]["consignee"]["inn"] == "0000000032"
    assert review["parties"]["consignee"]["ogrn"] == "0000000000003"
    assert review["parties"]["forwarder"]["inn"] == forwarder["inn"]
    assert review["parties"]["forwarder"]["inn"] != "0000000018"
    assert review["parties"]["forwarder"]["name"] == forwarder["name"]
    assert any("профиля компании" in item for item in review["warnings"])
    assert not any("Образец-линия" in item for item in review["warnings"])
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
    assert "Переславль" in shipment["doc.route"]
    assert review["missing"]["pe1"]["fields"] == []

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
    assert restored["parties"]["consignee"]["ogrn"] == "0000000000003"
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
    assert "0000000018" not in str(restored["parties"]["forwarder"])


def test_client_xml_ok_and_missing(client, monkeypatch):
    _use_directory_company(monkeypatch)
    parsed = client.post("/client/parse", data={"text": ORDER_TEXT})
    review = parsed.json()
    assert review["missing"]["pe1"]["fields"] == []

    xml = client.post("/client/xml", json=review)
    assert xml.status_code == 200
    text = xml.content.decode("utf-8")
    assert text.startswith("<?xml")
    assert 'encoding="UTF-8"' in text
    assert "ON_POREXPKLT" in text
    assert 'ВесНетто="180"' in text
    assert 'ВесБрутто="200"' in text
    assert 'ВрДостГр="10:00-16:00+03:00"' in text
    assert "ТЕО-100" in text
    assert "Иванов" in text
    assert xml.headers["x-xsd-validation"] == "unavailable"
    assert "1110486" in text
    assert "5.01" in text
    assert "0000000025" in text
    assert forwarder_party()["inn"] in text
    assert "0000000000" not in text
    assert 'КПП="000000000"' not in text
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
    assert "cargo.name" in detail
    assert "Наименование груза" in detail
    assert "Не заполнены обязательные поля" in detail

    empty = client.post("/client/xml", json={})
    assert empty.status_code == 400
    empty_detail = empty.json()["detail"]
    assert "client.inn" in empty_detail
    assert "cargo.name" in empty_detail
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
    assert "Образец-линия" not in page.text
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
        "Грузополучатель: ООО «Образец-получатель», ИНН 0000000032, КПП 000000002",
        "Адрес погрузки: Образцов, Образцовая проток 14",
        "Адрес разгрузки: Переславль-Залесский, пл. Учебная, д. 2Р",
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
