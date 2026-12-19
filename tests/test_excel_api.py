from datetime import datetime
from pathlib import Path

import openpyxl
import pytest
from fastapi.testclient import TestClient

from epd_service.adapters.excel import REQUIRED_SHEET
from epd_service.api.main import app, shipments

CONTRACT_FIXTURE = Path(__file__).resolve().parent / "fixtures" / "sample_contract.xlsx"


@pytest.fixture()
def client(monkeypatch):
    shipments.clear()
    with TestClient(app) as test_client:
        from tests.session_login import login_work
        login_work(test_client, monkeypatch)
        yield test_client
    shipments.clear()


def _order_workbook(path, number="ПЭ-001"):
    wb = openpyxl.Workbook()
    sh = wb.active
    sh.title = REQUIRED_SHEET
    sh.cell(4, 2).value = number
    sh.cell(5, 2).value = datetime(2024, 5, 6)
    sh.cell(8, 2).value = "ООО Заказчик"
    sh.cell(9, 2).value = "0000000001"
    sh.cell(10, 2).value = "000000001"
    sh.cell(14, 2).value = "ООО Экспедитор"
    sh.cell(15, 2).value = "0000000025"
    sh.cell(16, 2).value = "000000002"
    sh.cell(30, 2).value = "Примерск, склад"
    sh.cell(31, 2).value = "Тула, склад"
    sh.cell(32, 2).value = datetime(2024, 5, 7)
    sh.cell(36, 2).value = "Оборудование"
    sh.cell(37, 2).value = 4
    sh.cell(38, 2).value = 250.5
    sh.cell(43, 2).value = "ТЭ-9"
    sh.cell(44, 2).value = datetime(2024, 4, 1)
    wb.save(path)
    wb.close()
    return path


def test_excel_page_is_served_without_slash_redirect(client):
    direct = client.get("/excel", follow_redirects=False)
    assert direct.status_code == 200
    assert "text/html" in direct.headers["content-type"]
    assert "normalizeApiBase" in direct.text
    assert "window.location.origin" in direct.text
    assert 'value="http://127.0.0.1:8000"' not in direct.text

    slashed = client.get(
        "/excel/",
        follow_redirects=False,
        headers={
            "x-forwarded-proto": "https",
            "host": "epd-service-production.up.railway.app",
        },
    )
    assert slashed.status_code == 200
    assert "location" not in {name.lower() for name in slashed.headers}
    assert "normalizeApiBase" in slashed.text


def test_other_slash_redirect_keeps_forwarded_https(client):
    response = client.get(
        "/openapi.json/",
        follow_redirects=False,
        headers={
            "x-forwarded-proto": "https",
            "host": "epd-service-production.up.railway.app",
        },
    )
    assert response.status_code in (307, 308)
    location = response.headers["location"]
    assert location.startswith("https://epd-service-production.up.railway.app/"), location
    assert not location.startswith("http://"), location


def test_missing_sheet_returns_400_json_with_cors(client, tmp_path):
    path = tmp_path / "notes.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Смета"
    wb.save(path)
    wb.close()

    with path.open("rb") as handle:
        response = client.post(
            "/shipments/from-excel",
            files={
                "file": (
                    "notes.xlsx",
                    handle,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            },
            headers={"Origin": "https://epd-service-production.up.railway.app"},
        )

    assert response.status_code == 400
    assert response.headers["content-type"].startswith("application/json")
    assert response.headers["access-control-allow-origin"] == "*"
    detail = response.json()["detail"]
    assert "1. Поручение" in detail
    assert "Договор-заявка" in detail
    assert "Смета" in detail
    assert "Internal Server Error" not in detail


def test_excel_to_xml_generation(client, tmp_path):
    path = _order_workbook(tmp_path / "order.xlsx", number="ПЭ 001")
    with path.open("rb") as handle:
        created = client.post(
            "/shipments/from-excel",
            files={
                "file": (
                    "order.xlsx",
                    handle,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            },
            headers={"Origin": "https://example.com"},
        )

    assert created.status_code == 200
    assert created.headers["access-control-allow-origin"] == "*"
    body = created.json()
    assert body["status"] == "created"
    assert body["number"] == "ПЭ 001"
    shipment_id = body["id"]
    assert shipment_id == "ПЭ-001"

    stored = client.get(f"/shipments/{shipment_id}")
    assert stored.status_code == 200
    stored_body = stored.json()
    assert stored_body["date"] == "2024-05-06"
    assert stored_body["loading_date"] == "2024-05-07"
    assert stored_body["loading_address"] == "Примерск, склад"
    assert stored_body["cargo_items"][0]["name"] == "Оборудование"
    assert stored_body["cargo_items"][0]["places"] == 4
    assert stored_body["cargo_items"][0]["weight_gross"] == 250.5

    xml = client.post(f"/shipments/{shipment_id}/documents/pe1")
    assert xml.status_code == 400
    detail = xml.json()["detail"]
    assert "Не заполнены обязательные поля" in detail
    assert "не проходит шаблон XSD" in detail
    assert "0000000000" not in detail
    assert "0000000001" in detail


def test_slash_in_number_still_downloads_xml(client, tmp_path):
    path = _order_workbook(tmp_path / "bn.xlsx", number="б/н")
    with path.open("rb") as handle:
        created = client.post(
            "/shipments/from-excel",
            files={"file": ("bn.xlsx", handle, "application/octet-stream")},
        )
    assert created.status_code == 200
    shipment_id = created.json()["id"]
    assert "/" not in shipment_id
    xml = client.post(f"/shipments/{shipment_id}/documents/pe1")
    assert xml.status_code == 400
    assert "Не заполнены обязательные поля" in xml.json()["detail"]


def test_contract_upload_generates_pe1_ezz_and_etrn(client):
    payload = CONTRACT_FIXTURE.read_bytes()
    created = client.post(
        "/shipments/from-excel",
        files={"file": ("contract.xlsx", payload, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        headers={"Origin": "https://epd-service-production.up.railway.app"},
    )
    assert created.status_code == 200, created.text
    assert created.headers["access-control-allow-origin"] == "*"
    body = created.json()
    assert body["number"] == "1004"
    shipment_id = body["id"]
    assert shipment_id == "1004"

    stored = client.get(f"/shipments/{shipment_id}").json()
    assert stored["loading_date"] == "2025-03-24"
    assert stored["cargo_items"][0]["weight_gross"] == 12000
    assert stored["cargo_items"][0]["weight_net"] is None
    assert stored["carrier"]["inn"] == "000000000258"
    assert stored["contract_number"] is None

    pe1 = client.post(f"/shipments/{shipment_id}/documents/pe1")
    assert pe1.status_code == 400
    pe1_detail = pe1.json()["detail"]
    assert "Не заполнены обязательные поля" in pe1_detail
    assert "карточка рейса (/intake)" not in pe1_detail
    assert "договор" in pe1_detail

    ezz = client.post(f"/shipments/{shipment_id}/documents/ezz")
    assert ezz.status_code == 400
    assert "Не заполнены обязательные поля" in ezz.json()["detail"]

    etrn = client.post(f"/shipments/{shipment_id}/documents/etrn")
    assert etrn.status_code == 400
    assert "Не заполнены обязательные поля" in etrn.json()["detail"]

    as_xlsm = client.post(
        "/shipments/from-excel",
        files={"file": ("contract.xlsm", payload, "application/vnd.ms-excel.sheet.macroEnabled.12")},
    )
    assert as_xlsm.status_code == 200
    assert as_xlsm.json()["number"] == "1004"


def test_bad_extension_and_corrupt_workbook_are_400_json(client, tmp_path):
    rejected = client.post(
        "/shipments/from-excel",
        files={"file": ("notes.txt", b"hello", "text/plain")},
        headers={"Origin": "https://example.com"},
    )
    assert rejected.status_code == 400
    assert rejected.headers["content-type"].startswith("application/json")
    assert rejected.headers["access-control-allow-origin"] == "*"
    assert "xlsx" in rejected.json()["detail"]

    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"not a zip")
    with broken.open("rb") as handle:
        response = client.post(
            "/shipments/from-excel",
            files={"file": ("broken.xlsx", handle, "application/octet-stream")},
            headers={"Origin": "https://example.com"},
        )
    assert response.status_code == 400
    assert response.headers["access-control-allow-origin"] == "*"
    assert "Excel" in response.json()["detail"]


def test_not_found_is_json_with_cors(client):
    response = client.post(
        "/shipments/missing/documents/pe1",
        headers={"Origin": "https://example.com"},
    )
    assert response.status_code == 404
    assert response.headers["content-type"].startswith("application/json")
    assert response.headers["access-control-allow-origin"] == "*"
    assert response.json()["detail"] == "Shipment not found"


def test_unhandled_error_is_json_with_cors(client, monkeypatch):
    def explode(_path):
        raise RuntimeError("serializer blew up")

    monkeypatch.setattr("epd_service.api.main.excel_to_card", explode)
    response = client.post(
        "/shipments/from-excel",
        files={"file": ("bad.xlsx", b"ignored", "application/octet-stream")},
        headers={"Origin": "https://example.com"},
    )
    assert response.status_code == 500
    assert response.headers["content-type"].startswith("application/json")
    assert response.headers["access-control-allow-origin"] == "*"
    assert response.json()["detail"] == "Internal Server Error"


def test_excel_page_says_what_to_upload_and_what_comes_out(client):
    page = client.get("/excel")
    text = page.text
    assert "<h1>Документы из Excel-заявки</h1>" in text
    assert "Что можно загрузить" in text
    assert "лист с названием «1. Поручение»" in text
    assert "лист с названием «Договор-заявка»" in text
    assert 'href="/client/sample"' in text
    assert 'href="/intake"' in text
    assert "ПЭ — поручение экспедитору" in text
    assert "ЭЗЗ — электронный заказ (заявка) на перевозку" in text
    assert "ЭТрН — транспортная накладная (титул грузоотправителя)" in text
    assert "Скачать XML" in text
    assert "Скачать все" in text
    assert "<summary>Для разработчика</summary>" in text
    assert "Адрес API" in text
    heading = text.split("<h2>Что можно загрузить</h2>", 1)[0]
    assert "EPD-SHEET" not in heading
    assert "EPD-SHEET v1" in text


def test_client_sample_is_accepted_and_reports_gaps(client):
    sample = client.get("/client/sample")
    assert sample.status_code == 200
    response = client.post(
        "/shipments/from-excel",
        files={"file": ("Образец-заявки.xlsx", sample.content, "application/octet-stream")},
    )
    assert response.status_code == 200, response.text
    ready = client.post(f"/shipments/{response.json()['id']}/documents/readiness")
    assert ready.status_code == 200
    assert ready.json()["pe1"]["ready"] is False
    assert "Не заполнены обязательные поля" in ready.json()["pe1"]["detail"]


def test_readiness_and_archive_for_a_complete_card(client):
    import io
    import zipfile

    from tests.test_xsd_documents import _card

    created = client.post("/shipments", json=_card().model_dump(mode="json"))
    assert created.status_code == 200
    shipment_id = created.json()["id"]
    ready = client.post(f"/shipments/{shipment_id}/documents/readiness")
    assert ready.status_code == 200
    assert ready.json() == {
        "pe1": {"ready": True, "detail": ""},
        "ezz": {"ready": True, "detail": ""},
        "etrn": {"ready": True, "detail": ""},
    }
    archive = client.post(f"/shipments/{shipment_id}/documents/archive")
    assert archive.status_code == 200
    assert "zip" in archive.headers["content-type"]
    with zipfile.ZipFile(io.BytesIO(archive.content)) as packed:
        names = packed.namelist()
    assert any(name.startswith("ON_POREXPKLT") and name.endswith(".xml") for name in names)
    assert any(name.startswith("ON_ZAKZVGO") and name.endswith(".xml") for name in names)
    assert any(name.startswith("ON_TRNACLGROT") and name.endswith(".xml") for name in names)
    assert "чего-не-хватает.txt" not in names


def test_archive_leaves_out_a_document_that_is_not_ready(client):
    import io
    import zipfile

    from tests.test_xsd_documents import _card

    created = client.post(
        "/shipments",
        json=_card(contract_number=None, contract_date=None).model_dump(mode="json"),
    )
    shipment_id = created.json()["id"]
    ready = client.post(f"/shipments/{shipment_id}/documents/readiness")
    assert ready.json()["pe1"]["ready"] is False
    assert "договор" in ready.json()["pe1"]["detail"]
    archive = client.post(f"/shipments/{shipment_id}/documents/archive")
    assert archive.status_code == 200
    with zipfile.ZipFile(io.BytesIO(archive.content)) as packed:
        names = packed.namelist()
        note = packed.read("чего-не-хватает.txt").decode("utf-8")
    assert not any(name.startswith("ON_POREXPKLT") for name in names)
    assert any(name.startswith("ON_ZAKZVGO") for name in names)
    assert "договор" in note


def test_validation_error_stays_422_json(client):
    response = client.post(
        "/shipments",
        json={"number": "x"},
        headers={"Origin": "https://example.com"},
    )
    assert response.status_code == 422
    assert response.headers["content-type"].startswith("application/json")
    assert response.headers["access-control-allow-origin"] == "*"
    assert isinstance(response.json()["detail"], list)



def test_excel_signer_overrides_apply_without_mutating_stored_card(client):
    from epd_service.api.main import shipments
    from tests.test_xsd_documents import _card

    card = _card().model_copy(deep=True)
    card.forwarder.signer = None
    card.forwarder.signer_position = None
    card.shipper.signer = None
    card.shipper.signer_position = None
    card.customer.signer = None
    card.customer.signer_position = None

    sid = "test-signer-override"
    shipments[sid] = card
    try:
        before = client.post(f"/shipments/{sid}/documents/readiness")
        assert before.status_code == 200
        assert before.json()["ezz"]["ready"] is False
        assert before.json()["etrn"]["ready"] is False

        overrides = {
            "signer_fio": "Иванов Иван Иванович",
            "signer_position": "Генеральный директор",
        }
        after = client.post(f"/shipments/{sid}/documents/readiness", json=overrides)
        assert after.status_code == 200, after.text
        assert after.json()["ezz"]["ready"] is True, after.json()
        assert after.json()["etrn"]["ready"] is True, after.json()
        assert after.json()["pe1"]["ready"] is True, after.json()

        ezz = client.post(f"/shipments/{sid}/documents/ezz", json=overrides)
        assert ezz.status_code == 200
        assert "Иванов" in ezz.content.decode("windows-1251")

        etrn = client.post(f"/shipments/{sid}/documents/etrn", json=overrides)
        assert etrn.status_code == 200
        assert "Иванов" in etrn.content.decode("windows-1251")

        pe1_draft = client.post(f"/shipments/{sid}/documents/pe1", json=overrides)
        assert pe1_draft.status_code == 200
        pe1_signed = client.post(
            f"/shipments/{sid}/documents/pe1",
            json={**overrides, "client_signer_fio": "Петров Пётр Петрович"},
        )
        assert pe1_signed.status_code == 200
        assert "Петров" in pe1_signed.text

        assert shipments[sid].forwarder.signer is None
        assert shipments[sid].shipper.signer is None
        assert shipments[sid].customer.signer is None
    finally:
        shipments.pop(sid, None)
