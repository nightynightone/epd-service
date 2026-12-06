"""Company profile, and the document date / client rate the card was dropping."""

import json
from datetime import date
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from epd_service.api.main import app, shipments
from epd_service.company import company_profile, party_from_profile
from epd_service.generators.ezz import generate_ezz
from epd_service.generators.pe1 import generate_pe1
from epd_service.intake.directory import default_forwarder, load_directory
from epd_service.models.shipment import CargoItem, Party, ShipmentCard
from tests.session_login import WORK_TOKEN, login_work


def _card(**kwargs) -> ShipmentCard:
    party = Party(name="ООО «Образец»")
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
    }
    data.update(kwargs)
    return ShipmentCard(**data)


def test_empty_profile_does_not_pick_a_directory_row(monkeypatch):
    monkeypatch.delenv("EPD_COMPANY_PROFILE", raising=False)
    parties = [{"name": "Первая организация", "inn": "1"}, {"name": "Вторая", "inn": "2"}]
    assert company_profile() == {}
    assert party_from_profile(parties) == {}
    assert default_forwarder(parties) == {}


def test_profile_inn_uses_the_matching_directory_row(monkeypatch):
    record = next(
        item for item in load_directory()["counterparties"]
        if "образец" in (item.get("short_name") or "").casefold()
    )
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps({"inn": record["inn"]}, ensure_ascii=False))
    found = party_from_profile(load_directory()["counterparties"])
    assert found["inn"] == record["inn"]
    assert found["name"] == record["name"]
    assert found.get("kpp") == record.get("kpp")


def test_profile_name_is_not_taken_from_the_directory(monkeypatch):
    monkeypatch.setenv(
        "EPD_COMPANY_PROFILE",
        json.dumps({"name": "ООО «Профиль-образец»"}, ensure_ascii=False),
    )
    found = party_from_profile(load_directory()["counterparties"])
    assert found["name"] == "ООО «Профиль-образец»"
    assert "inn" not in found
    assert "Образец" not in found["name"]
    assert "Образец" not in found["name"]


def test_broken_profile_is_rejected(monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", "{")
    with pytest.raises(ValueError):
        company_profile()


def test_missing_document_date_is_not_today_and_ids_are_not_invented():
    today = date.today().strftime("%d.%m.%Y")
    xml = generate_pe1(_card(date=None))
    assert f'ДатаДок="{today}"' not in xml
    assert 'ДатаДок=""' in xml
    assert "ДатОтгр" not in xml
    assert "2BM-" not in xml
    assert "Образец" not in xml
    assert "Образец" not in xml

    dated = generate_pe1(_card())
    assert 'ДатаДок="01.12.2026"' in dated
    assert "ДатОтгр" not in dated

    ezz = generate_ezz(_card(date=None))
    assert f'ДатаЗак="{today}"' not in ezz
    assert "Образец" not in ezz
    assert "2BM-" not in ezz


def test_demo_does_not_receive_the_company_profile(monkeypatch, tmp_path):
    monkeypatch.setenv("EPD_AUTH_TOKEN", WORK_TOKEN)
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    monkeypatch.setenv(
        "EPD_COMPANY_PROFILE",
        json.dumps({"name": "ООО «Профиль-образец»"}, ensure_ascii=False),
    )
    shipments.clear()
    with TestClient(app) as client:
        anonymous = client.post("/client/parse", data={"text": "Номер заявки: ОБРАЗЕЦ-1\nГруз: образец"})
        assert anonymous.status_code == 200
        assert "Профиль-образец" not in str(anonymous.json()["parties"]["forwarder"])
        review = client.post("/intake/review", json={
            "doc_number": "ОБРАЗЕЦ-1",
            "parties": {"client": {"name": "ООО «Образец-заказчик»"}},
            "shipment": {"cargo.name": "образец"},
        })
        assert review.status_code == 200
        assert "Профиль-образец" not in str(review.json()["parties"].get("forwarder"))
        login_work(client, monkeypatch)
        work = client.post("/client/parse", data={"text": "Номер заявки: ОБРАЗЕЦ-2\nГруз: образец"})
        assert work.json()["parties"]["forwarder"]["name"] == "ООО «Профиль-образец»"


def test_text_order_keeps_document_date_and_client_rate(monkeypatch):
    monkeypatch.delenv("EPD_COMPANY_PROFILE", raising=False)
    from epd_service.intake.assemble import prepare
    from epd_service.intake.order_parser import parse_order_text

    parsed = parse_order_text(
        "Номер заявки: ОБРАЗЕЦ-9\n"
        "Дата документа: 04.12.2026\n"
        "Ставка клиенту: 15 000,50\n"
        "Заказчик: ООО «Образец-заказчик»\n"
        "Груз: образец\n"
    )
    assert parsed["order_date"] == "2026-12-04"
    assert parsed["order_number"] == "ОБРАЗЕЦ-9"
    assert parsed["client_rate"] == 15000.5
    prepared = prepare(
        {
            "doc_date": parsed["order_date"],
            "doc_number": parsed["order_number"],
            "client_rate": parsed["client_rate"],
            "parties": parsed["parties"],
            "shipment": parsed["shipment"],
        },
        {"counterparties": [], "drivers": []},
    )
    assert prepared["values"]["doc.date"] == "2026-12-04"
    assert prepared["values"]["doc.number"] == "ОБРАЗЕЦ-9"
    assert prepared["values"]["rate.amount"] == 15000.5
    blank = prepare({"parties": {}, "shipment": {}}, {"counterparties": [], "drivers": []})
    assert blank["values"]["doc.date"] == ""
    assert "rate.amount" not in blank["values"]


def test_intake_page_keeps_document_date_and_client_rate():
    root = Path(__file__).resolve().parents[1]
    text = (root / "intake.html").read_text(encoding="utf-8")
    assert '["doc.date", "Дата документа"]' in text
    assert '["rate.amount", "Ставка клиенту, руб"]' in text
    assert "state.order.client_rate" in text
    assert 'value="22"' not in text
    assert 'class="trip-grid"' in text
    assert 'id="doc-date" type="date"' in text
    date_tag = text.split('id="doc-date"', 1)[1].split(">", 1)[0]
    assert "disabled" not in date_tag and "readonly" not in date_tag
    assert "setDocumentDate(todayIso())" in text
    assert 'replace(/\\s/g, "")' in text
    client = (root / "client.html").read_text(encoding="utf-8")
    assert "Образец-линия" not in client
    assert "Вводить их не нужно" not in client
    assert "isoDate" in client
