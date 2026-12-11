"""Company defaults and the four vehicle values the schema still requires."""

import json
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

from epd_service.adapters.epd_sheet import LEASE_KEYS, document_check_keys, possible_check_keys
from epd_service.api.main import app
from epd_service.defaults import apply_to_values, load_company_defaults, save_company_defaults, tonnes_from_kg
from epd_service.generators.etrn import generate_etrn
from epd_service.generators.fns_xml import DocumentIncomplete
from epd_service.xsd_check import validate_xml
from tests.session_login import login_work
from tests.test_xsd_documents import _card


def test_required_vehicle_values_default_and_lease_stays_conditional():
    filled = apply_to_values({"cargo.weight_gross_kg": "1234.5", "cargo.volume_m3": "40"})
    assert filled["vehicle.ownership"] == "1"
    assert filled["vehicle.body_type"] == "грузовой"
    assert filled["vehicle.capacity_t"] == "1.23"
    assert filled["vehicle.volume_m3"] == "40"
    assert "vehicle.kind" not in filled or not str(filled.get("vehicle.kind") or "").strip()
    for key in LEASE_KEYS:
        assert key not in document_check_keys("etrn", filled)
        assert key in possible_check_keys("etrn")


def test_trip_value_and_company_value_beat_the_builtin():
    assert tonnes_from_kg("20000") == "20"
    saved = apply_to_values(
        {"cargo.weight_gross_kg": "20000", "cargo.volume_m3": "40", "vehicle.body_type": "тент"},
        {"vehicle.capacity_t": "18", "vehicle.ownership": "2"},
    )
    assert saved["vehicle.capacity_t"] == "18"
    assert saved["vehicle.ownership"] == "2"
    assert saved["vehicle.body_type"] == "тент"
    assert saved["vehicle.volume_m3"] == "40"


def test_defaults_persist_and_skip_identity(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    saved = save_company_defaults({
        "signer.authority": "1",
        "forwarder.signatory_position": "Кладовщик",
        "forwarder.signatory_basis": "Устав",
        "client.inn": "9696000254",
        "client.name": "Чужое имя",
        "carrier.kpp": "969604001",
    })
    assert saved["signer.authority"] == "1"
    assert saved["forwarder.signatory_position"] == "Кладовщик"
    assert "client.inn" not in saved
    assert "9696000254" not in json.dumps(saved, ensure_ascii=False)
    assert load_company_defaults() == saved
    text = (tmp_path / "directory.json").read_text(encoding="utf-8")
    assert "Кладовщик" in text
    assert "9696000254" not in text


def test_directory_round_trip_keeps_defaults(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    save_company_defaults({"contract.name": "Договор транспортной экспедиции"})
    with TestClient(app) as client:
        login_work(client, monkeypatch)
        current = client.get("/intake/directory").json()
        written = client.put("/intake/directory", json={
            "counterparties": current["counterparties"],
            "drivers": current["drivers"],
        })
        assert written.status_code == 200
        again = client.get("/intake/defaults").json()
    assert again["saved"]["contract.name"] == "Договор транспортной экспедиции"
    assert any(field["key"] == "vehicle.ownership" for field in again["fields"])
    assert again["builtin"]["vehicle.ownership"] == "1"
    assert again["builtin"]["vehicle.body_type"] == "грузовой"


def test_empty_carrier_vehicle_fields_still_validate_etrn(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    card = _card(
        vehicle_ownership="",
        vehicle_body_type="",
        vehicle_capacity_t=None,
        vehicle_volume_m3=None,
    )
    xml = generate_etrn(card)
    result = validate_xml("etrn", xml, "windows-1251")
    assert result["ok"] is True, result["errors"]
    assert 'ТипВлад="1"' in xml
    assert 'Тип="грузовой"' in xml
    assert 'Грузопод="1.23"' in xml
    assert 'Вместим="40"' in xml
    assert "ОснАрЛиз" not in xml


def test_lease_document_is_still_required_for_rent():
    card = _card(
        vehicle_ownership="3",
        lease_doc_name="",
        lease_doc_number="",
        lease_doc_date=None,
    )
    with pytest.raises(DocumentIncomplete):
        generate_etrn(card)


def test_pages_do_not_restore_a_shared_draft():
    version = Path("version.js").read_text(encoding="utf-8")
    assert "setItem" not in version
    assert "epdRestoreDraft" not in version
    assert "появятся снова" not in version
    assert "epdClearDraft" in version
    intake = Path("intake.html").read_text(encoding="utf-8")
    client = Path("client.html").read_text(encoding="utf-8")
    assert "epdRestoreDraft" not in intake
    assert "epdRestoreDraft" not in client
    assert "Значения по умолчанию" in intake
    assert "Запомнить" in intake
