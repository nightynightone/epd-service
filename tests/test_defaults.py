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


def test_vehicle_rules_are_off_until_the_company_turns_them_on():
    cargo = {"cargo.weight_gross_kg": "1234.5", "cargo.volume_m3": "40"}
    quiet = apply_to_values(cargo)
    for key in ("vehicle.ownership", "vehicle.body_type", "vehicle.capacity_t", "vehicle.volume_m3"):
        assert not str(quiet.get(key) or "").strip()
    filled = apply_to_values(cargo, vehicle_rules=True)
    assert filled["vehicle.ownership"] == "1"
    assert filled["vehicle.body_type"] == "грузовой"
    assert filled["vehicle.capacity_t"] == "1.23"
    assert filled["vehicle.volume_m3"] == "40"
    assert "vehicle.kind" not in filled or not str(filled.get("vehicle.kind") or "").strip()
    for key in LEASE_KEYS:
        assert key not in document_check_keys("etrn", filled)
        assert key in possible_check_keys("etrn")


def test_trip_value_and_company_value_beat_the_rule():
    assert tonnes_from_kg("20000") == "20"
    base = {"cargo.weight_gross_kg": "20000", "cargo.volume_m3": "40", "vehicle.body_type": "тент"}
    saved = apply_to_values(base, {"vehicle.capacity_t": "18", "vehicle.ownership": "2"})
    assert saved["vehicle.capacity_t"] == "18"
    assert saved["vehicle.ownership"] == "2"
    assert saved["vehicle.body_type"] == "тент"
    assert not str(saved.get("vehicle.volume_m3") or "").strip()
    ruled = apply_to_values(
        base,
        {"vehicle.capacity_t": "18", "vehicle.ownership": "2"},
        vehicle_rules=True,
    )
    assert ruled["vehicle.capacity_t"] == "18"
    assert ruled["vehicle.ownership"] == "2"
    assert ruled["vehicle.body_type"] == "тент"
    assert ruled["vehicle.volume_m3"] == "40"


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
    assert again["vehicle_rules"] is False
    assert "vehicle.rules" not in again["saved"]
    assert any(field["key"] == "vehicle.ownership" for field in again["fields"])


def test_empty_carrier_vehicle_fields_take_the_approved_vehicle_defaults():
    """Since 17.12 the «правила ТС» values apply without the saved switch."""
    from epd_service.defaults import apply_to_card

    card = _card(
        vehicle_ownership="",
        vehicle_body_type="",
        vehicle_capacity_t=None,
        vehicle_volume_m3=None,
    )
    apply_to_card(card, vehicle_rules=True)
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
    assert "Подставлять пустые характеристики ТС" in intake


def test_saved_company_values_do_not_leak_to_anonymous_requests(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    contract = "Договор-образец-не-для-гостя"
    position = "Кладовщик-образец"
    with TestClient(app) as work:
        login_work(work, monkeypatch)
        saved = work.put("/intake/defaults", json={"values": {
            "contract.name": contract,
            "forwarder.signatory_position": position,
            "vehicle.rules": "1",
        }})
        assert saved.status_code == 200, saved.text
        visible = work.get("/intake/defaults")
        assert visible.status_code == 200
        assert visible.json()["saved"]["contract.name"] == contract
        assert visible.json()["saved"]["forwarder.signatory_position"] == position
        assert visible.json()["vehicle_rules"] is True
    with TestClient(app) as guest:
        denied = guest.get("/intake/defaults")
        assert denied.status_code == 401
        assert contract not in denied.text
        assert position not in denied.text
        review = guest.post("/intake/review", json={
            "shipment": {"cargo.weight_gross_kg": "1234.5", "cargo.volume_m3": "40"},
            "parties": {"forwarder": {"name": "ООО «Образец-экспедитор»"}},
            "driver": {},
        })
        assert review.status_code == 200, review.text
        assert contract not in review.text
        assert position not in review.text
        projected = review.json()["projected"]
        assert not str(projected.get("vehicle.ownership") or "").strip()
        assert projected.get("vehicle.body_type") != "грузовой"
        assert projected.get("contract.name") != contract
        excel = guest.get("/excel")
        assert excel.status_code == 200
        assert contract not in excel.text
        assert position not in excel.text
        parsed = guest.post(
            "/client/parse",
            data={"text": "Заказчик: ООО «Образец», ИНН 9696000254. Груз: оборудование, 1000 кг."},
        )
        assert parsed.status_code == 200, parsed.text
        assert contract not in parsed.text
        assert position not in parsed.text
        page = guest.get("/client")
        assert page.status_code == 200
        assert contract not in page.text
        assert position not in page.text


def test_defaults_merge_mode_preserves_existing_keys_and_respects_overwrite(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    with TestClient(app) as work:
        login_work(work, monkeypatch)
        r1 = work.put("/intake/defaults", json={
            "values": {
                "contract.name": "Договор ТЭО-ПРИМЕР",
                "cargo.packaging": "паллеты",
            },
            "mode": "replace",
        })
        assert r1.status_code == 200, r1.text
        assert r1.json()["saved"]["contract.name"] == "Договор ТЭО-ПРИМЕР"
        assert r1.json()["saved"]["cargo.packaging"] == "паллеты"

        # Merge with overwrite=False: must NOT erase empty keys or overwrite existing
        r2 = work.put("/intake/defaults", json={
            "values": {
                "contract.name": "Другой договор",
                "cargo.packaging": "",
                "address.country_name": "Россия",
            },
            "mode": "merge",
            "overwrite": False,
        })
        assert r2.status_code == 200, r2.text
        saved2 = r2.json()["saved"]
        assert saved2["contract.name"] == "Договор ТЭО-ПРИМЕР"
        assert saved2["cargo.packaging"] == "паллеты"
        assert saved2["address.country_name"] == "Россия"

        # Merge with overwrite=True: updates specified key, preserves others
        r3 = work.put("/intake/defaults", json={
            "values": {"contract.name": "Обновлённый договор"},
            "mode": "merge",
            "overwrite": True,
        })
        assert r3.status_code == 200, r3.text
        saved3 = r3.json()["saved"]
        assert saved3["contract.name"] == "Обновлённый договор"
        assert saved3["cargo.packaging"] == "паллеты"
        assert saved3["address.country_name"] == "Россия"

        bad = work.put("/intake/defaults", json={"values": {}, "mode": "unknown"})
        assert bad.status_code == 400
