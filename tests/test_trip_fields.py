"""Every key the document check can demand has a control on the trip card."""

import json
import re
from pathlib import Path

from fastapi.testclient import TestClient

from epd_service.adapters.epd_sheet import describe_missing, possible_check_keys
from epd_service.api.main import app, shipments
from epd_service.buildinfo import UNKNOWN
from epd_service.fields import (
    AUTHORITY_LABELS,
    DOC_FUNC_LABELS,
    FORWARDER_STATUS_LABELS,
    MASS_METHOD_LABELS,
    OWNERSHIP_LABELS,
    OWNER_MATCH_LABELS,
    REDIRECT_LABELS,
    SAME_AS_SHIPPER_LABELS,
    SIGNER_STATUS_LABELS,
    STATE_SYSTEM_LABELS,
    TRANSPORT_SIGN_LABELS,
    VEHICLE_KIND_LABELS,
    YES_NO_LABELS,
    ownership_codes,
)
from epd_service.xsd_check import validate_xml
from tests.session_login import login_work

ROOT = Path(__file__).resolve().parents[1]
INTAKE = (ROOT / "intake.html").read_text(encoding="utf-8")


def _js(name: str):
    marker = f"const {name} = "
    start = INTAKE.index(marker) + len(marker)
    value, _end = json.JSONDecoder().raw_decode(INTAKE[start:])
    return value


def _driver_keys() -> dict:
    block = re.search(r"const DRIVER_FIELD_KEY = \{([\s\S]*?)\};", INTAKE)
    assert block
    return dict(re.findall(r"(\w+)\s*:\s*\"([^\"]+)\"", block.group(1)))


def intake_form_keys() -> set[str]:
    roles = [role for role, _title in _js("ROLES")]
    keys = {key for key, _label in _js("SHIPMENT_FIELDS")}
    for key, _label in _js("PARTY_FIELDS") + _js("PARTY_EXTRA"):
        for role in roles:
            keys.add(f"{role}.{key}")
    for ship_key, _party_key, _label in _js("CLIENT_CONTRACT"):
        keys.add(ship_key)
    mapping = _driver_keys()
    for key, _label in _js("DRIVER_FIELDS"):
        keys.add(mapping.get(key, f"driver.{key}"))
    return keys


def test_missing_document_keys_have_a_trip_card_field():
    required = set()
    for document in ("pe1", "ezz", "etrn"):
        required.update(possible_check_keys(document))
    missing = sorted(required - intake_form_keys())
    assert missing == []


def test_ownership_options_are_the_etrn_schema_codes():
    codes = ownership_codes()
    assert codes == ("1", "2", "3", "4", "5")
    assert tuple(OWNERSHIP_LABELS) == codes
    options = _js("OWNERSHIP_OPTIONS")
    assert [code for code, _label in options] == list(codes)
    assert [label for _code, label in options] == [OWNERSHIP_LABELS[code] for code in codes]
    assert "— выберите —" in INTAKE


def _pairs(labels: dict) -> list:
    return [[code, label] for code, label in labels.items()]


def test_dropdowns_match_the_published_codes():
    options = _js("SELECT_OPTIONS")
    assert options["vehicle.kind"] == _pairs(VEHICLE_KIND_LABELS)
    assert options["doc.func"] == _pairs(DOC_FUNC_LABELS)
    assert options["cargo.mass_method"] == _pairs(MASS_METHOD_LABELS)
    assert options["cargo.dangerous"] == _pairs(YES_NO_LABELS)
    assert options["cargo.state_system"] == _pairs(STATE_SYSTEM_LABELS)
    assert options["cargo.transport_sign"] == _pairs(TRANSPORT_SIGN_LABELS)
    assert options["roles.go_is_forwarder"] == _pairs(FORWARDER_STATUS_LABELS)
    assert options["roles.loader_same_as_go"] == _pairs(SAME_AS_SHIPPER_LABELS)
    assert options["roles.owner_same_as_go"] == _pairs(OWNER_MATCH_LABELS)
    assert options["roles.redirect_party"] == _pairs(REDIRECT_LABELS)
    assert options["signer.authority"] == _pairs(AUTHORITY_LABELS)
    assert options["signer.status"] == _pairs(SIGNER_STATUS_LABELS)


def test_missing_text_names_the_page():
    text, _items = describe_missing(["cargo.name", "vehicle.kind"])
    assert "заявка (/client) или карточка рейса (/intake) → Груз → Наименование груза" in text
    assert "карточка рейса (/intake) → Водитель и ТС → Вид транспорта" in text
    assert "vehicle.kind" not in text


def test_intake_form_and_sample_profile_pass_the_three_schemas(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps({
        "name": "ООО «Образец-экспедитор»",
        "type": "ЮЛ",
        "inn": "9696000180",
        "kpp": "969601001",
        "address": "г. Образцов, ул. Учебная, д. 1",
        "phone": "+7-000-000-00-02",
        "signatory_fio": "Образцов Артём Учебнович",
        "signatory_position": "Генеральный директор",
    }, ensure_ascii=False))
    party = {
        "type": "ЮЛ",
        "address": "г. Образцов, ул. Учебная, д. 1",
        "phone": "+7-000-000-00-01",
        "signatory_fio": "Образцов Артём Учебнович",
        "signatory_position": "Директор",
    }
    payload = {
        "doc_number": "ОБРАЗЕЦ-ФОРМА",
        "doc_date": "2026-12-01",
        "parties": {
            "client": {**party, "name": "ООО «Образец-заказчик»", "inn": "9696000254", "kpp": "969602001"},
            "shipper": {**party, "name": "ООО «Образец-склад»", "inn": "9696000575", "kpp": "969605001"},
            "consignee": {**party, "name": "ООО «Образец-получатель»", "inn": "9696000328", "kpp": "969603001"},
            "carrier": {**party, "name": "ООО «Образец-перевозчик»", "inn": "9696000409", "kpp": "969604001"},
        },
        "driver": {
            "last_name": "Образцов",
            "first_name": "Дмитрий",
            "middle_name": "Учебнович",
            "phone": "+7-000-000-00-03",
            "plate": "А000АА00",
            "make": "ГАЗ 3302",
        },
        "shipment": {
            "doc.number": "ОБРАЗЕЦ-ФОРМА",
            "doc.date": "2026-12-01",
            "doc.route": "Примерск — Образцов",
            "contract.number": "ТЕО-ОБРАЗЕЦ",
            "contract.date": "2026-10-26",
            "load.address": "г. Примерск, ул. Образцовая, д. 8",
            "load.date_from": "2026-12-01",
            "load.time_from": "09:30",
            "load.time_to": "12:00",
            "load.arrived_at": "01.12.2026 10:00",
            "load.departed_at": "01.12.2026 12:00",
            "unload.address": "г. Образцов, ул. Учебная, д. 2",
            "unload.date_from": "2026-12-02",
            "unload.time_from": "09:00",
            "unload.time_to": "10:00",
            "pickup.address": "склад Образец",
            "pickup.datetime": "01.12.2026 09:30",
            "cargo.name": "оборудование",
            "cargo.places": "4",
            "cargo.weight_gross_kg": "1234.5",
            "cargo.weight_net_kg": "1000.25",
            "cargo.volume_m3": "40",
            "cargo.height_m": "1.7",
            "cargo.length_m": "1.2",
            "cargo.width_m": "0.8",
            "cargo.special_conditions": "ремни",
        },
    }
    company_defaults = {
        "doc.func": "Заказ",
        "doc.cargo_docs": "0",
        "doc.operation": "Передача груза водителю",
        "doc.fact_title": "Транспортная накладная, информация грузоотправителя",
        "contract.name": "Договор транспортной экспедиции",
        "cargo.packaging": "паллеты",
        "cargo.package_code": "PX",
        "cargo.marking": "Отсутствует",
        "cargo.condition": "Без видимых повреждений",
        "cargo.food_flag": "нет",
        "cargo.mass_method": "01",
        "cargo.distributable": "0",
        "cargo.divisible": "0",
        "cargo.origin_country": "643",
        "cargo.origin_country_name": "Россия",
        "cargo.dangerous": "0",
        "cargo.restricted": "0",
        "cargo.state_system": "0",
        "cargo.has_packaging": "0",
        "cargo.has_hs_code": "0",
        "cargo.transport_sign": "0",
        "address.country_code": "643",
        "address.country_name": "Россия",
        "roles.notify_on_arrival": "0",
        "roles.go_is_forwarder": "0",
        "roles.loader_same_as_go": "1",
        "roles.owner_same_as_go": "1",
        "roles.redirect_party": "Грузоотправитель",
        "signer.authority": "1",
        "signer.status": "1",
        "vehicle.kind": "1",
        "forwarder.signatory_position": "Генеральный директор",
        "forwarder.signatory_basis": "Устав",
        "vehicle.rules": "1",
    }
    shipments.clear()
    with TestClient(app) as client:
        login_work(client, monkeypatch)
        saved = client.put("/intake/defaults", json={"values": company_defaults})
        assert saved.status_code == 200, saved.text
        assert "9696000180" not in json.dumps(saved.json())
        for document, encoding in (("pe1", "utf-8"), ("ezz", "windows-1251"), ("etrn", "windows-1251")):
            response = client.post(f"/intake/xml?document={document}", json=payload)
            assert response.status_code == 200, response.text
            xml = response.content.decode(encoding)
            result = validate_xml(document, xml, encoding)
            assert result["ok"] is True, result["errors"]
            assert "0000000000" not in xml
            if document == "etrn":
                assert 'ТипВлад="1"' in xml
                assert 'Тип="грузовой"' in xml
                assert 'Грузопод="1.23"' in xml
                assert 'Вместим="40"' in xml
                assert "ОснАрЛиз" not in xml
    shipments.clear()


def test_version_reports_commit_from_the_environment(monkeypatch):
    monkeypatch.setenv("RAILWAY_GIT_COMMIT_SHA", "74998272f73bb7fab6f61e54b03a56df8bd53095")
    monkeypatch.setenv("EPD_BUILT_AT", "2026-12-08")
    with TestClient(app) as client:
        body = client.get("/version").json()
    assert body["version"] == "0.2.2"
    assert body["commit"] == "7499827"
    assert body["built_at"] == "08.12.2026"
    assert app.version == "0.2.2"


def test_version_without_a_commit_says_unknown(monkeypatch):
    for key in ("RAILWAY_GIT_COMMIT_SHA", "EPD_GIT_COMMIT", "GIT_COMMIT", "SOURCE_VERSION"):
        monkeypatch.delenv(key, raising=False)
    monkeypatch.setattr("epd_service.buildinfo._git", lambda args: "")
    monkeypatch.delenv("EPD_BUILT_AT", raising=False)
    from epd_service.buildinfo import info

    body = info()
    assert body["version"] == "0.2.2"
    assert body["commit"] == UNKNOWN
    assert body["built_at"] == UNKNOWN


def test_version_asks_git_once(monkeypatch):
    calls = []

    def fake(args):
        calls.append(list(args))
        if args[:1] == ["rev-parse"]:
            return "abcdef1"
        return "2026-12-08"

    for key in ("RAILWAY_GIT_COMMIT_SHA", "EPD_GIT_COMMIT", "GIT_COMMIT", "SOURCE_VERSION", "EPD_BUILT_AT"):
        monkeypatch.delenv(key, raising=False)
    monkeypatch.setattr("epd_service.buildinfo._git", fake)
    from epd_service.buildinfo import info

    assert info()["commit"] == "abcdef1"
    assert info()["built_at"] == "08.12.2026"
    assert info()["commit"] == "abcdef1"
    assert calls.count(["rev-parse", "HEAD"]) == 1
    assert calls.count(["log", "-1", "--format=%cs"]) == 1
