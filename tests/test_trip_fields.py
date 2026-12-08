"""Every key the document check can demand has a control on the trip card."""

import json
import re
from pathlib import Path

from fastapi.testclient import TestClient

from epd_service.adapters.epd_sheet import document_check_keys
from epd_service.api.main import app
from epd_service.buildinfo import UNKNOWN
from epd_service.fields import OWNERSHIP_LABELS, ownership_codes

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
        required.update(document_check_keys(document))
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
