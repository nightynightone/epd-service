"""The check screen: sources, decisions, a trip-only edit, and the trial log."""

import json

from fastapi.testclient import TestClient

from epd_service.api.main import app
from epd_service.intake.assemble import prepare
from epd_service.intake.directory import update_counterparty
from epd_service.trial import export_rows, finish_trial, start_trial
from tests.session_login import WORK_TOKEN, login_work


def _directory():
    return {
        "counterparties": [
            {
                "name": "ООО «Образец-перевозчик»",
                "inn": "ПРИМЕР",
                "kpp": "КПП-СПРАВОЧНИК",
                "phone": "телефон-справочника",
            },
            {
                "name": "ООО «Образец-получатель»",
                "inn": "ПРИМЕР-ГП",
                "address": "г. Примерск, юридический адрес",
                "phone": "телефон-справочника",
            },
        ],
        "drivers": [],
    }


def _payload():
    return {
        "parties": {
            "carrier": {
                "name": "ООО «Образец-перевозчик»",
                "inn": "ПРИМЕР",
                "kpp": "КПП-КАРТОЧКА",
            },
            "consignee": {
                "name": "ООО «Образец-получатель»",
                "inn": "ПРИМЕР-ГП",
                "address": "г. Примерск, юридический адрес",
                "phone": "телефон-склада",
            },
        },
        "shipment": {
            "cargo.name": "образец",
            "cargo.weight_gross_kg": 480,
            "unload.address": "г. Образцов, склад, ул. Учебная, д. 2",
        },
        "driver": {},
        "excerpts": {"unload.address": "Адрес разгрузки: г. Образцов, склад, ул. Учебная, д. 2"},
    }


def test_decisions_name_both_sources_and_do_not_copy_gross():
    prepared = prepare(_payload(), _directory(), use_profile=False)
    titles = [item["title"] for item in prepared["decisions"]]
    assert any(item.startswith("Брутто — 480 кг из заявки") for item in titles)
    assert prepared["values"].get("cargo.weight_net_kg") in (None, "")
    unload = next(item for item in prepared["decisions"] if item["key"] == "unload.address")
    assert unload["title"] == "Выгрузка — адрес склада из заявки"
    assert {choice["source"] for choice in unload["choices"]} == {"заявка", "справочник"}
    kpp = next(item for item in prepared["decisions"] if item["key"] == "carrier.kpp")
    assert {choice["source"] for choice in kpp["choices"]} == {"карточка перевозчика", "справочник"}
    assert {choice["value"] for choice in kpp["choices"]} == {"КПП-КАРТОЧКА", "КПП-СПРАВОЧНИК"}
    assert prepared["parties"]["carrier"]["kpp"] == "КПП-КАРТОЧКА"
    assert prepared["parties"]["consignee"]["phone"] == "телефон-склада"
    assert prepared["directory"]["counterparties"][0]["phone"] == "телефон-справочника"
    assert prepared["directory"]["counterparties"][0]["kpp"] == "КПП-СПРАВОЧНИК"
    assert prepared["sources"]["unload.address"]["source"] == "заявка"
    assert "склад" in prepared["sources"]["unload.address"]["excerpt"]
    typed = prepare(dict(_payload(), edited_keys=["cargo.weight_net_kg"], shipment=dict(_payload()["shipment"], **{"cargo.weight_net_kg": 400})), _directory(), use_profile=False)
    assert typed["sources"]["cargo.weight_net_kg"]["source"] == "введено вручную"


def test_directory_update_skips_the_trip_phone():
    directory = _directory()
    result = update_counterparty(directory, "ПРИМЕР", "", {
        "kpp": "КПП-НОВЫЙ",
        "phone": "телефон-склада",
        "contact_person": "Диспетчер образца",
    })
    assert "phone" in result["skipped"]
    assert "contact_person" in result["skipped"]
    party = directory["counterparties"][0]
    assert party["kpp"] == "КПП-НОВЫЙ"
    assert party["phone"] == "телефон-справочника"
    assert "contact_person" not in party


def test_trial_log_keeps_codes_only(monkeypatch, tmp_path):
    monkeypatch.setenv("EPD_TRIAL_PATH", str(tmp_path / "trial_log.json"))
    trial_id = start_trial()
    finish_trial(trial_id, ["cargo.weight_net_kg", "ООО «Образец»", "carrier.kpp"], "pe1")
    rows = export_rows()
    assert rows[0]["changed"] == ["cargo.weight_net_kg", "carrier.kpp"]
    assert rows[0]["document"] == "pe1"
    assert rows[0]["seconds"] is not None
    blob = (tmp_path / "trial_log.json").read_text(encoding="utf-8")
    assert "Образец" not in blob
    assert "телефон" not in blob


def test_check_page_and_auth_endpoints(monkeypatch, tmp_path):
    monkeypatch.setenv("EPD_AUTH_TOKEN", WORK_TOKEN)
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(tmp_path / "directory.json"))
    monkeypatch.setenv("EPD_TRIAL_PATH", str(tmp_path / "trial_log.json"))
    with TestClient(app) as client:
        html = client.get("/intake").text
        assert "Проверить ПЭ" in html
        assert "Обновить справочник" in html
        assert "Сообщить о проблеме" in html
        refused = client.post("/intake/directory/update", json={"inn": "ПРИМЕР", "fields": {"name": "ООО «Образец»"}})
        assert refused.status_code == 401
        assert client.get("/intake/trial.json").status_code == 401
        login_work(client, monkeypatch)
        review = client.post("/intake/review", json=_payload())
        assert review.status_code == 200
        body = review.json()
        assert body["trial_id"]
        assert any("480" in item["title"] for item in body["decisions"])
        saved = client.post("/intake/directory/update", json={
            "inn": "ПРИМЕР",
            "name": "ООО «Образец-перевозчик»",
            "fields": {"name": "ООО «Образец-перевозчик»", "inn": "ПРИМЕР", "phone": "телефон-склада"},
        })
        assert saved.status_code == 200
        assert "phone" in saved.json()["skipped"]
        stored = client.get("/intake/directory").json()
        party = next(item for item in stored["counterparties"] if item.get("name") == "ООО «Образец-перевозчик»")
        assert party.get("phone", "") != "телефон-склада"
        downloaded = client.post("/intake/xlsm", json=dict(_payload(), trial_id=body["trial_id"], changed_fields=["cargo.weight_net_kg", "ООО «Образец»"]))
        assert downloaded.status_code == 200
        exported = client.get("/intake/trial.json").json()["rows"]
        assert exported[-1]["changed"] == ["cargo.weight_net_kg"]
        assert "Образец" not in json.dumps(exported, ensure_ascii=False)


def test_field_report_has_code_name_source_and_version(monkeypatch):
    monkeypatch.setenv("GITHUB_TOKEN", "ghp_" + "b" * 20)
    calls = []

    class _Response:
        def __init__(self, payload):
            self.payload = payload
        def __enter__(self):
            return self
        def __exit__(self, *args):
            return False
        def read(self):
            return json.dumps(self.payload).encode("utf-8")

    def fake(request, timeout=20):
        if request.full_url.endswith("/issues"):
            calls.append(json.loads(request.data.decode("utf-8")))
            return _Response({"number": 7, "html_url": "https://github.com/nightynightone/epd-service/issues/7"})
        return _Response({"name": "feedback"})

    monkeypatch.setattr("epd_service.feedback._urlopen", fake)
    with TestClient(app) as client:
        response = client.post("/feedback", data={
            "page": "/intake",
            "text": "Поле расходится с фрагментом заявки.",
            "fields": "carrier.kpp",
            "field_name": "КПП",
            "source": "карточка перевозчика",
        })
    assert response.status_code == 200
    issue = next(item for item in calls if "title" in item)
    text = issue["body"]
    assert "carrier.kpp" in text
    assert "КПП" in text
    assert "карточка перевозчика" in text
    assert "Версия" in text
    assert "КПП-КАРТОЧКА" not in text
