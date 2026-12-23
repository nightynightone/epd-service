"""Pilot notes: the client contract lives on the client card, and a work UFZ has no sample company."""

import io
import json
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import load_workbook

from epd_service.api.main import app
from epd_service.intake.assemble import prepare, render_xlsm
from epd_service.intake.common import format_client_requisites, parse_enterprise_card, party_from_blob
from epd_service.intake.directory import load_directory
from tests.session_login import WORK_TOKEN, login_work

FIXTURES = Path(__file__).resolve().parent / "fixtures"

PROFILE = {
    "name": "ООО «Рабочая-экспедиция»",
    "short_name": "Рабочая-экспедиция",
    "type": "ЮЛ",
    "inn": "9696000180",
    "kpp": "969601001",
    "ogrn": "1234567890123",
    "index": "000100",
    "address": "г. Примерск, ул. Учебная, д. 4",
    "phone": "+7-000-000-00-04",
    "signatory_position": "Генеральный директор",
    "signatory_fio": "Учебнов Артём Петрович",
}

CARD = (
    "ПОЛНОЕ ИЛИ СОКРАЩЕННОЕ НАИМЕНОВАНИЕ ПРЕДПРИЯТИЯ "
    "(В СООТВЕТСТВИИ СО СВИДЕТЕЛЬСТВОМ О РЕГИСТРАЦИИ) "
    "ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ «УЧЕБНЫЙ-ПУТЬ»; "
    "ИНН: 9696000254; ОГРН: 1234567890123; "
    "Адрес: 000100, г. Примерск, ул. Учебная, д. 8 "
    "Фактический адрес: 000200, г. Примерск, склад, ул. Складская, д. 2 "
    "Почтовый адрес: 000100, а/я 145 для ООО «УЧЕБНЫЙ-ПУТЬ» "
    "E-mail: primer@example.com"
)


def _cells(blob: bytes) -> list[tuple[str, str, str]]:
    workbook = load_workbook(io.BytesIO(blob), data_only=True)
    found = []
    try:
        for name in workbook.sheetnames:
            sheet = workbook[name]
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value in (None, ""):
                        continue
                    found.append((name, cell.coordinate, str(cell.value)))
    finally:
        workbook.close()
    return found


def test_enterprise_card_becomes_a_short_line():
    party = party_from_blob(CARD)
    assert party["name"] == "ООО «УЧЕБНЫЙ-ПУТЬ»"
    assert party["inn"] == "9696000254"
    assert party["ogrn"] == "1234567890123"
    assert party["kpp"] == ""
    assert party["phone"] == ""
    assert party["email"] == "primer@example.com"
    assert party["address"].startswith("000100")
    assert "Фактический" not in party["address"]
    assert "а/я" not in party["address"]
    assert "ПОЛНОЕ ИЛИ СОКРАЩЕННОЕ" not in party["name"]
    assert format_client_requisites(party) == (
        "ООО «УЧЕБНЫЙ-ПУТЬ»; ИНН/КПП: 9696000254; Юр. Адрес: 000100, г. Примерск, ул. Учебная, д. 8"
    )
    spelled = parse_enterprise_card("ПУБЛИЧНОЕ АКЦИОНЕРНОЕ ОБЩЕСТВО «УЧЕБНЫЙ» ИНН 9696000328")
    assert spelled["name"] == "ПАО «УЧЕБНЫЙ»"
    assert spelled["type"] == "ЮЛ"
    with_phone = parse_enterprise_card(
        "АКЦИОНЕРНОЕ ОБЩЕСТВО «УЧЕБНЫЙ-ПУТЬ» ИНН: 9696000409 КПП: 969604001 "
        "Адрес: 000100, г. Примерск, ул. Учебная, д. 9 Телефон: +7-000-000-00-09"
    )
    assert with_phone["name"] == "АО «УЧЕБНЫЙ-ПУТЬ»"
    assert with_phone["kpp"] == "969604001"
    assert with_phone["phone"] == "+7-000-000-00-09"
    assert with_phone["address"].startswith("000100")
    assert "Телефон" not in with_phone["address"]


def test_missing_kpp_and_phone_come_from_the_directory_by_inn():
    directory = {
        "counterparties": [{
            "short_name": "Учебный-путь",
            "name": "ООО «УЧЕБНЫЙ-ПУТЬ»",
            "inn": "9696000254",
            "kpp": "969602001",
            "phone": "+7-000-000-00-08",
        }],
        "drivers": [],
    }
    prepared = prepare({
        "parties": {"client": party_from_blob(CARD)},
        "shipment": {},
    }, directory)
    client = prepared["parties"]["client"]
    assert client["kpp"] == "969602001"
    assert client["phone"] == "+7-000-000-00-08"
    assert "Фактический" not in client["address"]
    line = format_client_requisites(client)
    assert line == (
        "ООО «УЧЕБНЫЙ-ПУТЬ»; ИНН/КПП: 9696000254/969602001; "
        "Юр. Адрес: 000100, г. Примерск, ул. Учебная, д. 8; Телефон: +7-000-000-00-08"
    )


def test_contract_is_remembered_on_the_client_card(monkeypatch, tmp_path):
    store = tmp_path / "directory.json"
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(store))
    directory = {
        "counterparties": [{
            "short_name": "Учебный-путь",
            "name": "ООО «УЧЕБНЫЙ-ПУТЬ»",
            "inn": "9696000254",
            "contract_number": "ТЕО-УЧЕБНЫЙ",
            "contract_date": "2026-02-02",
        }],
        "drivers": [],
    }
    store.write_text(json.dumps(directory, ensure_ascii=False), encoding="utf-8")
    prepared = prepare({
        "parties": {"client": {"name": "ООО «Учебный-путь»", "inn": "9696000254"}},
        "shipment": {"cargo.name": "панели"},
    }, load_directory())
    assert prepared["values"]["contract.number"] == "ТЕО-УЧЕБНЫЙ"
    assert prepared["values"]["contract.date"] == "2026-02-02"
    explicit = prepare({
        "parties": {"client": {"name": "ООО «Учебный-путь»", "inn": "9696000254"}},
        "shipment": {"contract.number": "", "contract.date": ""},
    }, load_directory())
    assert explicit["values"].get("contract.number", "") in ("", None)
    assert explicit["values"].get("contract.date", "") in ("", None)


def test_directory_update_writes_the_contract_into_the_store(monkeypatch, tmp_path):
    store = tmp_path / "directory.json"
    monkeypatch.setenv("EPD_AUTH_TOKEN", WORK_TOKEN)
    monkeypatch.setenv("EPD_DIRECTORY_PATH", str(store))
    with TestClient(app) as client:
        login_work(client, monkeypatch)
        saved = client.post("/intake/directory/update", json={
            "inn": "9696000254",
            "name": "ООО «УЧЕБНЫЙ-ПУТЬ»",
            "fields": {
                "name": "ООО «УЧЕБНЫЙ-ПУТЬ»",
                "inn": "9696000254",
                "contract_number": "ТЕО-УЧЕБНЫЙ",
                "contract_date": "2026-02-02",
                "phone": "+7-000-000-00-08",
            },
        })
        assert saved.status_code == 200
        body = saved.json()
        assert body["created"] is True
        assert "contract_number" in body["written"]
        assert "phone" in body["skipped"]
    on_disk = json.loads(store.read_text(encoding="utf-8"))
    party = next(item for item in on_disk["counterparties"] if item["inn"] == "9696000254")
    assert party["contract_number"] == "ТЕО-УЧЕБНЫЙ"
    assert party["contract_date"] == "2026-02-02"
    assert "phone" not in party


def test_order_without_a_contract_number_leaves_the_cell_empty(monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    _prepared, blob = render_xlsm({
        "doc_number": "Р-1",
        "doc_date": "2026-11-01",
        "parties": {"client": {"name": "ООО «Учебный заказчик»", "inn": "9696000254", "short_name": "Учебный заказчик"}},
        "shipment": {"cargo.name": "панели"},
    }, {"counterparties": [], "drivers": []}, use_profile=True)
    workbook = load_workbook(io.BytesIO(blob), data_only=False)
    try:
        assert workbook["ДАННЫЕ"]["C17"].value in (None, "")
        cached = workbook["1. Поручение"]["C4"].value
        assert cached in (None, "") or (isinstance(cached, str) and "105" not in cached and not cached.startswith("0"))
    finally:
        workbook.close()
    shown = load_workbook(io.BytesIO(blob), data_only=True)
    try:
        assert shown["1. Поручение"]["C4"].value in (None, "")
    finally:
        shown.close()


def test_work_ufz_uses_the_company_profile_and_drops_the_sample(monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    _prepared, blob = render_xlsm({
        "doc_number": "Р-1",
        "doc_date": "2026-11-01",
        "parties": {
            "client": {
                "name": "ООО «Учебный заказчик»",
                "inn": "9696000254",
                "kpp": "969602001",
                "address": "г. Примерск, ул. Учебная, д. 8",
                "short_name": "Учебный заказчик",
            },
        },
        "shipment": {"cargo.name": "панели", "doc.city": "г. Примерск"},
    }, {"counterparties": [], "drivers": []}, use_profile=True)
    leaked = [
        f"{name}!{coord}: {text[:160]}"
        for name, coord, text in _cells(blob)
        if "Образец" in text or "0000000018" in text
    ]
    assert leaked == []
    workbook = load_workbook(io.BytesIO(blob), data_only=True)
    try:
        forwarder = str(workbook["Договор-заявка ТЭ"]["B5"].value)
        warrant = str(workbook["3. Доверенность"]["A11"].value)
        assert 'ООО «Рабочая-экспедиция», ИНН 9696000180, 000100, г. Примерск, ул. Учебная, д. 4 Телефон: +7-000-000-00-04' == forwarder
        assert warrant == 'ООО «Рабочая-экспедиция» (ИНН 9696000180, КПП 969601001, ОГРН 1234567890123)'
        assert workbook["Договор-заявка ТЭ"]["B6"].value in (None, "")
        assert "Рабочая-экспедиция" in str(workbook["3. Доверенность"]["A27"].value)
        assert "Образцов" not in str(workbook["3. Доверенность"]["A27"].value or "")
    finally:
        workbook.close()


def test_client_card_is_printed_in_the_contract_line(monkeypatch):
    monkeypatch.delenv("EPD_COMPANY_PROFILE", raising=False)
    directory = {
        "counterparties": [{
            "short_name": "Учебный-путь",
            "name": "ООО «УЧЕБНЫЙ-ПУТЬ»",
            "inn": "9696000254",
            "kpp": "969602001",
            "phone": "+7-000-000-00-08",
            "address": "старый адрес справочника",
        }],
        "drivers": [],
    }
    _prepared, blob = render_xlsm({
        "doc_number": "Р-2",
        "doc_date": "2026-11-02",
        "parties": {"client": party_from_blob(CARD)},
        "shipment": {},
    }, directory, use_profile=False)
    text = " ".join(value for _name, _coord, value in _cells(blob))
    assert "ПОЛНОЕ ИЛИ СОКРАЩЕННОЕ" not in text
    assert "Фактический адрес" not in text
    assert "а/я 145" not in text
    assert "ООО «УЧЕБНЫЙ-ПУТЬ»; ИНН/КПП: 9696000254/969602001" in text
    assert "Юр. Адрес: 000100, г. Примерск, ул. Учебная, д. 8" in text
    assert "Телефон: +7-000-000-00-08" in text
