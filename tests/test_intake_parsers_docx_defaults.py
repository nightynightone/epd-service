"""Regression tests for #39 (KPP from EDO), #41 (strict text), #43 (.docx), #46 (defaults).

All companies, people, numbers and addresses here are fictional.
"""

import io
import zipfile
from pathlib import Path

from fastapi.testclient import TestClient

from epd_service.api.main import app
from epd_service.defaults import (
    DEFAULT_KEYS,
    apply_to_values,
    field_catalog,
    format_load_basis,
    load_company_defaults,
    save_company_defaults,
)
from epd_service.intake.assemble import prepare
from epd_service.intake.carrier_parser import parse_carrier_text
from epd_service.intake.common import edo_kpp, party_from_blob
from epd_service.intake.driver_parser import parse_driver_text
from epd_service.intake.order_parser import parse_order_text
from epd_service.intake.structured_text import is_structured_text, parse_structured_text

ROOT = Path(__file__).resolve().parent.parent
EMPTY_DIRECTORY = {"counterparties": [], "drivers": []}


def _make_docx(paragraphs: list[str]) -> bytes:
    body = "".join(
        f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'
        for text in paragraphs
    )
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body}</w:body></w:document>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as archive:
        archive.writestr("word/document.xml", xml.encode("utf-8"))
    return buf.getvalue()


# --- #39: KPP from EDO id (2BM-<INN10>-<KPP9>-...) --------------------------

def test_edo_kpp_extracted_for_legal_entity_and_not_for_ip():
    assert edo_kpp("2BM-9696000180-969601001-2026010100000000000000000000000") == "969601001"
    # 12-digit INN (ИП) has no KPP segment
    assert edo_kpp("2BM-969600018425-2026010100000000000000000000000") == ""


def test_party_without_kpp_gets_it_from_edo_and_mismatch_warns():
    party = party_from_blob(
        "ООО «ПРИМЕР», ИНН 9696000180, ЭДО id: 2BM-9696000180-969601001-2026010100000000000000000000000"
    )
    assert party["inn"] == "9696000180"
    assert party["kpp"] == "969601001"

    # Order parser: explicit KPP stays, mismatch produces a warning
    order = parse_order_text(
        "Заказчик: ООО «ПРИМЕР», ИНН 9696000180, КПП 969609999, "
        "ЭДО: 2BM-9696000180-969601001-2026010100000000000000000000000\n"
    )
    assert order["parties"]["client"]["kpp"] == "969609999"
    assert any("расходится с КПП из идентификатора ЭДО" in w for w in order["warnings"])

    # IP never gets a KPP invented
    ip_party = party_from_blob(
        "ИП Образцов Пётр Учебнович, ИНН 969600018425, ЭДО: 2BM-969600018425-2026010100000000000000000000000"
    )
    assert not ip_party.get("kpp")


# --- #41: Strict «Label: value» with #ПЕРЕВОЗЧИК / #ТС / #ВОДИТЕЛЬ ----------

def test_strict_structured_text_parses_carrier_vehicle_and_driver():
    text = """#ПЕРЕВОЗЧИК
Тип: ООО
Наименование: ООО «Образец-Транс»
ИНН: 9696000180
ОГРН: 1234567890123
Адрес: 190000, г. Примерск, ул. Учебная, д. 1
Телефон: +7-000-000-00-01
Код АТИ: 555666
ЭДО id: 2BM-9696000180-969601001-2026010100000000000000000000000
Подписант: Образцов И.И.
Должность: Генеральный директор
#ТС
Марка: ГАЗ 3302
Госномер: А123ВС77
Прицеп: АА123477
Тип ТС: тент
Грузоподъёмность, т: 5
Объём, м3: 32
СТС: 77 00 123456
#ВОДИТЕЛЬ
ФИО: Примернов Сергей Иванович
Дата рождения: 01.02.1985
Телефон: +7-000-000-00-09
Паспорт: серия 40 01 номер 123456
Кем выдан: ОУФМС по г. Примерску
Дата выдачи: 10.03.2010
Код подразделения: 780-001
ВУ: серия 78 01 номер 654321
Дата ВУ: 15.05.2020
"""
    assert is_structured_text(text)
    parsed = parse_structured_text(text)
    c = parsed["carrier"]
    d = parsed["driver"]
    assert c["name"] == "ООО «Образец-Транс»"
    assert c["inn"] == "9696000180"
    assert c["kpp"] == "969601001"  # filled from EDO id (#39)
    assert c["ati_code"] == "555666"
    assert d["make"] == "ГАЗ 3302"
    assert d["plate"] == "А123ВС77"
    assert d["body_type"] == "тент"
    assert d["capacity_t"] == "5"
    assert d["volume_m3"] == "32"
    assert d["last_name"] == "Примернов"
    assert d["first_name"] == "Сергей"
    assert d["middle_name"] == "Иванович"
    assert d["birth_date"] == "1985-02-01"
    assert d["passport_series"] == "4001"
    assert d["passport_number"] == "123456"
    assert d["license_series"] == "7801"
    assert d["license_number"] == "654321"
    assert parsed["warnings"] == []


def test_questionnaire_without_hashes_does_not_pollute_name_and_warns_unknown():
    text = (
        "Авто/фирма: ООО «ПРИМЕР»\n"
        "ИНН фирмы: 9696000180\n"
        "Идентификатор фирмы для ЭТРН (КОНТУР): 2BM-9696000180-969601001-2026010100000000000000000000000\n"
        "Рег номер: А123ВС77\n"
        "Случайная неизвестная строка без метки\n"
    )
    res = parse_carrier_text(text)
    assert len(res["entities"]) == 1
    assert res["entities"][0]["name"] == "ООО «Пример»"
    assert res["entities"][0]["edo_id"].startswith("2BM-9696000180-969601001")
    assert any("Не понял строку" in w for w in res["warnings"])


def test_free_text_driver_with_two_trucks_gives_a_warning():
    text = "Водитель Примернов Сергей Иванович, машина А123ВС77 и вторая машина В456ЕК78"
    res = parse_driver_text(text)
    assert any("несколько машин" in w for w in res["warnings"])


# --- #43: .docx upload for carrier and driver + accept attribute in UI -------

def test_docx_accepted_in_ui_and_parsed_by_carrier_and_driver_endpoints():
    page = (ROOT / "intake.html").read_text(encoding="utf-8")
    assert 'id="carrier-file" type="file" accept=".pdf,.txt,.docx"' in page
    assert 'id="driver-file" type="file" accept=".pdf,.txt,.docx"' in page
    assert 'id="copy-card-template"' in page

    client = TestClient(app)
    carrier_docx = _make_docx([
        "#ПЕРЕВОЗЧИК",
        "Наименование: ООО «Образец-Ворд»",
        "ИНН: 9696000180",
        "ЭДО id: 2BM-9696000180-969601001-2026010100000000000000000000000",
    ])
    resp_c = client.post(
        "/intake/parse/carrier",
        files={"file": ("carrier.docx", carrier_docx, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
    )
    assert resp_c.status_code == 200
    data_c = resp_c.json()
    assert data_c["entities"][0]["name"] == "ООО «Образец-Ворд»"
    assert data_c["entities"][0]["kpp"] == "969601001"

    driver_docx = _make_docx([
        "#ВОДИТЕЛЬ",
        "ФИО: Образцов Пётр Учебнович",
        "Телефон: +7-000-000-00-07",
        "#ТС",
        "Госномер: А123ВС77",
    ])
    resp_d = client.post(
        "/intake/parse/driver",
        files={"file": ("driver.docx", driver_docx, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
    )
    assert resp_d.status_code == 200
    data_d = resp_d.json()
    assert data_d["driver"]["last_name"] == "Образцов"
    assert data_d["driver"]["plate"] == "А123ВС77"


# --- #46: Defaults keys, signatory_position sync, load.basis, lease warning --

def test_defaults_catalog_has_all_questionnaire_keys_and_syncs_signatory_position():
    for key in (
        "shipper.signatory_position",
        "forwarder.signatory_position",
        "vehicle.make",
        "vehicle.lease_name",
        "vehicle.lease_number",
        "vehicle.lease_date",
        "poa.number",
        "poa.date",
        "loader.position",
        "load.basis",
        "load.point_owner",
    ):
        assert key in DEFAULT_KEYS
    catalog_keys = {item["key"] for item in field_catalog()}
    assert "shipper.signatory_position" in catalog_keys
    assert "load.basis" in catalog_keys

    # Old saved defaults with only forwarder.signatory_position satisfy shipper.signatory_position too
    filled = apply_to_values(
        {"doc.number": "1001", "doc.date": "2026-12-06"},
        {"forwarder.signatory_position": "Генеральный директор", "load.basis": "Поручение экспедитору"},
    )
    assert filled["shipper.signatory_position"] == "Генеральный директор"
    assert filled["load.basis"] == "Поручение экспедитору № 1001 от 06.12.2026"

    # And vice versa: shipper.signatory_position satisfies forwarder.signatory_position
    filled2 = apply_to_values({}, {"shipper.signatory_position": "Менеджер по логистике"})
    assert filled2["forwarder.signatory_position"] == "Менеджер по логистике"

    # Explicit template rule with placeholders
    assert format_load_basis(
        "Поручение экспедитору № {doc.number} от {doc.date}",
        {"doc.number": "42", "doc.date": "2026-12-06"},
    ) == "Поручение экспедитору № 42 от 06.12.2026"


def test_ownership_default_1_warns_when_vehicle_has_lease_hints():
    prepared = prepare(
        {
            "doc_number": "1001",
            "doc_date": "2026-12-06",
            "parties": {"client": {"name": "ООО «ПРИМЕР»", "short_name": "ПРИМЕР", "inn": "9696000180"}},
            "driver": {
                "last_name": "Образцов",
                "first_name": "Пётр",
                "plate": "А123ВС77",
                "note": "Машина в аренде по договору",
            },
            "shipment": {"cargo.name": "панели"},
        },
        EMPTY_DIRECTORY,
        use_profile=False,
        saved={"vehicle.ownership": "1"},
    )
    assert any("признаки аренды/лизинга" in w for w in prepared["warnings"])
