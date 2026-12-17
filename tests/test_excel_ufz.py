"""УФЗ «Образец» → ПЭ, ЭЗЗ and ЭТрН. No real client data."""

import json
import shutil
from datetime import date

import pytest
from openpyxl import load_workbook

from epd_service.adapters.excel import excel_to_card
from epd_service.company_rules import apply_company_rules, split_place_size
from epd_service.generators.etrn import generate_etrn
from epd_service.generators.ezz import generate_ezz
from epd_service.generators.pe1 import generate_pe1
from epd_service.intake.common import parse_schedule
from epd_service.intake.directory import TEMPLATE_PATH
from epd_service.models.shipment import Party, ShipmentCard
from epd_service.xsd_check import validate_xml, xsd_headers
from tests.test_xsd_documents import _card

PROFILE = {
    "name": "ООО «Образец-экспедитор»",
    "inn": "9696000180",
    "kpp": "969601001",
    "ogrn": "1029696000180",
    "ati_code": "ОБР-0001",
    "signatory_fio": "Образцов Артём Учебнович",
    "signatory_position": "Директор",
    "signatory_basis": "Устав",
    "phone": "+7-000-000-00-09",
    "edo_id": "2BM-9696000180-969601001-202601010000000000001",
}

HAND = {
    "doc.number": "ОБРАЗЕЦ-1",
    "doc.date": "23.11.2026",
    "doc.trn_number": "ОБРАЗЕЦ-1",
    "doc.func": "Заказ",
    "doc.operation": "Передача груза водителю",
    "doc.fact_title": "Транспортная накладная, информация грузоотправителя",
    "doc.cargo_docs": "0",
    "contract.name": "Договор транспортной экспедиции",
    "contract.number": "ТЕО-ОБРАЗЕЦ",
    "contract.date": "26.10.2026",
    "client.name": "ООО «Образец-заказчик»",
    "client.inn": "9696000254",
    "client.kpp": "969602001",
    "client.address": "г. Примерск, ул. Образцовая, д. 8",
    "client.phone": "+7-000-000-00-01",
    "client.signatory_fio": "Образцов Пётр Учебнович",
    "client.signatory_position": "Директор",
    "forwarder.name": "ООО «Образец-экспедитор»",
    "forwarder.inn": "9696000180",
    "forwarder.address": "г. Образцов, ул. Учебная, д. 1",
    "forwarder.phone": "+7-000-000-00-09",
    "forwarder.edo_id": "2BM-9696000180-000000000-202601010000000000001",
    "shipper.name": "ООО «Образец-склад»",
    "shipper.inn": "9696000575",
    "shipper.kpp": "969605001",
    "shipper.address": "г. Примерск, ул. Образцовая, д. 8",
    "shipper.phone": "+7-000-000-00-02",
    "shipper.contact_person": "Образцов Иван Учебнович",
    "shipper.signatory_fio": "Образцов Иван Учебнович",
    "shipper.signatory_position": "Кладовщик",
    "consignee.name": "ООО «Образец-получатель»",
    "consignee.inn": "9696000328",
    "consignee.kpp": "969603001",
    "consignee.address": "г. Образцов, ул. Учебная, д. 2",
    "consignee.phone": "+7-000-000-00-04",
    "carrier.name": "ООО «Образец-перевозчик»",
    "carrier.inn": "9696000409",
    "carrier.kpp": "969604001",
    "carrier.address": "г. Образцов, ул. Учебная, д. 3",
    "load.address": "г. Примерск, ул. Образцовая, д. 8",
    "load.date_from": "23.11.2026",
    "load.time_from": "08:00",
    "load.time_to": "14:30",
    "unload.address": "г. Образцов, ул. Учебная, д. 2",
    "unload.date_from": "24.11.2026",
    "unload.time_from": "09:00",
    "unload.time_to": "18:00",
    "cargo.name": "оборудование",
    "cargo.places": 4,
    "cargo.weight_gross_kg": 1234.5,
    "cargo.dimensions": "130*80*170",
    "cargo.value_rub": 10000,
    "cargo.marking": "Отсутствует",
    "cargo.condition": "Без видимых повреждений",
    "cargo.packaging": "паллеты",
    "cargo.package_code": "PX",
    "cargo.volume_m3": 40,
    "cargo.food_flag": "нет",
    "cargo.origin_country": "643",
    "cargo.origin_country_name": "Россия",
    "cargo.dangerous": "0",
    "cargo.restricted": "0",
    "cargo.state_system": "0",
    "cargo.has_packaging": "0",
    "cargo.has_hs_code": "0",
    "cargo.mass_method": "01",
    "cargo.distributable": "0",
    "cargo.divisible": "0",
    "cargo.special_conditions": "ремни",
    "address.country_code": "643",
    "address.country_name": "Россия",
    "doc.vehicle_count": 1,
    "vehicle.kind": "1",
    "vehicle.body_type": "тент",
    "vehicle.make": "ГАЗ 3302",
    "vehicle.plate": "А000АА77",
    "vehicle.ownership": "1",
    "vehicle.capacity_t": 20,
    "vehicle.volume_m3": 82,
    "driver.last_name": "Образцов",
    "driver.first_name": "Дмитрий",
    "driver.middle_name": "Учебнович",
    "driver.phone": "+7-000-000-00-03",
    "roles.go_is_forwarder": "1",
    "roles.loader_same_as_go": "2",
    "roles.owner_same_as_go": "2",
    "roles.notify_on_arrival": "0",
    "roles.redirect_party": "Грузоотправитель",
    "signer.authority": "1",
    "signer.status": "1",
}


def test_bad_clock_does_not_become_thirty_and_does_not_raise():
    parsed = parse_schedule("8 до 14-30 пят 13-00")
    assert parsed["time_from"] == "08:00"
    assert parsed["time_to"] == "14:30"
    assert "30:00" not in (parsed["time_from"], parsed["time_to"])
    assert parse_schedule("11,00")["time_from"] == "11:00"
    assert parse_schedule("11.00")["time_from"] == "11:00"
    assert parse_schedule("18.11.26 с 11-17 обед 13-14")["time_from"] == "11:00"
    assert parse_schedule("18.11.26 с 11-17 обед 13-14")["time_to"] == "17:00"
    assert parse_schedule("до 20.11.26 Режим 8-17")["time_from"] == "08:00"
    assert parse_schedule("до 20.11.26 Режим 8-17")["time_to"] == "17:00"
    assert parse_schedule("30:00")["time_from"] == ""
    assert split_place_size("130*80*170") == (1.3, 0.8, 1.7)


def test_profile_covers_the_forwarder_with_the_same_inn(monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    card = _card(
        forwarder=Party(name="ООО «Образец-экспедитор»", inn="9696000180", address="адрес из файла"),
    )
    apply_company_rules(card)
    assert card.forwarder.kpp == "969601001"
    assert card.forwarder.ogrn == "1029696000180"
    assert card.forwarder.ati_code == "ОБР-0001"
    assert card.forwarder.signer == "Образцов Артём Учебнович"
    assert card.forwarder.address == "адрес из файла"

    other = _card()
    apply_company_rules(other)
    assert other.forwarder.kpp == "969601001"
    stranger = Party(name="ООО «Чужой»", inn="9696000409", kpp="969604001")
    card.forwarder = stranger
    apply_company_rules(card)
    assert card.forwarder.name == "ООО «Чужой»"
    assert card.forwarder.kpp == "969604001"


def test_kpp_is_taken_from_the_edo_id():
    card = _card(forwarder=Party(
        name="ООО «Образец-экспедитор»",
        inn="9696000180",
        edo_id="2BM-9696000180-969601001-202601010000000000001",
    ))
    apply_company_rules(card)
    assert card.forwarder.kpp == "969601001"


def test_three_xml_from_a_hand_filled_template(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    path = _fill(tmp_path / "hand.xlsm", HAND)
    card = excel_to_card(str(path))
    apply_company_rules(card)
    assert card.cargo_items[0].weight_net == pytest.approx(1224.5)
    assert card.cargo_items[0].length_m == pytest.approx(1.3)
    assert card.cargo_items[0].width_m == pytest.approx(0.8)
    assert card.cargo_items[0].height_m == pytest.approx(1.7)
    assert card.carrier.phone == "+7-000-000-00-03"
    _assert_three(card)
    assert 'ВрОтгр="08:00-14:30+03:00"' in generate_pe1(card)
    assert 'Функция="Заказ"' in generate_ezz(card)
    etrn = generate_etrn(card)
    assert "СвЗак" in etrn
    assert "РекЛицПогрГр" in etrn
    assert "Поручение экспедитору № ОБРАЗЕЦ-1 от 23.11.2026" in etrn
    assert "РекВладИнф" in etrn
    assert 'СтатПодп="1"' in etrn
    assert 'ТипВлад="1"' in etrn
    assert "9696000180" in etrn.split("РекИдентГО", 1)[1][:800]


def test_printed_literals_override_dannye_and_pass_xsd(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    values = dict(HAND)
    values["contract.number"] = "НЕ-ТОТ"
    values["contract.date"] = "01.01.2020"
    values["load.time_from"] = "09:00"
    values["load.time_to"] = "10:00"
    values["vehicle.make"] = "ГАЗ"
    values["shipper.contact_person"] = "не тот контакт"
    values["client.signatory_fio"] = "Образцов Пётр Учебнович"
    path = _fill(tmp_path / "printed.xlsm", values, printed=True)
    card = excel_to_card(str(path))
    text = " ".join(card.warnings)
    assert "взято с печатного листа" in text
    assert "«1. Поручение»!C4" in text
    assert card.contract_number == "ТЕО-ОБРАЗЕЦ"
    assert card.contract_date == date(2026, 10, 26)
    assert card.loading_time_from == "08:00"
    assert card.loading_time_to == "14:30"
    assert card.vehicle_make == "МАЗ"
    assert card.vehicle_body_type == "тентованный"
    assert card.vehicle_plate == "А000АА77"
    assert card.driver_last_name == "Образцов"
    assert card.driver_first_name == "Дмитрий"
    assert card.shipper.contact_person == "Образцова Анна Учебновна"
    assert card.shipper.phone == "+7-000-000-00-08"
    assert "пят" in text
    _assert_three(card)

    card.customer.signer = ""
    draft = generate_pe1(card)
    assert "<ФИО />" in draft or "<ФИО/>" in draft
    headers = xsd_headers("pe1", draft, "utf-8")
    assert headers["X-Xsd-Validation"] == "draft: пустой подписант"
    signed = _fill(tmp_path / "signed.xlsm", HAND)
    signed_card = excel_to_card(str(signed))
    signed_xml = generate_pe1(signed_card)
    assert xsd_headers("pe1", signed_xml, "utf-8")["X-Xsd-Validation"] == "passed"


def _assert_three(card: ShipmentCard) -> None:
    documents = (
        ("pe1", generate_pe1(card), "utf-8"),
        ("ezz", generate_ezz(card), "windows-1251"),
        ("etrn", generate_etrn(card), "windows-1251"),
    )
    for name, xml, encoding in documents:
        result = validate_xml(name, xml, encoding)
        assert result["ok"] is True, (name, result["errors"])


def _fill(path, values, *, printed=False):
    shutil.copy(TEMPLATE_PATH, path)
    workbook = load_workbook(path, keep_vba=True)
    sheet = workbook["ДАННЫЕ"]
    index = {}
    for row in range(1, sheet.max_row + 1):
        key = str(sheet.cell(row, 1).value or "").strip()
        if key:
            index[key] = row
    for key, value in values.items():
        if key not in index:
            raise AssertionError(key)
        sheet.cell(index[key], 3).value = value
    if printed:
        order = workbook["1. Поручение"]
        order["C4"] = "ТЕО-ОБРАЗЕЦ"
        order["D4"] = "26.10.2026"
        order["B15"] = "Образцова Анна Учебновна"
        order["B16"] = "+7-000-000-00-08"
        order["B18"] = "8 до 14-30 пят 13-00"
        order["G34"] = "МАЗ, тентованный"
        order["G35"] = "А000АА77"
        order["G36"] = "Образцов Дмитрий Учебнович"
        order["G38"] = "+7-000-000-00-03"
    workbook.save(path)
    workbook.close()
    return path
