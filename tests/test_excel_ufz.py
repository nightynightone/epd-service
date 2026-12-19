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


def test_old_ufz_is_read_by_labels(tmp_path):
    import xlwt

    path = tmp_path / "old-ufz.xls"
    book = xlwt.Workbook()
    sheet = book.add_sheet("1. Поручение")
    sheet.write(0, 4, "ОБР-77")
    sheet.write(2, 0, "Поручение экспедитору № ОБР-77")
    sheet.write(3, 0, "15.03.2026")
    sheet.write(4, 0, "Заказчик")
    sheet.write(4, 1, 'ООО "Образец-заказчик", ИНН 9696000254, КПП 969602001')
    sheet.write(5, 0, "Исполнитель")
    sheet.write(5, 1, 'ООО "Образец-экспедитор", ИНН 9696000180, КПП 969601001')
    sheet.write(10, 0, "Грузоотправитель")
    sheet.write(11, 0, "Наименование")
    sheet.write(11, 1, 'ООО "Образец-склад", ИНН 9696000575')
    sheet.write(12, 0, "Конт.лицо")
    sheet.write(12, 1, "Образцов Иван Учебнович")
    sheet.write(13, 0, "Телефон")
    sheet.write(13, 1, "+7-000-000-00-02")
    sheet.write(14, 0, "Адрес погрузки")
    sheet.write(14, 1, "г. Примерск, ул. Образцовая, д. 8")
    sheet.write(15, 0, "Дата/время погрузки")
    sheet.write(15, 1, "15.03.2026 с 9 до 12")
    sheet.write(19, 0, "5. Транспорт")
    sheet.write(20, 0, "Машина")
    sheet.write(20, 1, "ГАЗ А000АА77")
    sheet.write(21, 0, "Водитель")
    sheet.write(21, 1, "Образцов Дмитрий Учебнович")
    sheet.write(22, 0, "Телефон")
    sheet.write(22, 1, "+7-000-000-00-03")
    sheet.write(29, 0, "Договор-заявка ТЭ")
    sheet.write(30, 0, "Перевозчик")
    sheet.write(30, 1, 'ООО "Образец-перевозчик", ИНН 9696000409')
    sheet.write(31, 0, "Код в АТИ")
    sheet.write(31, 1, "ОБР-77")
    sheet.write(32, 0, "Ставка")
    sheet.write(32, 1, "15000")
    sheet.write(39, 0, "Письмо")
    sheet.write(39, 1, "Это сопроводительное письмо, не реквизит.")
    book.save(str(path))

    card = excel_to_card(str(path))
    assert card.number == "ОБР-77"
    assert card.date == date(2026, 3, 15)
    assert card.customer.inn == "9696000254"
    assert card.forwarder.inn == "9696000180"
    assert card.shipper.inn == "9696000575"
    assert card.shipper.contact_person == "Образцов Иван Учебнович"
    assert "Образцовая" in card.loading_address
    assert card.loading_time_from == "09:00"
    assert card.loading_time_to == "12:00"
    assert card.vehicle_plate == "А000АА77"
    assert card.driver_last_name == "Образцов"
    assert card.driver_phone == "+7-000-000-00-03"
    assert card.carrier is not None
    assert card.carrier.inn == "9696000409"
    assert card.carrier.ati_code == "ОБР-77"
    assert card.freight_rate == 15000
    assert "письмо" not in card.customer.name.casefold()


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


def _drop_cached(path, sheet_xml, cell):
    """Remove the cached result of a formula, as a writer without a cache does."""
    import re
    import zipfile

    source = zipfile.ZipFile(path)
    items = [(item, source.read(item.filename)) for item in source.infolist()]
    source.close()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for item, data in items:
            if item.filename == sheet_xml:
                text = data.decode("utf-8")
                text = re.sub(
                    r'(<c r="%s"[^>]*>(?:<f[^>]*>[^<]*</f>|<f[^>]*/>))<v>[^<]*</v>' % cell,
                    r"\1",
                    text,
                )
                data = text.encode("utf-8")
            target.writestr(item, data)


def test_printed_order_number_fills_doc_number_without_a_cached_formula(tmp_path):
    path = _fill(tmp_path / "number.xlsm", HAND)
    workbook = load_workbook(path, keep_vba=True)
    workbook["1. Поручение"]["E1"] = "ОБРАЗЕЦ-77"
    workbook.save(path)
    workbook.close()
    _drop_cached(path, "xl/worksheets/sheet1.xml", "C14")
    card = excel_to_card(str(path))
    assert card.number == "ОБРАЗЕЦ-77"
    text = " ".join(card.warnings)
    assert "E1 не разобрали" not in text


def test_printed_overrides_are_listed_in_one_line(tmp_path):
    path = _fill(tmp_path / "printed-line.xlsm", HAND, printed=True)
    workbook = load_workbook(path, keep_vba=True)
    workbook["1. Поручение"]["E1"] = "ОБРАЗЕЦ-1"
    workbook.save(path)
    workbook.close()
    card = excel_to_card(str(path))
    lines = [
        w for w in card.warnings
        if w.startswith("взято с печатного листа") and ":" not in w.split("!", 1)[1]
    ]
    assert len(lines) == 1
    assert "«1. Поручение»!E1, C4" in lines[0]
    assert ", B18," in lines[0]


def test_unload_dash_clock_is_read_and_bad_clock_names_the_cell(tmp_path):
    values = dict(HAND)
    values["unload.time_to"] = "14-30"
    card = excel_to_card(str(_fill(tmp_path / "dash.xlsm", values)))
    assert card.unloading_time_to == "14:30"

    values["unload.time_to"] = "30:00"
    card = excel_to_card(str(_fill(tmp_path / "bad.xlsm", values)))
    assert card.unloading_time_to is None
    text = " ".join(card.warnings)
    assert "Выгрузка → Время по («ДАННЫЕ»!C36)" in text
    assert "не разобрали время «30:00»" in text


FORMAT_DEFAULT_KEYS = (
    "cargo.marking",
    "cargo.origin_country",
    "cargo.origin_country_name",
    "cargo.dangerous",
    "cargo.restricted",
    "cargo.state_system",
    "cargo.has_hs_code",
    "cargo.package_code",
    "address.country_code",
    "address.country_name",
    "vehicle.kind",
    "roles.go_is_forwarder",
    "roles.loader_same_as_go",
    "roles.owner_same_as_go",
    "signer.authority",
    "doc.operation",
    "doc.fact_title",
)


def test_format_defaults_fill_an_empty_ufz_and_pass_xsd(tmp_path, monkeypatch):
    from epd_service.adapters.epd_sheet import ensure_document_ready

    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    values = {key: value for key, value in HAND.items() if key not in FORMAT_DEFAULT_KEYS}
    card = excel_to_card(str(_fill(tmp_path / "defaults.xlsm", values)))
    for kind in ("pe1", "ezz", "etrn"):
        ensure_document_ready(card, kind)
    _assert_three(card)
    pe = generate_pe1(card)
    assert "<Марк>Отсутствует</Марк>" in pe
    assert 'КодСтр="643"' in pe and 'НаимСтран="Россия"' in pe
    assert 'ВидТС="1"' in pe
    assert 'ПрзОпаснГруз="0"' in pe and 'НалКодТовНом="0"' in pe
    assert 'СпосПодтПолном="1"' in pe
    etrn = generate_etrn(card)
    assert 'ГОЭксп="1"' in etrn
    assert 'СовпГОП="2"' in etrn and 'СовпГОВ="2"' in etrn
    assert 'ВидТар="8A"' in etrn
    assert "Транспортная накладная, информация грузоотправителя" in etrn


def test_a_typed_value_wins_over_the_format_default(tmp_path):
    values = dict(HAND)
    values["cargo.marking"] = "Образец-маркировка"
    values["cargo.package_code"] = "PX"
    card = excel_to_card(str(_fill(tmp_path / "typed.xlsm", values)))
    apply_company_rules(card)
    assert card.cargo_items[0].marking == "Образец-маркировка"
    assert card.cargo_items[0].package_code == "PX"


def test_latin_address_gets_no_country_default():
    card = _card(address_country_code=None, address_country_name=None, unloading_address="Examplestrasse 1, Musterstadt")
    apply_company_rules(card)
    assert not card.address_country_code


def test_contract_name_from_b4_without_number(tmp_path):
    values = dict(HAND)
    values.pop("contract.name")
    path = _fill(tmp_path / "b4.xlsm", values, printed=True)
    workbook = load_workbook(path, keep_vba=True)
    workbook["1. Поручение"]["B4"] = "Договор ТЭО №/от"
    workbook.save(path)
    workbook.close()
    card = excel_to_card(str(path))
    assert card.contract_name == "Договор ТЭО"
    assert card.contract_number == "ТЕО-ОБРАЗЕЦ"


def test_partner_card_caption_is_dropped_from_the_name(tmp_path):
    from epd_service.adapters.epd_sheet import ensure_document_ready

    values = dict(HAND)
    values["carrier.name"] = (
        "Карта Партнера Полное наименование Индивидуальный предприниматель "
        "Образцов Пётр Учебнович Краткое наименование ИП Образцов П.У."
    )
    values["carrier.inn"] = "969600018425"
    values.pop("carrier.kpp")
    card = excel_to_card(str(_fill(tmp_path / "card.xlsm", values)))
    assert card.carrier.name.startswith("Индивидуальный предприниматель Образцов")
    assert "Краткое" not in card.carrier.name
    assert card.carrier.is_individual
    try:
        ensure_document_ready(card, "ezz")
    except Exception as exc:  # other keys are complete; only the type check matters
        assert "Подтвердите тип" not in str(exc)


def test_etrn_without_customer_phone_leaves_out_svzak(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    values = dict(HAND)
    values.pop("client.phone")
    card = excel_to_card(str(_fill(tmp_path / "nophone.xlsm", values)))
    etrn = generate_etrn(card)
    assert "СвЗак" not in etrn
    assert validate_xml("etrn", etrn, "windows-1251")["ok"] is True
    assert any("СвЗак" in warning for warning in card.warnings)


def test_missing_fields_name_the_ufz_cell(tmp_path):
    import re

    from epd_service.adapters.epd_sheet import ensure_document_ready
    from epd_service.adapters.excel import ExcelTemplateError

    values = dict(HAND)
    for key in ("vehicle.plate", "driver.last_name"):
        values.pop(key)
    card = excel_to_card(str(_fill(tmp_path / "cells.xlsm", values)))
    with pytest.raises(ExcelTemplateError) as caught:
        ensure_document_ready(card, "etrn")
    text = str(caught.value)
    assert text.startswith("Не заполнены обязательные поля")
    assert re.search(r"«ДАННЫЕ»!C\d+ «Госномер тягача»", text)
    assert "«1. Поручение»!G36" in text
    assert "/intake" not in text


APPROVED_KEYS = (
    "cargo.food_flag",
    "cargo.condition",
    "cargo.mass_method",
    "cargo.distributable",
    "cargo.divisible",
    "roles.redirect_party",
    "vehicle.body_type",
    "vehicle.capacity_t",
    "vehicle.volume_m3",
)


def test_approved_defaults_fill_empty_fields_with_a_warning(tmp_path, monkeypatch):
    from epd_service.adapters.epd_sheet import ensure_document_ready
    from epd_service.company_rules import DEFAULTS_NOTE

    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    values = {key: value for key, value in HAND.items() if key not in APPROVED_KEYS}
    card = excel_to_card(str(_fill(tmp_path / "approved.xlsm", values)))
    for kind in ("pe1", "ezz", "etrn"):
        ensure_document_ready(card, kind)
    _assert_three(card)
    item = card.cargo_items[0]
    assert item.food_flag == "нет"
    assert item.condition == "Без видимых повреждений"
    assert item.mass_method == "03"
    assert item.distributable == "0" and item.divisible == "0"
    assert card.redirect_party == "Грузоотправитель"
    assert card.vehicle_body_type == "грузовой"
    ezz = generate_ezz(card)
    assert 'ПрвзПищПрод="нет"' in ezz
    assert 'МетОпрМасс="03"' in ezz
    assert 'Тип="грузовой"' in ezz
    notes = [w for w in card.warnings if w.startswith(DEFAULTS_NOTE)]
    assert len(notes) == 1
    assert "пищевой груз — нет" in notes[0]
    assert "делимость 0" in notes[0]


def test_file_values_win_over_the_approved_defaults(tmp_path):
    from epd_service.company_rules import DEFAULTS_NOTE

    values = dict(HAND)
    values.update({
        "cargo.condition": "Образец: упаковка помята",
        "cargo.mass_method": "01",
        "roles.redirect_party": "Грузополучатель",
        "vehicle.body_type": "тент",
    })
    card = excel_to_card(str(_fill(tmp_path / "typed-approved.xlsm", values)))
    apply_company_rules(card)
    assert card.cargo_items[0].condition == "Образец: упаковка помята"
    assert card.cargo_items[0].mass_method == "01"
    assert card.redirect_party == "Грузополучатель"
    assert card.vehicle_body_type == "тент"
    notes = [w for w in card.warnings if w.startswith(DEFAULTS_NOTE)]
    assert all("состояние" not in note and "тип кузова" not in note for note in notes)


def test_signatory_is_not_defaulted(tmp_path, monkeypatch):
    from epd_service.adapters.epd_sheet import ensure_document_ready
    from epd_service.adapters.excel import ExcelTemplateError

    monkeypatch.delenv("EPD_COMPANY_PROFILE", raising=False)
    values = dict(HAND)
    for key in ("forwarder.signatory_fio", "forwarder.signatory_position", "shipper.signatory_fio", "shipper.signatory_position"):
        values.pop(key, None)
    card = excel_to_card(str(_fill(tmp_path / "nosigner.xlsm", values)))
    with pytest.raises(ExcelTemplateError) as caught:
        ensure_document_ready(card, "ezz")
    assert "Подписант" in str(caught.value)
    assert "профиле компании" in str(caught.value)


def test_pe1_draft_downloads_twice_after_readiness(tmp_path, monkeypatch):
    from urllib.parse import unquote

    from fastapi.testclient import TestClient

    from epd_service.api.main import app, shipments
    from tests.session_login import login_work

    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    values = dict(HAND)
    values.pop("client.signatory_fio", None)
    path = _fill(tmp_path / "draft-download.xlsm", values)
    shipments.clear()
    with TestClient(app) as client:
        login_work(client, monkeypatch)
        with path.open("rb") as handle:
            created = client.post("/shipments/from-excel", files={"file": ("draft.xlsm", handle, "application/octet-stream")})
        assert created.status_code == 200, created.text
        sid = created.json()["id"]
        client.post(f"/shipments/{sid}/documents/readiness")
        for _ in range(2):
            response = client.post(f"/shipments/{sid}/documents/pe1")
            assert response.status_code == 200, response.text
            assert unquote(response.headers["x-xsd-validation"]) == "draft: пустой подписант"
            assert b"<\xd0\xa4\xd0\x98\xd0\x9e" in response.content
    shipments.clear()


def _resave_as_array_formulas(source, target, *, literal_cells=()):
    """Rewrite formulas the way Google Sheets and some converters do.

    Every formula becomes ``<f t="array">`` without the leading ``=``, sheet
    names get quotes, and ``literal_cells`` are replaced by a displayed value.
    """
    import re
    import zipfile

    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")

                def to_array(match):
                    ref = re.search(r'r="([A-Z]+\d+)"', match.group(1)).group(1)
                    formula = re.sub(r"(?<!')\bДАННЫЕ!", "'ДАННЫЕ'!", match.group(2))
                    return '%s<f t="array" ref="%s">%s</f>' % (match.group(1), ref, formula)

                text = re.sub(r'(<c r="[A-Z]+\d+"[^>]*>)<f(?: [^>]*)?>([^<]*)</f>', to_array, text)
                for sheet_xml, coord, value in literal_cells:
                    if item.filename != sheet_xml:
                        continue
                    text = re.sub(
                        r'<c r="%s"([^>]*?)(?:/>|>.*?</c>)' % coord,
                        lambda m: '<c r="%s"%s t="inlineStr"><is><t>%s</t></is></c>'
                        % (coord, re.sub(r'\s*t="[^"]*"', "", m.group(1)), value),
                        text,
                        count=1,
                    )
                data = text.encode("utf-8")
            zout.writestr(item, data)
    return target


def test_xlsx_with_array_formulas_still_reads_the_print_sheet(tmp_path):
    from openpyxl.worksheet.formula import ArrayFormula

    values = dict(HAND)
    values["contract.number"] = "/от"
    values["load.time_from"] = ""
    base = _fill(tmp_path / "printed.xlsm", values, printed=True)
    path = _resave_as_array_formulas(
        base,
        tmp_path / "printed-array.xlsx",
        literal_cells=[
            ("xl/worksheets/sheet2.xml", "D18", "01.01.2026  с 14:00 до 30:00"),
            ("xl/worksheets/sheet2.xml", "A45", "Прошу выставить счет"),
            ("xl/worksheets/sheet7.xml", "B2", "Образец"),
        ],
    )
    workbook = load_workbook(path)
    assert isinstance(workbook["1. Поручение"]["D5"].value, ArrayFormula)
    assert workbook["1. Поручение"]["D18"].value == "01.01.2026  с 14:00 до 30:00"
    workbook.close()

    card = excel_to_card(str(path))
    text = " ".join(card.warnings)
    assert "взято с печатного листа" in text
    assert "«1. Поручение»!B18" in text
    assert "не разобрали, значение не перенесено" not in text
    assert "«/от»" not in text
    assert card.contract_number == "ТЕО-ОБРАЗЕЦ"
    assert card.loading_time_from == "08:00"
    assert card.driver_last_name == "Образцов"
    assert card.shipper.phone == "+7-000-000-00-08"


def test_xlsx_saved_without_formulas_is_recognised_by_its_captions(tmp_path):
    import re
    import zipfile
    from xml.sax.saxutils import escape

    values = dict(HAND)
    values["contract.number"] = "/от"
    values["load.time_from"] = ""
    base = _fill(tmp_path / "printed.xlsm", values, printed=True)
    cached = load_workbook(base, data_only=True, keep_vba=True)
    shown = {
        name: {c.coordinate: c.value for row in cached[name].iter_rows() for c in row}
        for name in ("1. Поручение", "Договор-заявка ТЭ")
    }
    cached.close()
    path = tmp_path / "values-only.xlsx"
    with zipfile.ZipFile(base) as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sheet = {"xl/worksheets/sheet2.xml": "1. Поручение", "xl/worksheets/sheet7.xml": "Договор-заявка ТЭ"}.get(item.filename)
            if sheet:
                text = data.decode("utf-8")

                def drop(match, sheet=sheet):
                    ref = re.search(r'r="([A-Z]+\d+)"', match.group(1)).group(1)
                    attrs = re.sub(r'\s*t="[^"]*"', "", match.group(2))
                    value = shown[sheet].get(ref)
                    if value is None:
                        return '<c r="%s"%s/>' % (ref, attrs)
                    if isinstance(value, (int, float)):
                        return '<c r="%s"%s><v>%s</v></c>' % (ref, attrs, value)
                    return '<c r="%s"%s t="inlineStr"><is><t>%s</t></is></c>' % (ref, attrs, escape(str(value)))

                text = re.sub(
                    r'(<c r="[A-Z]+\d+")([^>]*?)>\s*<f(?: [^>]*)?(?:/>|>.*?</f>)(?:<v>[^<]*</v>)?\s*</c>',
                    drop,
                    text,
                    flags=re.S,
                )
                data = text.encode("utf-8")
            zout.writestr(item, data)
    workbook = load_workbook(path)
    assert not any(
        isinstance(c.value, str) and c.value.startswith("=")
        for row in workbook["1. Поручение"].iter_rows()
        for c in row
    )
    workbook.close()

    card = excel_to_card(str(path))
    assert "взято с печатного листа" in " ".join(card.warnings)
    assert card.contract_number == "ТЕО-ОБРАЗЕЦ"
    assert card.loading_time_from == "08:00"
    assert card.driver_last_name == "Образцов"


def test_fact_arrival_falls_back_to_load_time_when_rows_are_missing(tmp_path):
    path = _fill(tmp_path / "no-fact-rows.xlsm", HAND, printed=True)
    workbook = load_workbook(path, keep_vba=True)
    sheet = workbook["ДАННЫЕ"]
    for row in range(sheet.max_row, 0, -1):
        if str(sheet.cell(row, 1).value or "").strip() in ("load.arrived_at", "load.departed_at"):
            sheet.delete_rows(row)
    workbook.save(path)
    workbook.close()
    card = excel_to_card(str(path))
    apply_company_rules(card)
    assert card.loading_time_from
    assert card.loading_arrived_at
    assert card.loading_departed_at
    assert card.loading_time_from in card.loading_arrived_at
    assert card.loading_arrived_at == card.loading_departed_at
    xml = generate_etrn(card)
    assert validate_xml("etrn", xml, "windows-1251")["ok"] is True


def test_ip_fio_has_no_guillemets():
    from epd_service.adapters.excel import _parse_party
    from epd_service.intake.common import parse_enterprise_card

    parsed_ip = parse_enterprise_card(
        "ИНДИВИДУАЛЬНЫЙ ПРЕДПРИНИМАТЕЛЬ ОБРАЗЦОВА АННА УЧЕБНОВНА; ИНН: 969600040967; ОГРНИП: 323960000000001"
    )
    assert parsed_ip is not None
    assert parsed_ip["name"] == "ИП ОБРАЗЦОВА АННА УЧЕБНОВНА"
    assert "«" not in parsed_ip["name"] and "»" not in parsed_ip["name"]

    parsed_org = parse_enterprise_card(
        "ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ ОБРАЗЕЦ; ИНН: 9696000254"
    )
    assert parsed_org is not None
    assert parsed_org["name"] == "ООО «ОБРАЗЕЦ»"

    party = _parse_party("ИП «ОБРАЗЦОВА АННА УЧЕБНОВНА»", "969600040967", is_ip=True)
    assert (party.last_name, party.first_name, party.middle_name) == ("ОБРАЗЦОВА", "АННА", "УЧЕБНОВНА")


def test_client_phone_inherited_from_shipper_when_inn_matches(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    values = dict(HAND)
    values.pop("client.phone")
    values["shipper.inn"] = values["client.inn"]
    values["shipper.kpp"] = values["client.kpp"]
    card = excel_to_card(str(_fill(tmp_path / "same-inn.xlsm", values)))
    assert card.customer.phone == HAND["shipper.phone"]

    pe1 = generate_pe1(card)
    client_block = pe1.split("<СвКлнт>", 1)[1].split("</СвКлнт>", 1)[0]
    assert HAND["shipper.phone"] in client_block
    assert validate_xml("pe1", pe1, "utf-8")["ok"] is True

    etrn = generate_etrn(card)
    assert "<СвЗак>" in etrn
    svzak = etrn.split("<СвЗак>", 1)[1].split("</СвЗак>", 1)[0]
    assert HAND["shipper.phone"] in svzak
    assert validate_xml("etrn", etrn, "windows-1251")["ok"] is True


def test_delivery_datetime_uses_window_start_in_ezz_and_etrn(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    values = dict(HAND)
    values["unload.date_from"] = "24.11.2026"
    values["unload.time_from"] = "09:00"
    values["unload.time_to"] = "18:00"
    card = excel_to_card(str(_fill(tmp_path / "delivery-dt.xlsm", values)))

    ezz = generate_ezz(card)
    assert 'Опер="Выгрузка"' in ezz
    assert 'ДатВрОпер="24.11.2026T09:00:00+03:00"' in ezz
    assert 'НалКоорТочВрОпер="0"' in ezz
    assert validate_xml("ezz", ezz, "windows-1251")["ok"] is True

    etrn = generate_etrn(card)
    assert 'ДатВрДостГр="24.11.2026T09:00:00+03:00"' in etrn
    assert 'НалКоорТочВрДост="0"' in etrn
    assert validate_xml("etrn", etrn, "windows-1251")["ok"] is True


def test_etrn_redirect_contact_uses_go_party_phone(tmp_path, monkeypatch):
    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    card = excel_to_card(str(_fill(tmp_path / "redirect-phone.xlsm", HAND)))
    etrn = generate_etrn(card)
    svpa = etrn.split("<СвПА ", 1)[1].split("</СвПА>", 1)[0]
    assert 'ЛицоПА="Грузоотправитель"' in svpa
    assert HAND["forwarder.phone"] in svpa
    assert HAND["shipper.phone"] not in svpa
    assert validate_xml("etrn", etrn, "windows-1251")["ok"] is True


def test_clean_party_address_strips_partner_card_junk(tmp_path, monkeypatch):
    from epd_service.intake.common import clean_party_address

    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    dirty = (
        "регистрации 101000, г. Образцов, ул. Учебная, д. 3 "
        "Фактический адрес 102000, г. Примерск, ул. Запасная, д. 9 "
        "электронной почты sample@example.invalid Контактный телефон +7-000-000-00-05"
    )
    assert clean_party_address(dirty) == "101000, г. Образцов, ул. Учебная, д. 3"
    with_inn = "101000, г. Образцов, ул. Учебная, д. 8, офис 1. ИНН 9696000254, КПП 969602001, ОГРН 1234567890123"
    assert clean_party_address(with_inn) == "101000, г. Образцов, ул. Учебная, д. 8, офис 1."

    values = dict(HAND)
    values["carrier.address"] = dirty
    card = excel_to_card(str(_fill(tmp_path / "dirty-addr.xlsm", values)))
    assert card.carrier.address == "101000, г. Образцов, ул. Учебная, д. 3"
    etrn = generate_etrn(card)
    assert "Фактический адрес" not in etrn
    assert "sample@example.invalid" not in etrn
    assert validate_xml("etrn", etrn, "windows-1251")["ok"] is True


def test_intake_overlays_profile_when_forwarder_comes_from_order(monkeypatch):
    from epd_service.intake.assemble import prepare

    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    prepared = prepare(
        {
            "parties": {
                "client": {"name": "ООО «Образец-заказчик»", "inn": "9696000254"},
                "forwarder": {"name": "ООО «Образец-экспедитор»", "inn": "9696000180"},
            },
            "shipment": {},
        },
        {"counterparties": [], "drivers": []},
        use_profile=True,
        saved={},
    )
    assert prepared["projected"]["forwarder.signatory_fio"] == PROFILE["signatory_fio"]
    assert prepared["projected"]["forwarder.signatory_position"] == PROFILE["signatory_position"]
    for doc in ("ezz", "etrn"):
        missing_keys = {item["key"] for item in prepared["missing"][doc]["fields"]}
        assert "shipper.signatory_fio" not in missing_keys
        assert "shipper.signatory_position" not in missing_keys


def test_empty_contract_name_defaults_to_dogovor_teo(tmp_path, monkeypatch):
    from epd_service.company_rules import DEFAULTS_NOTE
    from epd_service.intake.assemble import prepare

    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    values = dict(HAND)
    values["contract.name"] = ""
    card = excel_to_card(str(_fill(tmp_path / "default-contract.xlsm", values)))
    assert card.contract_name == "Договор ТЭО"
    notes = [w for w in card.warnings if w.startswith(DEFAULTS_NOTE)]
    assert any("Договор ТЭО" in note for note in notes)

    prepared = prepare(
        {"parties": {"client": {"name": "ООО «Образец-заказчик»", "inn": "9696000254"}}, "shipment": {}},
        {"counterparties": [], "drivers": []},
        use_profile=True,
        saved={},
    )
    pe1_missing = {item["key"] for item in prepared["missing"]["pe1"]["fields"]}
    assert "contract.name" not in pe1_missing


def test_old_xls_with_row6_customer_and_te_sheet_generates_three_xmls(tmp_path, monkeypatch):
    import xlwt

    monkeypatch.setenv("EPD_COMPANY_PROFILE", json.dumps(PROFILE, ensure_ascii=False))
    path = tmp_path / "old-row6.xls"
    book = xlwt.Workbook()

    p1 = book.add_sheet("1. Поручение")
    p1.write(0, 4, 4400001)
    p1.write(2, 0, "ПОРУЧЕНИЕ ЭКСПЕДИТОРУ №4400001")
    p1.write(3, 1, "Договор ТЭО №/от")
    p1.write(3, 2, 47)
    p1.write(3, 3, "24.05.2021")
    p1.write(4, 0, "17.12.2026")
    p1.write(4, 3, "г. Образцов")
    p1.write(5, 0, "Заказчик:")
    p1.write(
        5,
        1,
        'ООО "Образец-заказчик", Юридический адрес: 101000, г. Примерск, ул. Образцовая, д. 8 '
        'ИНН 9696000254, КПП 969602001, ОГРН 1217800052029',
    )
    p1.write(5, 2, "Исполнитель (Экспедитор):")
    p1.write(
        5,
        3,
        'ООО "Образец-экспедитор", ИНН 9696000180, 101000, г. Образцов, ул. Учебная, д. 1 '
        'Телефон: +7-000-000-00-09',
    )
    p1.write(10, 0, "Особые условия:")
    p1.write(10, 1, "нет")
    p1.write(11, 0, "1. Грузоотправитель")
    p1.write(11, 2, "2. Грузополучатель")
    p1.write(12, 0, "Наименование:")
    p1.write(
        12,
        1,
        'ООО "Образец-заказчик", Юридический адрес: 101000, г. Примерск, ул. Образцовая, д. 8 '
        'ИНН 9696000254, КПП 969602001',
    )
    p1.write(12, 2, "Наименование:")
    p1.write(
        12,
        3,
        'ООО «Образец-получатель» 101000, Примерная область, г. Примерск, ул. Учебная, д. 2\n'
        'ИНН 9696000328 КПП 969603001',
    )
    p1.write(14, 0, "Конт.лицо:")
    p1.write(14, 1, "Образцов Иван Учебнович")
    p1.write(15, 0, "Телефон:")
    p1.write(15, 1, "+7-000-000-00-02")
    p1.write(15, 2, "Телефон:")
    p1.write(15, 3, "+7-000-000-00-04")
    p1.write(16, 0, "Адрес погрузки:")
    p1.write(16, 1, "101000, г. Примерск, ул. Образцовая, д. 8")
    p1.write(16, 2, "Адрес разгрузки:")
    p1.write(16, 3, "101000, Примерная область, г. Примерск, ул. Учебная, д. 2")
    p1.write(17, 0, "Дата/время погрузки:")
    p1.write(17, 1, "18.12.2026 с 11,00 до 17,00")
    p1.write(17, 2, "Дата/время разгрузки:")
    p1.write(17, 3, "23.12.2026 Режим 9-17")
    p1.write(18, 0, "3. Параметры груза")
    p1.write(19, 0, "Наименование:")
    p1.write(19, 1, "Оборудование")
    p1.write(19, 2, "Габариты и вес (по местам):")
    p1.write(19, 3, "101*87*180см-200кг")
    p1.write(20, 0, "Общий вес/объем:")
    p1.write(20, 1, "580 кг / 4 м.куб.")
    p1.write(21, 0, "Вид упаковки:")
    p1.write(21, 1, "паллеты")
    p1.write(22, 0, "Кол-во мест:")
    p1.write(22, 1, 5)
    p1.write(32, 0, "5. Транспорт")
    p1.write(33, 0, "Машина:")
    p1.write(33, 1, "КАМАЗ гос.№: А000АА77")
    p1.write(33, 6, "КАМАЗ")
    p1.write(34, 0, "Водитель:")
    p1.write(34, 1, "Образцов Дмитрий Учебнович")
    p1.write(37, 0, "Телефон:")
    p1.write(37, 1, "+7-000-000-00-03")

    te = book.add_sheet("Договор-заявка ТЭ")
    te.write(4, 2, "Исполнитель:")
    te.write(
        4,
        3,
        "ИП Образцова Анна Учебновна; ИНН: 969600040967; ОГРНИП: 319960000000001; "
        "Адрес: 101000, г. Образцов, ул. Учебная, д. 3; Телефон: +7-000-000-00-05",
    )
    te.write(6, 2, "Код в АТИ:")
    te.write(6, 3, 12345)
    book.save(str(path))

    card = excel_to_card(str(path))
    assert card.number == "4400001"
    assert card.contract_name == "Договор ТЭО"
    assert card.contract_number == "47"
    assert card.contract_date == date(2021, 5, 24)
    assert card.loading_time_from == "11:00"
    assert card.unloading_time_from == "09:00"
    assert card.unloading_time_to == "17:00"
    assert card.consignee.name == "ООО «Образец-получатель»"
    assert card.carrier is not None and card.carrier.inn == "969600040967"
    assert card.vehicle_make == "КАМАЗ"

    ezz = generate_ezz(card)
    assert 'ДатВрОпер="23.12.2026T09:00:00+03:00"' in ezz
    assert validate_xml("ezz", ezz, "windows-1251")["ok"] is True

    etrn = generate_etrn(card)
    assert 'ДатВрДостГр="23.12.2026T09:00:00+03:00"' in etrn
    assert "<СвЗак>" in etrn
    assert validate_xml("etrn", etrn, "windows-1251")["ok"] is True


def test_party_from_blob_trims_glued_address_without_inn_separator():
    from epd_service.intake.common import party_from_blob

    with_postal = party_from_blob(
        "ООО «Образец» 101000, Примерная область, г. Примерск, ул. Учебная, д. 1\n"
        "ИНН 9696000328 КПП 969603001"
    )
    assert with_postal["name"] == "ООО «Образец»"
    assert with_postal["address"].startswith("101000, Примерная область")
    assert with_postal["inn"] == "9696000328"

    with_region = party_from_blob(
        "ООО «Образец» Московская область, г. Примерск, д. 2, ИНН 9696000328"
    )
    assert with_region["name"] == "ООО «Образец»"
    assert with_region["address"].startswith("Московская область")


def test_order_text_parses_gross_weight_massa_brutto():
    from epd_service.intake.order_parser import parse_order_text

    parsed = parse_order_text(
        "Заказчик: ООО «ПРИМЕР»\n"
        "Адрес погрузки: Москва, ул. Тестовая, д. 1\n"
        "Адрес выгрузки: Тверь, ул. Примерная, д. 2\n"
        "Дата погрузки: 21.12.2026\n"
        "Наименование груза: Картон\n"
        "Количество мест: 18\n"
        "Масса брутто: 12000 кг\n"
    )
    assert parsed["shipment"]["cargo.name"] == "Картон"
    assert parsed["shipment"]["cargo.places"] == 18
    assert parsed["shipment"]["cargo.weight_gross_kg"] == 12000.0


def test_intake_warns_when_shipper_copied_from_client():
    from epd_service.intake.assemble import prepare

    copied = prepare(
        {"parties": {"client": {"name": "ООО «ПРИМЕР»", "inn": "9696000254"}}, "shipment": {}},
        {"counterparties": [], "drivers": []},
        use_profile=False,
        saved={},
    )
    assert "Грузоотправитель не указан — подставлен заказчик, проверьте" in copied["warnings"]

    explicit = prepare(
        {
            "parties": {
                "client": {"name": "ООО «ПРИМЕР»", "inn": "9696000254"},
                "shipper": {"name": "ООО «Образец-склад»", "inn": "9696000575"},
            },
            "shipment": {},
        },
        {"counterparties": [], "drivers": []},
        use_profile=False,
        saved={},
    )
    assert "Грузоотправитель не указан — подставлен заказчик, проверьте" not in explicit["warnings"]
