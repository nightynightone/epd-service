"""EPD-SHEET v1: key-value layout, legacy fallback, and .xls uploads."""

import random
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytest
import xlwt
from fastapi.testclient import TestClient

from epd_service.adapters.epd_sheet import (
    KEY_LABELS,
    MIN_EPD_KEYS,
    PE_REQUIRED_KEYS,
    inn_checksum_ok,
)
from epd_service.adapters.excel import (
    REQUIRED_SHEET,
    ExcelTemplateError,
    excel_to_card,
)
from epd_service.api.main import app, shipments

KIPER_FIXTURE = Path(__file__).resolve().parent / "fixtures" / "kiper_template.xlsx"

FORWARDER_EDO = "2BM-7813242538-781301001-201811270234049747424"


def _values(**overrides):
    data = {
        "meta.schema": "EPD-SHEET v1",
        "meta.template_version": 1,
        "doc.number": "4424082",
        "doc.date": date(2026, 11, 25),
        "doc.trn_number": "ТРН-15",
        "doc.func": "Заявка",
        "doc.city": "г. Санкт-Петербург",
        "doc.route": "Котельники, Мос.обл. - Санкт-Петербург",
        "doc.vehicle_count": 1,
        "contract.name": "Договор ТЭО",
        "contract.number": "105",
        "contract.date": date(2026, 10, 26),
        "client.type": "ИП",
        "client.name": "ИП Криштоп Александр Иванович",
        "client.inn": "781708566236",
        "client.address": "197000, г. Санкт-Петербург, ул. Примерная, д. 1",
        "client.phone": "+7-921-000-00-01",
        "client.edo_id": "2BM-781708566236-201811270234049747424",
        "client.signatory_fio": "Криштоп Александр Иванович",
        "client.signatory_position": "Индивидуальный предприниматель",
        "client.signatory_basis": "УКЭП",
        "forwarder.type": "ЮЛ",
        "forwarder.name": 'ООО "Тройка Экспедишн"',
        "forwarder.inn": "7813242538",
        "forwarder.kpp": "781301001",
        "forwarder.ogrn": "1167847076869",
        "forwarder.address": "196000, г. Санкт-Петербург, ул. Софийская, д. 6",
        "forwarder.phone": "+7-921-845-04-94",
        "forwarder.edo_id": FORWARDER_EDO + " ",
        "forwarder.signatory_fio": "Румянцев Артём Юрьевич",
        "forwarder.signatory_position": "Генеральный директор",
        "forwarder.signatory_basis": "УКЭП",
        "shipper.type": "ЮЛ",
        "shipper.name": "ООО «ЦС Импэкс»",
        "shipper.inn": "7726637152",
        "shipper.kpp": "772401001",
        "shipper.address": "115230, г. Москва, 1-й Нагатинский пр-д, д. 10, стр. 1",
        "shipper.index": "115230",
        "shipper.region_code": "77",
        "shipper.phone": "+7 495 988 83 01",
        "shipper.contact_person": "Диспетчер склада",
        "shipper.edo_id": "2BM-7726637152-772401001-201801010000000000001",
        "consignee.type": "ЮЛ",
        "consignee.name": "ПАО Сбербанк",
        "consignee.inn": "7707083893",
        "consignee.kpp": "773601001",
        "consignee.address": "117312, г. Москва, ул. Вавилова, д. 19",
        "consignee.phone": "79932212233",
        "consignee.contact_person": "Иванов Иван",
        "consignee.edo_id": "2BM-7707083893-773601001-201801010000000000002",
        "carrier.type": "ЮЛ",
        "carrier.name": "ООО «Кипер-Транс»",
        "carrier.inn": "7838048941",
        "carrier.kpp": "781701001",
        "carrier.ogrn": "1167847081346",
        "carrier.address": "192236, г. Санкт-Петербург, ул. Софийская, д. 6",
        "carrier.phone": "+79312902709",
        "carrier.edo_id": "2BM-7838048941-781701001-201801010000000000003",
        "carrier.signatory_fio": "Алексеев Дмитрий Борисович",
        "roles.go_is_forwarder": "да",
        "roles.loader_same_as_go": "2",
        "roles.owner_same_as_go": "2",
        "roles.notify_on_arrival": "да",
        "roles.forwarder_takes_cargo": "нет",
        "load.address": "140073, Московская обл., г. Котельники, Яничкин проезд, д. 3",
        "load.lat": 55.65431,
        "load.lon": 37.888459,
        "load.date_from": date(2026, 11, 23),
        "load.time_from": "09:30",
        "load.date_to": date(2026, 11, 23),
        "load.time_to": "18:00",
        "unload.address": "197376, г. Санкт-Петербург, пр-кт Авиаконструкторов, д. 67",
        "unload.date_from": date(2026, 11, 24),
        "unload.time_from": "9:00",
        "unload.time_to": "10:00",
        "pickup.address": "склад Котельники",
        "pickup.datetime": "23.11.2026 09:30",
        "cargo.name": "Интерактивные панели",
        "cargo.places": "77",
        "cargo.packaging": "паллеты",
        "cargo.package_code": "PX",
        "cargo.weight_gross_kg": "1 234,5 кг",
        "cargo.weight_net_kg": "1000,25",
        "cargo.volume_m3": "40 м.куб.",
        "cargo.dimensions": "22 европаллета",
        "cargo.value_rub": 8500000,
        "cargo.currency_code": "643",
        "cargo.origin_country": "643, Россия",
        "cargo.marking": "Отсутствует",
        "cargo.condition": "Без видимых повреждений",
        "cargo.temperature": "нет",
        "cargo.seal": "нет",
        "cargo.special_conditions": "ремни",
        "cargo.loading_method": "Задняя",
        "cargo.documents": "ТН, ТТН",
        "cargo.food_flag": "нет",
        "cargo.sanitary_notes": "Отсутствуют",
        "vehicle.make": "Mercedes-Benz Actros 254",
        "vehicle.body_type": "рефрижератор",
        "vehicle.plate": "К 788 РВ 147",
        "vehicle.ownership": "1",
        "vehicle.capacity_t": 20,
        "vehicle.volume_m3": 82,
        "vehicle.sts": "7801123456",
        "vehicle.kind": "Автомобильный",
        "trailer.plate": "ВК 4015/47",
        "trailer.type": "полуприцеп",
        "trailer.ownership": "1",
        "driver.last_name": "Захаров",
        "driver.first_name": "Алексей",
        "driver.middle_name": "Николаевич",
        "driver.phone": "8-965-086-95-77",
        "driver.passport_series": "4020",
        "driver.passport_number": "843572",
        "driver.passport_issued_by": "ГУ МВД РОССИИ ПО Г. САНКТ-ПЕТЕРБУРГУ",
        "driver.passport_issued_date": date(2021, 4, 27),
        "driver.license_series": "9903",
        "driver.license_number": "061645",
        "driver.license_date": date(2018, 9, 21),
        "driver.waybill": "ПЛ-10 от 23.11.2026",
        "rate.amount": "100 000",
        "rate.vat_text": "в т.ч. НДС 22%",
        "rate.vat_percent": 22,
        "insurance.premium_percent": 0.08,
        "insurance.premium_rub": 6800,
        "insurance.policy_number": "07-78-444-38-18-01244",
        "insurance.policy_date": date(2026, 11, 25),
        "insurance.insurer": "АО СК ПАРИ",
    }
    data.update(overrides)
    return data


def _rows(values, order=None):
    rows = []
    for key in order or list(values):
        rows.append((key, KEY_LABELS.get(key, ""), values[key], f"подсказка-{key}"))
    return rows


def _write_xlsx(path, sheets):
    wb = openpyxl.Workbook()
    first = True
    for title, rows in sheets:
        if first:
            ws = wb.active
            ws.title = title
            first = False
        else:
            ws = wb.create_sheet(title)
        for r, row in enumerate(rows, start=1):
            for c, value in enumerate(row, start=1):
                if value != "":
                    ws.cell(r, c).value = value
    wb.save(path)
    wb.close()


def _write_xls(path, sheets):
    book = xlwt.Workbook()
    style = xlwt.easyxf(num_format_str="DD.MM.YYYY")
    for title, rows in sheets:
        sheet = book.add_sheet(title)
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                if value == "" or value is None:
                    continue
                if isinstance(value, datetime):
                    sheet.write(r, c, value, style)
                elif isinstance(value, date):
                    sheet.write(r, c, datetime(value.year, value.month, value.day), style)
                else:
                    sheet.write(r, c, value)
    book.save(path)


def _write(path, sheets):
    if str(path).endswith(".xls"):
        _write_xls(path, sheets)
    else:
        _write_xlsx(path, sheets)


def _assert_mapped(card):
    assert card.schema_version == "EPD-SHEET v1"
    assert card.template_version == "1"
    assert card.number == "4424082"
    assert card.date == date(2026, 11, 25)
    assert card.trn_number == "ТРН-15"
    assert card.doc_func == "Заявка"
    assert card.doc_city == "г. Санкт-Петербург"
    assert card.route.startswith("Котельники")
    assert card.vehicle_count == 1
    assert card.contract_name == "Договор ТЭО"
    assert card.contract_number == "105"
    assert card.contract_date == date(2026, 10, 26)

    assert card.customer.is_individual is True
    assert card.customer.last_name == "Криштоп"
    assert card.customer.first_name == "Александр"
    assert card.customer.inn == "781708566236"
    assert card.customer.edo_id == "2BM-781708566236-201811270234049747424"
    assert card.customer.signer == "Криштоп Александр Иванович"
    assert card.customer.signer_position == "Индивидуальный предприниматель"
    assert card.customer_signatory == "Криштоп Александр Иванович"
    assert "Примерная" in card.customer.address

    assert card.forwarder.name.startswith("ООО")
    assert card.forwarder.inn == "7813242538"
    assert card.forwarder.kpp == "781301001"
    assert card.forwarder.ogrn == "1167847076869"
    assert card.forwarder.edo_id == FORWARDER_EDO
    assert card.forwarder.signer == "Румянцев Артём Юрьевич"
    assert card.forwarder.is_individual is False

    assert "Импэкс" in card.shipper.name
    assert card.shipper.inn == "7726637152"
    assert card.shipper.postal_index == "115230"
    assert card.shipper.region_code == "77"
    assert card.shipper_contact == "Диспетчер склада"

    assert card.consignee.name == "ПАО Сбербанк"
    assert card.consignee.inn == "7707083893"
    assert card.consignee.phone == "79932212233"
    assert card.consignee_contact == "Иванов Иван"

    assert card.carrier is not None
    assert card.carrier.name == "ООО «Кипер-Транс»"
    assert card.carrier.inn == "7838048941"
    assert card.carrier.kpp == "781701001"
    assert card.carrier.signer == "Алексеев Дмитрий Борисович"
    assert card.carrier_signatory == "Алексеев Дмитрий Борисович"

    assert card.go_is_forwarder is True
    assert card.forwarder_takes_cargo is False
    assert card.notify_on_arrival is True
    assert card.loader_same_as_go == "2"
    assert card.owner_same_as_go == "2"

    assert "Котельники" in card.loading_address
    assert "Авиаконструкторов" in card.unloading_address
    assert card.loading_date == date(2026, 11, 23)
    assert card.loading_date_to == date(2026, 11, 23)
    assert card.unloading_date == date(2026, 11, 24)
    assert card.loading_time_from == "09:30"
    assert card.loading_time_to == "18:00"
    assert card.unloading_time_from == "09:00"
    assert card.unloading_time_to == "10:00"
    assert card.loading_window == "с 09:30 до 18:00"
    assert card.load_lat == pytest.approx(55.65431)
    assert card.pickup_address == "склад Котельники"
    assert card.pickup_datetime == "23.11.2026 09:30"

    item = card.cargo_items[0]
    assert item.name == "Интерактивные панели"
    assert item.places == 77
    assert item.weight_gross == pytest.approx(1234.5)
    assert item.weight_net == pytest.approx(1000.25)
    assert item.volume == pytest.approx(40)
    assert item.packaging == "паллеты"
    assert item.country_code == "643"
    assert item.marking == "Отсутствует"
    assert card.cargo_value == 8500000
    assert card.temperature_mode == "нет"
    assert card.seal == "нет"
    assert card.loading_method == "Задняя"
    assert card.accompanying_documents == "ТН, ТТН"

    assert card.vehicle_make == "Mercedes-Benz Actros 254"
    assert card.vehicle_body_type == "рефрижератор"
    assert card.vehicle_plate == "К788РВ147"
    assert card.vehicle == "Mercedes-Benz Actros 254, К788РВ147"
    assert card.trailer_plate == "ВК4015/47"
    assert card.trailer_type == "полуприцеп"
    assert card.vehicle_ownership == "1"
    assert card.vehicle_capacity_t == 20
    assert card.vehicle_volume_m3 == 82
    assert card.vehicle_kind == "Автомобильный"
    assert card.vehicle_type == "1"

    assert card.driver_name == "Захаров Алексей Николаевич"
    assert card.driver_last_name == "Захаров"
    assert card.driver_phone == "8-965-086-95-77"
    assert "4020" in card.driver_passport
    assert "843572" in card.driver_passport
    assert card.driver_passport_issued_date == date(2021, 4, 27)
    assert card.driver_license_number == "061645"
    assert card.driver_license_date == date(2018, 9, 21)
    assert card.driver_waybill.startswith("ПЛ-10")

    assert card.freight_rate == 100000
    assert card.payment_terms == "в т.ч. НДС 22%"
    assert card.rate_vat_percent == 22
    assert card.insurance_policy == "07-78-444-38-18-01244"
    assert card.insurance_premium_rub == 6800
    assert card.insurance_policy_date == date(2026, 11, 25)
    assert card.insurance_insurer == "АО СК ПАРИ"
    assert card.warnings == []
    assert "подсказка-doc.number" not in card.number


def test_inn_checksum_accepts_company_and_person():
    assert inn_checksum_ok("7813242538")
    assert inn_checksum_ok("781708566236")
    assert inn_checksum_ok("7707083893")
    assert not inn_checksum_ok("7701234567")
    assert not inn_checksum_ok("123")
    assert not inn_checksum_ok("")


def test_epd_sheet_maps_parties_cargo_vehicle_and_rate(tmp_path):
    path = tmp_path / "data.xlsx"
    _write(path, [("ДАННЫЕ", _rows(_values()))])
    _assert_mapped(excel_to_card(str(path)))


def test_sheet_name_and_row_order_do_not_matter(tmp_path):
    values = _values()
    rows = _rows(values)
    marker = rows[0]
    rest = rows[1:]
    random.Random(0).shuffle(rest)
    mixed = [("", "", "", ""), ("Раздел 9. Вставка", "не ключ", "мусор", "подсказка")]
    mixed.extend(rest)
    mixed.append(marker)

    path = tmp_path / "renamed.xlsx"
    wb = openpyxl.Workbook()
    decoy = wb.active
    decoy.title = REQUIRED_SHEET
    decoy.cell(4, 2).value = "СТАРАЯ-ФОРМА"
    decoy.cell(8, 2).value = "ООО Чужой заказчик"
    decoy.cell(2, 1).value = "Номер"
    decoy.cell(2, 2).value = "doc.number"
    sheet = wb.create_sheet("Заявка (копия)")
    for r, row in enumerate(mixed, start=1):
        for c, value in enumerate(row, start=1):
            if value != "":
                sheet.cell(r, c).value = value
    wb.save(path)
    wb.close()

    card = excel_to_card(str(path))
    _assert_mapped(card)
    assert card.number != "СТАРАЯ-ФОРМА"
    assert card.customer.name != "ООО Чужой заказчик"


def test_keys_without_marker_still_select_the_first_matching_sheet(tmp_path):
    values = _values()
    del values["meta.schema"]
    path = tmp_path / "no-marker.xlsx"
    _write(path, [("Форма менеджера", _rows(values))])
    card = excel_to_card(str(path))
    assert card.number == "4424082"
    assert card.schema_version == "EPD-SHEET v1"
    assert any("meta.schema" in warning for warning in card.warnings)

    short = {key: _values()[key] for key in PE_REQUIRED_KEYS[:MIN_EPD_KEYS]}
    border = tmp_path / "ten-keys.xlsx"
    _write(border, [("Черновик", _rows(short))])
    with pytest.raises(ExcelTemplateError) as ten_keys:
        excel_to_card(str(border))
    assert "Не заполнены обязательные поля" in str(ten_keys.value)
    assert "load.address" in str(ten_keys.value)
    assert "Доступные листы" not in str(ten_keys.value)

    fewer = {key: _values()[key] for key in PE_REQUIRED_KEYS[: MIN_EPD_KEYS - 1]}
    missed = tmp_path / "nine-keys.xlsx"
    _write(missed, [("Черновик", _rows(fewer))])
    with pytest.raises(ExcelTemplateError) as nine_keys:
        excel_to_card(str(missed))
    message = str(nine_keys.value)
    assert "Доступные листы" in message
    assert "Черновик" in message
    assert "Не заполнены" not in message
    assert "1. Поручение" in message
    assert "Договор-заявка Кипер-Транс" in message


def test_first_of_several_marker_sheets_is_used_and_reported(tmp_path):
    first = _values()
    second = _values()
    second["doc.number"] = "999"
    path = tmp_path / "copies.xlsx"
    _write(path, [
        ("Данные", _rows(first)),
        ("Данные (2)", _rows(second)),
    ])
    card = excel_to_card(str(path))
    assert card.number == "4424082"
    assert any("Данные (2)" in warning for warning in card.warnings)


def test_missing_required_key_lists_the_key_and_manager_label(tmp_path):
    values = _values()
    values["client.inn"] = ""
    path = tmp_path / "missing.xlsx"
    _write(path, [("ДАННЫЕ", _rows(values))])
    with pytest.raises(ExcelTemplateError) as exc:
        excel_to_card(str(path))
    message = str(exc.value)
    assert "client.inn" in message
    assert "ИНН" in message
    assert "Не заполнены обязательные поля" in message


def test_plate_length_and_non_numeric_weight_are_rejected(tmp_path):
    long_plate = _values()
    long_plate["vehicle.plate"] = "К788РВ1477"
    path = tmp_path / "plate.xlsx"
    _write(path, [("ДАННЫЕ", _rows(long_plate))])
    with pytest.raises(ExcelTemplateError) as plate_error:
        excel_to_card(str(path))
    assert "vehicle.plate" in str(plate_error.value)
    assert "9" in str(plate_error.value)

    bad_weight = _values()
    bad_weight["cargo.weight_gross_kg"] = "много"
    bad_volume = dict(bad_weight)
    bad_volume["cargo.volume_m3"] = "большой"
    weight_path = tmp_path / "weight.xlsx"
    _write(weight_path, [("ДАННЫЕ", _rows(bad_volume))])
    with pytest.raises(ExcelTemplateError) as weight_error:
        excel_to_card(str(weight_path))
    text = str(weight_error.value)
    assert "cargo.weight_gross_kg" in text
    assert "cargo.volume_m3" in text
    assert "число" in text


def test_inn_checksum_edo_spaces_and_numeric_inn_are_warnings(tmp_path):
    values = _values()
    values["client.inn"] = "7701234567"
    values["client.edo_id"] = "2BM-7813242538-781301001-201811270234049747424"
    values["forwarder.inn"] = 7813242538
    values["forwarder.edo_id"] = "2BM-7813242538-781301001- 201811270234049747424"
    path = tmp_path / "warn.xlsx"
    _write(path, [("ДАННЫЕ", _rows(values))])
    card = excel_to_card(str(path))
    assert card.number == "4424082"
    assert card.forwarder.inn == "7813242538"
    assert card.forwarder.edo_id == FORWARDER_EDO
    blob = " ".join(card.warnings)
    assert "контрольной суммы" in blob
    assert "7701234567" in blob
    assert "не совпадает" in blob
    assert "7813242538" in blob
    assert "удалены пробелы" in blob
    assert "числом" in blob


def test_xls_universal_sheet_matches_xlsx(tmp_path):
    values = _values()
    xlsx = tmp_path / "data.xlsx"
    xls = tmp_path / "data.xls"
    sheets = [("Данные", _rows(values))]
    _write(xlsx, sheets)
    _write(xls, sheets)
    from_xlsx = excel_to_card(str(xlsx))
    from_xls = excel_to_card(str(xls))
    _assert_mapped(from_xls)
    assert from_xls.number == from_xlsx.number
    assert from_xls.date == from_xlsx.date
    assert from_xls.customer.inn == from_xlsx.customer.inn
    assert from_xls.cargo_items[0].weight_gross == from_xlsx.cargo_items[0].weight_gross
    assert from_xls.loading_date == from_xlsx.loading_date


def test_legacy_templates_still_win_when_there_is_no_epd_sheet(tmp_path):
    path = tmp_path / "order.xlsx"
    wb = openpyxl.Workbook()
    sh = wb.active
    sh.title = REQUIRED_SHEET
    sh.cell(4, 2).value = "ПЭ-СТАРАЯ"
    sh.cell(5, 2).value = datetime(2024, 1, 15)
    sh.cell(8, 2).value = "ООО Ромашка"
    sh.cell(9, 2).value = "7707083893"
    sh.cell(30, 2).value = "Москва"
    sh.cell(31, 2).value = "Казань"
    sh.cell(36, 2).value = "ТНП"
    wb.save(path)
    wb.close()
    legacy = excel_to_card(str(path))
    assert legacy.schema_version is None
    assert legacy.number == "ПЭ-СТАРАЯ"
    assert legacy.customer.name == "ООО Ромашка"
    assert legacy.carrier is None

    kiper = excel_to_card(str(KIPER_FIXTURE))
    assert kiper.schema_version is None
    assert kiper.number == "4423522"
    assert kiper.carrier.inn == "600501250287"


def test_legacy_poruchenie_xls_is_still_read(tmp_path):
    path = tmp_path / "order.xls"
    book = xlwt.Workbook()
    sheet = book.add_sheet(REQUIRED_SHEET)
    style = xlwt.easyxf(num_format_str="DD.MM.YYYY")
    sheet.write(3, 1, "ПЭ-XLS")
    sheet.write(4, 1, datetime(2024, 5, 6), style)
    sheet.write(7, 1, "ООО Ромашка")
    sheet.write(8, 1, "7707083893")
    sheet.write(29, 1, "Москва, склад")
    sheet.write(30, 1, "Казань, терминал")
    sheet.write(35, 1, "ТНП")
    sheet.write(36, 1, 4)
    sheet.write(37, 1, 250.5)
    book.save(path)

    card = excel_to_card(str(path))
    assert card.schema_version is None
    assert card.number == "ПЭ-XLS"
    assert card.date == date(2024, 5, 6)
    assert card.customer.name == "ООО Ромашка"
    assert card.customer.inn == "7707083893"
    assert card.loading_address == "Москва, склад"
    assert card.cargo_items[0].name == "ТНП"
    assert card.cargo_items[0].places == 4
    assert card.cargo_items[0].weight_gross == 250.5


@pytest.fixture()
def client(monkeypatch):
    shipments.clear()
    with TestClient(app) as test_client:
        from tests.session_login import login_work
        login_work(test_client, monkeypatch)
        yield test_client
    shipments.clear()


def _upload(client, path, name):
    payload = Path(path).read_bytes()
    return client.post(
        "/shipments/from-excel",
        files={"file": (name, payload, "application/octet-stream")},
        headers={"Origin": "https://example.com"},
    )


def test_upload_generates_pe1_ezz_and_etrn(client, tmp_path):
    path = tmp_path / "data.xlsx"
    _write(path, [("ДАННЫЕ", _rows(_values()))])
    created = _upload(client, path, "data.xlsx")
    assert created.status_code == 200, created.text
    body = created.json()
    assert body["number"] == "4424082"
    assert "warnings" not in body
    shipment_id = body["id"]

    stored = client.get(f"/shipments/{shipment_id}")
    assert stored.status_code == 200
    stored_body = stored.json()
    assert "source_keys" not in stored_body
    assert "key_labels" not in stored_body
    assert stored_body["schema_version"] == "EPD-SHEET v1"
    assert stored_body["customer"]["edo_id"] == "2BM-781708566236-201811270234049747424"
    assert stored_body["customer"]["signer"] == "Криштоп Александр Иванович"
    assert stored_body["carrier"]["inn"] == "7838048941"
    assert stored_body["vehicle_plate"] == "К788РВ147"
    assert stored_body["cargo_items"][0]["weight_gross"] == pytest.approx(1234.5)

    pe1 = client.post(f"/shipments/{shipment_id}/documents/pe1")
    assert pe1.status_code == 200, pe1.text
    pe1_xml = pe1.content.decode("utf-8")
    assert "4424082" in pe1_xml
    assert "Криштоп" in pe1_xml
    assert "Тройка" in pe1_xml
    assert "Импэкс" in pe1_xml
    assert "Сбербанк" in pe1_xml
    assert "Котельники" in pe1_xml
    assert "Интерактивные панели" in pe1_xml

    ezz = client.post(f"/shipments/{shipment_id}/documents/ezz")
    assert ezz.status_code == 400, ezz.text
    assert "ON_ZAKZVGO_1_969_01_05_01_01.xsd" in ezz.json()["detail"]

    etrn = client.post(f"/shipments/{shipment_id}/documents/etrn")
    assert etrn.status_code == 200, etrn.text
    etrn_xml = etrn.content.decode("windows-1251")
    assert "4424082" in etrn_xml
    assert "Тройка" in etrn_xml


def test_xls_upload_generates_the_same_documents(client, tmp_path):
    path = tmp_path / "data.xls"
    _write(path, [("Данные", _rows(_values()))])
    created = _upload(client, path, "ufz-2027.xls")
    assert created.status_code == 200, created.text
    shipment_id = created.json()["id"]
    assert client.post(f"/shipments/{shipment_id}/documents/pe1").status_code == 200
    refused = client.post(f"/shipments/{shipment_id}/documents/ezz")
    assert refused.status_code == 400
    assert "ON_ZAKZVGO_1_969_01_05_01_01.xsd" in refused.json()["detail"]
    assert client.post(f"/shipments/{shipment_id}/documents/etrn").status_code == 200


def test_ezz_and_etrn_report_their_own_missing_keys(client, tmp_path):
    values = _values()
    for key in (
        "carrier.name",
        "carrier.inn",
        "carrier.kpp",
        "carrier.ogrn",
        "carrier.address",
        "carrier.phone",
        "carrier.edo_id",
        "carrier.signatory_fio",
        "vehicle.capacity_t",
        "vehicle.plate",
        "vehicle.ownership",
        "vehicle.make",
        "driver.last_name",
        "driver.first_name",
        "driver.phone",
        "load.date_from",
        "load.time_from",
    ):
        values.pop(key)
    path = tmp_path / "pe-only.xlsx"
    _write(path, [("ДАННЫЕ", _rows(values))])
    created = _upload(client, path, "pe-only.xlsx")
    assert created.status_code == 200, created.text
    shipment_id = created.json()["id"]

    pe1 = client.post(f"/shipments/{shipment_id}/documents/pe1")
    assert pe1.status_code == 200, pe1.text

    ezz = client.post(f"/shipments/{shipment_id}/documents/ezz")
    assert ezz.status_code == 400
    ezz_detail = ezz.json()["detail"]
    assert "carrier.inn" in ezz_detail
    assert "vehicle.capacity_t" in ezz_detail
    assert "Не заполнены обязательные поля" in ezz_detail

    etrn = client.post(f"/shipments/{shipment_id}/documents/etrn")
    assert etrn.status_code == 400
    etrn_detail = etrn.json()["detail"]
    assert "driver.last_name" in etrn_detail
    assert "vehicle.ownership" in etrn_detail
    assert "vehicle.plate" in etrn_detail


def test_inn_warning_is_returned_with_the_upload(client, tmp_path):
    values = _values()
    values["consignee.inn"] = "7701234567"
    values["consignee.edo_id"] = "2BM-7707083893-773601001-201801010000000000002"
    path = tmp_path / "bad-inn.xlsx"
    _write(path, [("ДАННЫЕ", _rows(values))])
    created = _upload(client, path, "bad-inn.xlsx")
    assert created.status_code == 200, created.text
    warnings = " ".join(created.json()["warnings"])
    assert "consignee.inn" in warnings
    assert "контрольной суммы" in warnings
    assert "не совпадает" in warnings


def test_corrupt_xls_is_a_json_400(client, tmp_path):
    path = tmp_path / "broken.xls"
    path.write_bytes(b"this is not a workbook")
    response = _upload(client, path, "broken.xls")
    assert response.status_code == 400
    assert response.headers["content-type"].startswith("application/json")
    assert "Excel" in response.json()["detail"]
