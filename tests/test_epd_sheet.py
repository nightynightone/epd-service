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

CONTRACT_FIXTURE = Path(__file__).resolve().parent / "fixtures" / "sample_contract.xlsx"

FORWARDER_EDO = "2BM-9696000180-969601001-000000000000000000001"


def _values(**overrides):
    data = {
        "meta.schema": "EPD-SHEET v1",
        "meta.template_version": 1,
        "doc.number": "1001",
        "doc.date": date(2026, 11, 25),
        "doc.trn_number": "ТРН-15",
        "doc.func": "Заявка",
        "doc.city": "г. Образцов",
        "doc.route": "г. Примерск — г. Образцов",
        "doc.vehicle_count": 1,
        "contract.name": "Договор ТЭО",
        "contract.number": "105",
        "contract.date": date(2026, 10, 26),
        "client.type": "ИП",
        "client.name": "ИП Образцов Пётр Учебнович",
        "client.inn": "969600018425",
        "client.address": "000000, г. Образцов, ул. Учебная, д. 1",
        "client.phone": "+7-000-000-00-01",
        "client.edo_id": "2BM-969600018425-000000000000000000000000001",
        "client.signatory_fio": "Образцов Пётр Учебнович",
        "client.signatory_position": "Индивидуальный предприниматель",
        "client.signatory_basis": "УКЭП",
        "forwarder.type": "ЮЛ",
        "forwarder.name": 'ООО «Образец-экспедитор»',
        "forwarder.inn": "9696000180",
        "forwarder.kpp": "969601001",
        "forwarder.ogrn": "0000000000001",
        "forwarder.address": "000001, г. Образцов, ул. Учебная, д. 1",
        "forwarder.phone": "+7-000-000-00-01",
        "forwarder.edo_id": FORWARDER_EDO + " ",
        "forwarder.signatory_fio": "Образцов Артём Учебнович",
        "forwarder.signatory_position": "Генеральный директор",
        "forwarder.signatory_basis": "УКЭП",
        "shipper.type": "ЮЛ",
        "shipper.name": "ООО «Образец-склад»",
        "shipper.inn": "9696000575",
        "shipper.kpp": "969605001",
        "shipper.address": "000005, г. Примерск, ул. Образцовая, д. 5",
        "shipper.index": "000005",
        "shipper.region_code": "00",
        "shipper.phone": "+7-000-000-00-05",
        "shipper.signatory_fio": "Образцов Артём Учебнович",
        "shipper.signatory_position": "Директор склада",
        "shipper.contact_person": "Диспетчер склада",
        "shipper.edo_id": "2BM-9696000575-969605001-000000000000000000005",
        "consignee.type": "ЮЛ",
        "consignee.name": "ООО «Образец-получатель»",
        "consignee.inn": "9696000328",
        "consignee.kpp": "969603001",
        "consignee.address": "000003, г. Образцов, ул. Учебная, д. 3",
        "consignee.phone": "+7-000-000-00-03",
        "consignee.contact_person": "Образцова Анна",
        "consignee.edo_id": "2BM-9696000328-969603001-000000000000000000003",
        "carrier.type": "ЮЛ",
        "carrier.name": "ООО «Образец-перевозчик»",
        "carrier.inn": "9696000409",
        "carrier.kpp": "969604001",
        "carrier.ogrn": "0000000000002",
        "carrier.address": "000004, г. Образцов, ул. Учебная, д. 4",
        "carrier.phone": "+7-000-000-00-04",
        "carrier.edo_id": "2BM-9696000409-969604001-000000000000000000004",
        "carrier.signatory_fio": "Образцова Мария Учебна",
        "roles.go_is_forwarder": "нет",
        "roles.loader_same_as_go": "1",
        "roles.owner_same_as_go": "1",
        "roles.notify_on_arrival": "нет",
        "roles.forwarder_takes_cargo": "нет",
        "roles.redirect_party": "Грузоотправитель",
        "load.address": "000008, г. Примерск, ул. Образцовая, д. 8",
        "load.lat": 0,
        "load.lon": 0,
        "load.date_from": date(2026, 11, 23),
        "load.time_from": "09:30",
        "load.date_to": date(2026, 11, 23),
        "load.time_to": "18:00",
        "unload.address": "000002, г. Образцов, ул. Учебная, д. 2",
        "unload.date_from": date(2026, 11, 24),
        "unload.time_from": "9:00",
        "unload.time_to": "10:00",
        "pickup.address": "склад Образец",
        "pickup.datetime": "23.11.2026 09:30",
        "load.arrived_at": "23.11.2026 10:00",
        "load.departed_at": "23.11.2026 12:00",
        "cargo.name": "оборудование",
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
        "cargo.origin_country_name": "Россия",
        "cargo.dangerous": "0",
        "cargo.restricted": "0",
        "cargo.state_system": "0",
        "cargo.has_packaging": "0",
        "cargo.has_hs_code": "0",
        "cargo.transport_sign": "0",
        "address.country_code": "643",
        "address.country_name": "Россия",
        "doc.cargo_docs": "0",
        "doc.operation": "Передача груза водителю",
        "doc.fact_title": "Транспортная накладная, информация грузоотправителя",
        "signer.authority": "1",
        "signer.status": "1",
        "cargo.marking": "Отсутствует",
        "cargo.condition": "Без видимых повреждений",
        "cargo.temperature": "нет",
        "cargo.seal": "нет",
        "cargo.special_conditions": "ремни",
        "cargo.loading_method": "Задняя",
        "cargo.documents": "ТН, ТТН",
        "cargo.mass_method": "01",
        "cargo.height_m": 1.7,
        "cargo.length_m": 1.2,
        "cargo.width_m": 0.8,
        "cargo.distributable": "0",
        "cargo.divisible": "0",
        "cargo.food_flag": "нет",
        "cargo.sanitary_notes": "Отсутствуют",
        "vehicle.make": "ГАЗ 3302",
        "vehicle.body_type": "тент",
        "vehicle.plate": "А 000 АА 00",
        "vehicle.ownership": "1",
        "vehicle.capacity_t": 20,
        "vehicle.volume_m3": 82,
        "vehicle.sts": "00 00 000001",
        "vehicle.kind": "Автомобильный",
        "trailer.plate": "А000АА90",
        "trailer.type": "полуприцеп",
        "trailer.ownership": "1",
        "driver.last_name": "Образцов",
        "driver.first_name": "Дмитрий",
        "driver.middle_name": "Учебнович",
        "driver.phone": "+7-000-000-00-03",
        "driver.passport_series": "0001",
        "driver.passport_number": "000001",
        "driver.passport_issued_by": "Учебный пункт",
        "driver.passport_issued_date": date(2010, 1, 1),
        "driver.license_series": "0001",
        "driver.license_number": "000002",
        "driver.license_date": date(2018, 9, 21),
        "driver.waybill": "ПЛ-10 от 23.11.2026",
        "rate.amount": "100 000",
        "rate.vat_text": "в т.ч. НДС 22%",
        "rate.vat_percent": 22,
        "insurance.premium_percent": 0.08,
        "insurance.premium_rub": 6800,
        "insurance.policy_number": "ОБРАЗЕЦ-1",
        "insurance.policy_date": date(2026, 11, 25),
        "insurance.insurer": "Образец-страх",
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
    assert card.number == "1001"
    assert card.date == date(2026, 11, 25)
    assert card.trn_number == "ТРН-15"
    assert card.doc_func == "Заявка"
    assert card.doc_city == "г. Образцов"
    assert card.route.startswith("г. Примерск")
    assert card.vehicle_count == 1
    assert card.contract_name == "Договор ТЭО"
    assert card.contract_number == "105"
    assert card.contract_date == date(2026, 10, 26)

    assert card.customer.is_individual is True
    assert card.customer.last_name == "Образцов"
    assert card.customer.first_name == "Пётр"
    assert card.customer.inn == "969600018425"
    assert card.customer.edo_id == "2BM-969600018425-000000000000000000000000001"
    assert card.customer.signer == "Образцов Пётр Учебнович"
    assert card.customer.signer_position == "Индивидуальный предприниматель"
    assert card.customer_signatory == "Образцов Пётр Учебнович"
    assert "Учебная" in card.customer.address

    assert card.forwarder.name.startswith("ООО")
    assert card.forwarder.inn == "9696000180"
    assert card.forwarder.kpp == "969601001"
    assert card.forwarder.ogrn == "0000000000001"
    assert card.forwarder.edo_id == FORWARDER_EDO
    assert card.forwarder.signer == "Образцов Артём Учебнович"
    assert card.forwarder.is_individual is False

    assert "Образец-склад" in card.shipper.name
    assert card.shipper.inn == "9696000575"
    assert card.shipper.postal_index == "000005"
    assert card.shipper.region_code == "00"
    assert card.shipper_contact == "Диспетчер склада"

    assert card.consignee.name == "ООО «Образец-получатель»"
    assert card.consignee.inn == "9696000328"
    assert card.consignee.phone == "+7-000-000-00-03"
    assert card.consignee_contact == "Образцова Анна"

    assert card.carrier is not None
    assert card.carrier.name == "ООО «Образец-перевозчик»"
    assert card.carrier.inn == "9696000409"
    assert card.carrier.kpp == "969604001"
    assert card.carrier.signer == "Образцова Мария Учебна"
    assert card.carrier_signatory == "Образцова Мария Учебна"

    assert card.go_is_forwarder is False
    assert card.forwarder_takes_cargo is False
    assert card.notify_on_arrival is False
    assert card.loader_same_as_go == "1"
    assert card.owner_same_as_go == "1"

    assert "Образцовая" in card.loading_address
    assert "Учебная" in card.unloading_address
    assert card.loading_date == date(2026, 11, 23)
    assert card.loading_date_to == date(2026, 11, 23)
    assert card.unloading_date == date(2026, 11, 24)
    assert card.loading_time_from == "09:30"
    assert card.loading_time_to == "18:00"
    assert card.unloading_time_from == "09:00"
    assert card.unloading_time_to == "10:00"
    assert card.loading_window == "с 09:30 до 18:00"
    assert card.load_lat == pytest.approx(0)
    assert card.pickup_address == "склад Образец"
    assert card.pickup_datetime == "23.11.2026 09:30"

    item = card.cargo_items[0]
    assert item.name == "оборудование"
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

    assert card.vehicle_make == "ГАЗ 3302"
    assert card.vehicle_body_type == "тент"
    assert card.vehicle_plate == "А000АА00"
    assert card.vehicle == "ГАЗ 3302, А000АА00"
    assert card.trailer_plate == "А000АА90"
    assert card.trailer_type == "полуприцеп"
    assert card.vehicle_ownership == "1"
    assert card.vehicle_capacity_t == 20
    assert card.vehicle_volume_m3 == 82
    assert card.vehicle_kind == "Автомобильный"
    assert card.vehicle_type == "1"

    assert card.driver_name == "Образцов Дмитрий Учебнович"
    assert card.driver_last_name == "Образцов"
    assert card.driver_phone == "+7-000-000-00-03"
    assert "0001" in card.driver_passport
    assert "000001" in card.driver_passport
    assert card.driver_passport_issued_date == date(2010, 1, 1)
    assert card.driver_license_number == "000002"
    assert card.driver_license_date == date(2018, 9, 21)
    assert card.driver_waybill.startswith("ПЛ-10")

    assert card.freight_rate == 100000
    assert card.payment_terms == "в т.ч. НДС 22%"
    assert card.rate_vat_percent == 22
    assert card.insurance_policy == "ОБРАЗЕЦ-1"
    assert card.insurance_premium_rub == 6800
    assert card.insurance_policy_date == date(2026, 11, 25)
    assert card.insurance_insurer == "Образец-страх"
    assert card.warnings == []
    assert "подсказка-doc.number" not in card.number


def test_inn_checksum_accepts_company_and_person():
    assert inn_checksum_ok("0000000018")
    assert inn_checksum_ok("000000000184")
    assert inn_checksum_ok("0000000032")
    assert not inn_checksum_ok("0000000001")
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
    assert card.number == "1001"
    assert card.schema_version == "EPD-SHEET v1"
    assert any("meta.schema" in warning for warning in card.warnings)

    short = {key: _values()[key] for key in PE_REQUIRED_KEYS[:MIN_EPD_KEYS]}
    border = tmp_path / "ten-keys.xlsx"
    _write(border, [("Черновик", _rows(short))])
    with pytest.raises(ExcelTemplateError) as ten_keys:
        excel_to_card(str(border))
    assert "Не заполнены обязательные поля" in str(ten_keys.value)
    assert "Погрузка → Адрес погрузки" in str(ten_keys.value)
    assert "load.address" not in str(ten_keys.value)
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
    assert "Договор-заявка" in message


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
    assert card.number == "1001"
    assert any("Данные (2)" in warning for warning in card.warnings)


def test_missing_required_key_lists_the_key_and_manager_label(tmp_path):
    values = _values()
    values["client.inn"] = ""
    path = tmp_path / "missing.xlsx"
    _write(path, [("ДАННЫЕ", _rows(values))])
    with pytest.raises(ExcelTemplateError) as exc:
        excel_to_card(str(path))
    message = str(exc.value)
    assert "Заказчик → ИНН" in message
    assert "client.inn" not in message
    assert "Не заполнены обязательные поля" in message


def test_plate_length_and_non_numeric_weight_are_rejected(tmp_path):
    long_plate = _values()
    long_plate["vehicle.plate"] = "А000АА0000"
    path = tmp_path / "plate.xlsx"
    _write(path, [("ДАННЫЕ", _rows(long_plate))])
    with pytest.raises(ExcelTemplateError) as plate_error:
        excel_to_card(str(path))
    assert "Водитель и ТС → Госномер тягача" in str(plate_error.value)
    assert "vehicle.plate" not in str(plate_error.value)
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
    assert "Груз → Масса брутто, кг" in text
    assert "Груз → Объём, м³" in text
    assert "cargo.weight_gross_kg" not in text
    assert "число" in text


def test_inn_checksum_edo_spaces_and_numeric_inn_are_warnings(tmp_path):
    values = _values()
    values["client.inn"] = "0000000001"
    values["client.edo_id"] = FORWARDER_EDO
    values["forwarder.inn"] = 1111111117
    values["forwarder.edo_id"] = "2BM-0000000018-000000001- 000000000000000000001"
    path = tmp_path / "warn.xlsx"
    _write(path, [("ДАННЫЕ", _rows(values))])
    card = excel_to_card(str(path))
    assert card.number == "1001"
    assert card.forwarder.inn == "1111111117"
    assert card.forwarder.edo_id == "2BM-0000000018-000000001-000000000000000000001"
    blob = " ".join(card.warnings)
    assert "контрольной суммы" in blob
    assert "0000000001" in blob
    assert "не совпадает" in blob
    assert "0000000018" in blob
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
    sh.cell(9, 2).value = "0000000018"
    sh.cell(30, 2).value = "Примерск"
    sh.cell(31, 2).value = "Казань"
    sh.cell(36, 2).value = "ТНП"
    wb.save(path)
    wb.close()
    legacy = excel_to_card(str(path))
    assert legacy.schema_version is None
    assert legacy.number == "ПЭ-СТАРАЯ"
    assert legacy.customer.name == "ООО Ромашка"
    assert legacy.carrier is None

    contract = excel_to_card(str(CONTRACT_FIXTURE))
    assert contract.schema_version is None
    assert contract.number == "1004"
    assert contract.carrier.inn == "000000000258"


def test_legacy_poruchenie_xls_is_still_read(tmp_path):
    path = tmp_path / "order.xls"
    book = xlwt.Workbook()
    sheet = book.add_sheet(REQUIRED_SHEET)
    style = xlwt.easyxf(num_format_str="DD.MM.YYYY")
    sheet.write(3, 1, "ПЭ-XLS")
    sheet.write(4, 1, datetime(2024, 5, 6), style)
    sheet.write(7, 1, "ООО Ромашка")
    sheet.write(8, 1, "0000000018")
    sheet.write(29, 1, "Примерск, склад")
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
    assert card.customer.inn == "0000000018"
    assert card.loading_address == "Примерск, склад"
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
    assert body["number"] == "1001"
    assert "warnings" not in body
    shipment_id = body["id"]

    stored = client.get(f"/shipments/{shipment_id}")
    assert stored.status_code == 200
    stored_body = stored.json()
    assert "source_keys" not in stored_body
    assert "key_labels" not in stored_body
    assert stored_body["schema_version"] == "EPD-SHEET v1"
    assert stored_body["customer"]["edo_id"] == "2BM-969600018425-000000000000000000000000001"
    assert stored_body["customer"]["signer"] == "Образцов Пётр Учебнович"
    assert stored_body["carrier"]["inn"] == "9696000409"
    assert stored_body["vehicle_plate"] == "А000АА00"
    assert stored_body["cargo_items"][0]["weight_gross"] == pytest.approx(1234.5)

    pe1 = client.post(f"/shipments/{shipment_id}/documents/pe1")
    assert pe1.status_code == 200, pe1.text
    assert pe1.headers["x-xsd-validation"] == "passed"
    pe1_xml = pe1.content.decode("utf-8")
    assert "1001" in pe1_xml
    assert "Образцов" in pe1_xml
    assert "Образец-экспедитор" in pe1_xml
    assert "Образец-склад" in pe1_xml
    assert "Образец-получатель" in pe1_xml
    assert "Примерск" in pe1_xml
    assert "оборудование" in pe1_xml
    assert 'ИННЮЛ="0000000000"' not in pe1_xml
    assert 'ИННФЛ="000000000000"' not in pe1_xml
    assert 'КПП="000000000"' not in pe1_xml
    assert "ON_POREXPKLT_" in pe1.headers["content-disposition"]

    ezz = client.post(f"/shipments/{shipment_id}/documents/ezz")
    assert ezz.status_code == 200, ezz.text
    assert ezz.headers["x-xsd-validation"] == "passed"
    ezz_xml = ezz.content.decode("windows-1251")
    assert "1110361" in ezz_xml
    assert "Образец-экспедитор" in ezz_xml
    assert "PLACEHOLDER" not in ezz_xml

    etrn = client.post(f"/shipments/{shipment_id}/documents/etrn")
    assert etrn.status_code == 200, etrn.text
    assert etrn.headers["x-xsd-validation"] == "passed"
    etrn_xml = etrn.content.decode("windows-1251")
    assert "1001" in etrn_xml
    assert "1110339" in etrn_xml
    assert "Образец-экспедитор" in etrn_xml
    assert "PLACEHOLDER" not in etrn_xml


def test_xls_upload_generates_the_same_documents(client, tmp_path):
    path = tmp_path / "data.xls"
    _write(path, [("Данные", _rows(_values()))])
    created = _upload(client, path, "ufz-2027.xls")
    assert created.status_code == 200, created.text
    shipment_id = created.json()["id"]
    assert client.post(f"/shipments/{shipment_id}/documents/pe1").status_code == 200
    assert client.post(f"/shipments/{shipment_id}/documents/ezz").status_code == 200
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
    assert "Перевозчик → ИНН" in ezz_detail
    assert "Водитель и ТС → Грузоподъёмность, т" not in ezz_detail
    assert "carrier.inn" not in ezz_detail
    assert "Не заполнены обязательные поля" in ezz_detail

    etrn = client.post(f"/shipments/{shipment_id}/documents/etrn")
    assert etrn.status_code == 400
    etrn_detail = etrn.json()["detail"]
    assert "Водитель и ТС → Фамилия" in etrn_detail
    assert "Водитель и ТС → Тип владения ТС" not in etrn_detail
    assert "Водитель и ТС → Госномер тягача" in etrn_detail
    assert "vehicle.ownership" not in etrn_detail


def test_inn_warning_is_returned_with_the_upload(client, tmp_path):
    values = _values()
    values["consignee.inn"] = "0000000001"
    values["consignee.edo_id"] = "2BM-0000000032-000000003-000000000000000000003"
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
