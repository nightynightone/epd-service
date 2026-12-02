from datetime import date, datetime
from pathlib import Path

import openpyxl

from epd_service.adapters.excel import (
    REQUIRED_SHEET,
    ExcelTemplateError,
    _card_from_kiper,
    _parse_date,
    excel_to_card,
)

KIPER_FIXTURE = Path(__file__).resolve().parent / "fixtures" / "kiper_template.xlsx"


def test_excel_serial_dates_are_not_dropped():
    # 45306 is 2024-01-15 in the Excel 1900 date system. The old
    # datetime.timedelta call raised AttributeError and returned None.
    assert _parse_date(45306) == date(2024, 1, 15)
    assert _parse_date(45306.0) == date(2024, 1, 15)
    assert _parse_date("45306") == date(2024, 1, 15)
    assert _parse_date("45306.0") == date(2024, 1, 15)
    # Serial 1 is 1900-01-01 once Excel's false leap day is accounted for.
    assert _parse_date(1) == date(1900, 1, 1)


def test_parse_date_accepts_excel_values():
    assert _parse_date(datetime(2024, 1, 15, 13, 45)) == date(2024, 1, 15)
    assert _parse_date(date(2024, 2, 20)) == date(2024, 2, 20)
    assert _parse_date("15.01.2024") == date(2024, 1, 15)
    assert _parse_date("2024-01-15") == date(2024, 1, 15)
    assert _parse_date("2024-01-15 00:00:00") == date(2024, 1, 15)
    assert _parse_date("20/02/2024") == date(2024, 2, 20)
    assert _parse_date("") is None
    assert _parse_date(None) is None
    assert _parse_date("не дата") is None
    assert _parse_date(0) is None


def test_excel_to_card_reads_dates_numbers_and_text(tmp_path):
    path = tmp_path / "order.xlsx"
    wb = openpyxl.Workbook()
    sh = wb.active
    sh.title = REQUIRED_SHEET
    sh.cell(4, 2).value = "ПЭ-010"
    sh.cell(5, 2).value = datetime(2024, 1, 15)
    sh.cell(8, 2).value = "ООО Ромашка"
    sh.cell(9, 2).value = 0000000032  # numeric INN must not become "0000000032.0"
    sh.cell(10, 2).value = "770701001"
    sh.cell(14, 2).value = "ООО Экспедитор"
    sh.cell(15, 2).value = "7812345678"
    sh.cell(16, 2).value = "781201001"
    sh.cell(30, 2).value = "Примерск, склад"
    sh.cell(31, 2).value = "Казань, терминал"
    sh.cell(32, 2).value = 45352  # 2024-03-01
    sh.cell(33, 2).value = "20.02.2024"
    sh.cell(36, 2).value = "ТНП"
    sh.cell(37, 2).value = "2,0"
    sh.cell(38, 2).value = "1 234,5"
    sh.cell(39, 2).value = "1000,25"
    sh.cell(40, 2).value = "3,5"
    sh.cell(43, 2).value = "Д-15"
    sh.cell(44, 2).value = "2024-01-10 00:00:00"
    wb.save(path)
    wb.close()

    card = excel_to_card(str(path))
    assert card.number == "ПЭ-010"
    assert card.date == date(2024, 1, 15)
    assert card.customer.inn == "0000000032"
    assert card.customer.name == "ООО Ромашка"
    assert card.loading_address == "Примерск, склад"
    assert card.unloading_address == "Казань, терминал"
    assert card.loading_date == date(2024, 3, 1)
    assert card.unloading_date == date(2024, 2, 20)
    assert card.contract_number == "Д-15"
    assert card.contract_date == date(2024, 1, 10)
    item = card.cargo_items[0]
    assert item.name == "ТНП"
    assert item.places == 2
    assert item.weight_gross == 1234.5
    assert item.weight_net == 1000.25
    assert item.volume == 3.5


def test_missing_sheet_lists_available_sheets(tmp_path):
    path = tmp_path / "other.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Смета"
    wb.create_sheet("Справочник")
    wb.save(path)
    wb.close()

    try:
        excel_to_card(str(path))
    except ExcelTemplateError as exc:
        message = str(exc)
        assert exc.sheets == ["Смета", "Справочник"]
    else:
        raise AssertionError("expected ExcelTemplateError")

    assert "1. Поручение" in message
    assert "Договор-заявка Образец-линия" in message
    assert "Смета" in message
    assert "Справочник" in message


def test_kiper_template_maps_the_contract_sheet():
    card = excel_to_card(str(KIPER_FIXTURE))

    assert card.number == "1000004"
    assert card.date == date(2025, 3, 21)
    assert card.contract_number is None
    assert card.contract_date is None

    assert card.customer.name == "ООО «Образец-линия»"
    assert card.customer.inn == "0000000064"
    assert card.customer.kpp == "000000004"
    assert card.customer.ogrn == "0000000000004"
    assert "Учебная" in card.customer.address
    assert "Телефон" not in card.customer.address
    assert card.customer.phone == "+7-000-000-00-04"
    assert card.customer.is_individual is False

    assert card.forwarder.name == "ООО «Образец-линия»"
    assert card.forwarder.inn == "0000000064"
    assert card.forwarder.kpp == "000000004"
    assert card.forwarder.ogrn == "0000000000004"

    assert card.carrier is not None
    assert card.carrier.is_individual is True
    assert card.carrier.last_name == "Образцов"
    assert card.carrier.first_name == "Михаил"
    assert card.carrier.middle_name == "Владимирович"
    assert card.carrier.inn == "000000000258"
    assert card.carrier.ogrn == "000000000000002"
    assert card.carrier.phone == "+7-000-000-00-02"

    assert card.shipper.name == 'ООО "Образец-отправка"'
    assert card.shipper.inn == "0000000089"
    assert card.shipper.kpp == "000000008"
    assert "Ташкентская" in card.shipper.address
    assert card.shipper.phone == "8-000-000-00-08"
    assert card.shipper_contact == "Образцов Сергей"

    assert 'Образец-завод' in card.consignee.name
    assert card.consignee.inn is None
    assert "Примерский" in card.consignee.address
    assert card.consignee.phone == "8-000-000-00-10"
    assert card.consignee_contact == "Алексей Антонов"

    assert "Учебный" in card.loading_address
    assert card.loading_date == date(2025, 3, 24)
    assert "9:00" in card.loading_window
    assert "Учебная площадка" in card.unloading_address
    assert card.unloading_date == date(2025, 3, 26)
    assert card.route == "Дно, Псковская обл. - Казань, Респ.Татарстан"

    item = card.cargo_items[0]
    assert item.name == "Генераторы (2 шт)"
    assert item.places == 2
    assert item.weight_gross == 12000
    assert item.weight_net is None
    assert item.volume == 8
    assert item.packaging == "подставки"
    assert "150*150*150" in item.dimensions
    assert card.loading_method == "Верхняя"
    assert card.cargo_value == 3000000
    assert "01211" in card.insurance_policy
    assert card.accompanying_documents == "ТН, ТТН"
    assert card.freight_rate == 100000
    assert card.payment_terms.startswith("без НДС")
    assert card.temperature_mode == "нет"
    assert card.seal == "нет"
    assert "ремни" in card.special_conditions
    assert card.vehicle_count == 1
    assert card.vehicle_note is None
    assert card.vehicle_type == "1"
    assert card.vehicle.startswith("DAF")
    assert card.driver_name == "Учебнов Иван Образцович"
    assert card.driver_phone == "8-000-000-00-03"
    assert "УМВД" in card.driver_passport
    assert card.customer_signatory == "Образцов А.У."
    assert card.carrier_signatory == "Образцов П.У."


def test_kiper_copy_sheet_and_text_vehicle_do_not_invent_fields(tmp_path):
    wb = openpyxl.load_workbook(KIPER_FIXTURE)
    copy = _card_from_kiper(wb[wb.sheetnames[1]])
    assert copy.number == "1000005"
    assert copy.date == date(2024, 5, 15)
    assert copy.cargo_items[0].weight_gross == 19600
    assert copy.cargo_items[0].volume == 82
    assert copy.cargo_items[0].places == 7
    assert copy.shipper.inn is None
    assert "Ташкентская" in copy.shipper.address
    assert copy.consignee.inn == "0000000096"
    assert "Образцов" in copy.unloading_address

    del wb[wb.sheetnames[0]]
    only_copy = tmp_path / "kiper-copy.xlsx"
    wb.save(only_copy)
    wb.close()
    assert excel_to_card(str(only_copy)).number == "1000005"

    both = openpyxl.load_workbook(KIPER_FIXTURE)
    old = both.create_sheet(REQUIRED_SHEET, 0)
    old.cell(4, 2).value = "ПЭ-СТАРАЯ"
    old.cell(8, 2).value = "ООО Ромашка"
    mixed = tmp_path / "both.xlsx"
    both.save(mixed)
    both.close()
    legacy = excel_to_card(str(mixed))
    assert legacy.number == "ПЭ-СТАРАЯ"
    assert legacy.customer.name == "ООО Ромашка"
    assert legacy.carrier is None
    assert legacy.freight_rate is None

    note = openpyxl.Workbook()
    sheet = note.active
    sheet.title = "Договор-заявка Образец-линия"
    sheet["A3"] = "Договор-заявка №77"
    sheet["A4"] = datetime(2024, 6, 1)
    sheet["A6"] = "Кол-во и тип ТС:"
    sheet["B6"] = "тент"
    path = tmp_path / "note.xlsx"
    note.save(path)
    note.close()
    noted = excel_to_card(str(path))
    assert noted.number == "77"
    assert noted.vehicle_note == "тент"
    assert noted.vehicle_count is None
    assert noted.vehicle_type == "1"
    assert noted.cargo_items[0].weight_net is None
    assert noted.contract_number is None


def test_unreadable_workbook_is_a_template_error(tmp_path):
    path = tmp_path / "broken.xlsx"
    path.write_bytes(b"this is not a workbook")
    try:
        excel_to_card(str(path))
    except ExcelTemplateError as exc:
        assert "Не удалось прочитать файл Excel" in str(exc)
    else:
        raise AssertionError("expected ExcelTemplateError")
