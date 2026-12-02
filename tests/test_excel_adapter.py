from datetime import date, datetime

import openpyxl

from epd_service.adapters.excel import (
    REQUIRED_SHEET,
    ExcelTemplateError,
    _parse_date,
    excel_to_card,
)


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
    path = tmp_path / "kiper.xlsm"
    wb = openpyxl.Workbook()
    wb.active.title = "Договор-заявка Образец-линия"
    wb.create_sheet("Справочник")
    wb.save(path)
    wb.close()

    try:
        excel_to_card(str(path))
    except ExcelTemplateError as exc:
        message = str(exc)
        assert exc.sheets == ["Договор-заявка Образец-линия", "Справочник"]
    else:
        raise AssertionError("expected ExcelTemplateError")

    assert "1. Поручение" in message
    assert "Договор-заявка Образец-линия" in message
    assert "Справочник" in message


def test_unreadable_workbook_is_a_template_error(tmp_path):
    path = tmp_path / "broken.xlsx"
    path.write_bytes(b"this is not a workbook")
    try:
        excel_to_card(str(path))
    except ExcelTemplateError as exc:
        assert "Не удалось прочитать файл Excel" in str(exc)
    else:
        raise AssertionError("expected ExcelTemplateError")
