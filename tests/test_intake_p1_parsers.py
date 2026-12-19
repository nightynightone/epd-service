"""Regression tests for intake parsers: times (#35), contract cells (#36), order number (#37), trip contacts (#38).

All companies, people and numbers here are made up.
"""

import io
from pathlib import Path

import openpyxl
from openpyxl import load_workbook

from epd_service.intake.assemble import prepare, render_xlsm
from epd_service.intake.common import parse_schedule
from epd_service.intake.order_parser import _apply_contract, _apply_contract_row4, parse_order_text

ROOT = Path(__file__).resolve().parent.parent
EMPTY_DIRECTORY = {"counterparties": [], "drivers": []}


# --- #35: time with a comma -------------------------------------------------

def test_comma_and_dot_times_parse_as_clock():
    assert parse_schedule("12.12.2026 11,00-17,00")["time_from"] == "11:00"
    assert parse_schedule("12.12.2026 11,00-17,00")["time_to"] == "17:00"
    assert parse_schedule("12.12.2026 с 9.30 до 18.00")["time_from"] == "09:30"
    assert parse_schedule("12.12.2026 с 9:30 до 18:00")["time_to"] == "18:00"


def test_order_text_unload_time_with_comma_reaches_the_card():
    order = parse_order_text(
        "Заказчик: ООО «ПРИМЕР»\n"
        "Дата погрузки: 11.12.2026 с 9,00 до 12,00\n"
        "Дата выгрузки: 12.12.2026 11,00-17,00\n"
    )
    shipment = order["shipment"]
    assert shipment["load.time_from"] == "09:00"
    assert shipment["load.time_to"] == "12:00"
    assert shipment["unload.date_from"] == "2026-12-12"
    assert shipment["unload.time_from"] == "11:00"
    assert shipment["unload.time_to"] == "17:00"


def test_impossible_time_is_left_empty_with_a_warning():
    order = parse_order_text("Дата выгрузки: 12.12.2026 25,00-17,70\n")
    assert "unload.time_from" not in order["shipment"]
    assert any("не распознано" in note for note in order["warnings"])


# --- #36: «Договор ТЭО №/от» with the number in the next cells -----------------

def _sheet(row, cells):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    for col, value in cells.items():
        sheet.cell(row, col).value = value
    return sheet


def test_contract_number_and_date_from_the_cells_after_the_label():
    from datetime import datetime

    sheet = _sheet(4, {2: "Договор ТЭО №/от", 3: "ТЭО-ОБРАЗЕЦ-12", 4: datetime(2026, 2, 1)})
    shipment = {}
    _apply_contract_row4(sheet, shipment)
    assert shipment["contract.name"] == "Договор ТЭО"
    assert shipment["contract.number"] == "ТЭО-ОБРАЗЕЦ-12"
    assert shipment["contract.date"] == "2026-02-01"


def test_contract_cells_in_another_row_and_columns():
    sheet = _sheet(5, {1: "Договор ТЭО №/от", 2: "№", 3: "45", 5: "03.04.2026"})
    shipment = {}
    _apply_contract_row4(sheet, shipment, 5)
    assert shipment["contract.number"] == "45"
    assert shipment["contract.date"] == "2026-04-03"


def test_value_without_digits_is_not_a_contract_number():
    sheet = _sheet(4, {2: "Договор ТЭО №/от", 3: "/от", 4: "б/н"})
    shipment = {}
    _apply_contract_row4(sheet, shipment)
    assert "contract.number" not in shipment
    blob = {}
    _apply_contract(blob, "Договор ТЭО: №/от")
    assert "contract.number" not in blob
    blob = {}
    _apply_contract(blob, "Договор ТЭО: номер")
    assert "contract.number" not in blob


def test_single_line_contract_still_works():
    shipment = {}
    _apply_contract(shipment, "Договор ТЭО № 12 от 01.02.2026")
    assert shipment["contract.number"] == "12"
    assert shipment["contract.date"] == "2026-02-01"


def test_contract_date_differs_from_directory_gives_a_warning():
    directory = {
        "counterparties": [{
            "name": "ООО «ПРИМЕР»",
            "short_name": "ПРИМЕР",
            "inn": "9696000254",
            "contract_number": "12",
            "contract_date": "2026-01-15",
        }],
        "drivers": [],
    }
    prepared = prepare({
        "doc_number": "1",
        "doc_date": "2026-12-01",
        "parties": {"client": {"name": "ООО «ПРИМЕР»", "short_name": "ПРИМЕР", "inn": "9696000254"}},
        "shipment": {"contract.number": "12", "contract.date": "2026-02-01"},
    }, directory, use_profile=False)
    assert prepared["values"]["contract.date"] == "2026-02-01"
    assert any("отличается от справочника" in note for note in prepared["warnings"])


# --- #37: the number from the client file does not replace yours --------------

def test_client_order_number_is_kept_separately():
    order = parse_order_text("Номер заявки: 77\nЗаказчик: ООО «ПРИМЕР»\n")
    assert order["client_order_number"] == order["order_number"]
    assert order["client_order_number"] == "77"


def test_typed_doc_number_wins_over_the_client_file_in_the_ufz():
    prepared = prepare({
        "doc_number": "1001",
        "doc_date": "2026-12-01",
        "parties": {"client": {"name": "ООО «ПРИМЕР»", "short_name": "ПРИМЕР", "inn": "9696000254"}},
        "shipment": {"cargo.name": "панели"},
    }, EMPTY_DIRECTORY, use_profile=False)
    assert prepared["values"]["doc.number"] == "1001"


def test_intake_page_fills_the_number_only_when_empty_and_syncs_both_fields():
    page = (ROOT / "intake.html").read_text(encoding="utf-8")
    assert "client_order_number" in page
    assert "if (clientNumber && !ownNumber)" in page
    assert "В файле клиента №" in page and "оставлен ваш №" in page
    assert "function syncDocNumber()" in page
    assert '[data-ship="doc.number"]' in page


# --- #38: shipper contact is the trip's own value ---------------------------

def test_shipper_contact_with_the_client_short_name_goes_to_the_trip():
    _prepared, blob = render_xlsm({
        "doc_number": "1",
        "doc_date": "2026-12-01",
        "parties": {
            "client": {
                "name": "ООО «ПРИМЕР»", "short_name": "ПРИМЕР", "inn": "9696000254",
                "phone": "+7-000-000-00-01", "contact_person": "Образцов И.И.",
            },
            "shipper": {
                "name": "ООО «ПРИМЕР»", "short_name": "ПРИМЕР", "inn": "9696000254",
                "phone": "+7-000-000-00-02", "contact_person": "Складов П.П.",
            },
            "consignee": {
                "name": "ООО «Образец-получатель»", "short_name": "Образец-получатель", "inn": "9696000180",
                "phone": "+7-000-000-00-03", "contact_person": "Приёмов С.С.",
            },
        },
        "shipment": {"cargo.name": "панели"},
    }, EMPTY_DIRECTORY, use_profile=False)
    workbook = load_workbook(io.BytesIO(blob), data_only=False)
    try:
        data = workbook["ДАННЫЕ"]
        assert data["C113"].value == "Складов П.П."
        assert data["C111"].value == "+7-000-000-00-02"
        assert data["C126"].value == "Приёмов С.С."
        assert data["C124"].value == "+7-000-000-00-03"
        assert str(data["C72"].value).startswith("=")
        names = [row[0] for row in workbook["Контрагенты"].iter_rows(min_row=2, values_only=True) if row[0]]
        assert names.count("ПРИМЕР") == 1
    finally:
        workbook.close()
    shown = load_workbook(io.BytesIO(blob), data_only=True)
    try:
        assert shown["ДАННЫЕ"]["C72"].value == "+7-000-000-00-01"
    finally:
        shown.close()
