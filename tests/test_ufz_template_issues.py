"""Regression tests for UFZ template fixes (#29, #30, #32, #33, #40, #48).

All companies, people, addresses and codes here are fictional.
"""

import io
import zipfile

import openpyxl
from openpyxl import load_workbook

from epd_service.adapters.excel import excel_to_card
from epd_service.intake.assemble import prepare, render_xlsm
from epd_service.intake.common import format_forwarder_requisites
from epd_service.intake.directory import COUNTERPARTY_COLUMNS, _read_sheet

EMPTY_DIRECTORY = {"counterparties": [], "drivers": []}


def _sample_payload(**overrides):
    payload = {
        "doc_number": "1001",
        "doc_date": "2026-12-06",
        "client_rate": 59170,
        "parties": {
            "client": {
                "name": "ООО «ПРИМЕР»",
                "short_name": "ПРИМЕР",
                "inn": "9696000254",
                "kpp": "969601001",
                "address": "190000, г. Примерск, ул. Учебная, д. 2",
                "phone": "+7-000-000-00-02",
            },
            "forwarder": {
                "name": "ООО «Образец-Экспедитор»",
                "short_name": "Образец-Экспедитор",
                "inn": "9696000180",
                "kpp": "969602001",
                "index": "190000",
                "address": "190000, г. Примерск, ул. Учебная, д. 1, офис 10",
                "phone": "+7-000-000-00-01",
                "ati_code": "111222",
            },
            "shipper": {
                "name": "ООО «Образец-Отправитель»",
                "short_name": "Образец-Отправитель",
                "inn": "9696000333",
                "address": "190000, г. Примерск, ул. Складская, д. 3",
            },
            "consignee": {
                "name": "ООО «Образец-Получатель»",
                "short_name": "Образец-Получатель",
                "inn": "9696000444",
                "address": "190001, г. Образцов, ул. Приёмная, д. 4",
            },
            "carrier": {
                "name": "ООО «Образец-Перевозчик»",
                "short_name": "Образец-Перевозчик",
                "inn": "9696000555",
                "kpp": "969605001",
                "address": "190002, г. Образцов, пр. Длинный, д. 99, корпус 2, строение 3, помещение 45, офис 108",
                "phone": "+7-000-000-00-05",
                "ati_code": "777888",
            },
        },
        "shipment": {
            "cargo.name": "панели учебные",
            "cargo.places": 4,
            "cargo.weight_gross_kg": 3200,
            "cargo.volume_m3": 1.8,
            "load.address": "190000, г. Примерск, ул. Складская, д. 3",
            "unload.address": "190001, г. Образцов, ул. Приёмная, д. 4",
            "load.date_from": "2026-12-07",
            "unload.date_from": "2026-12-08",
        },
    }
    payload.update(overrides)
    return payload


# --- #29: B5:B6 merge + top alignment + row height on «Договор-заявка ТЭ» ----

def test_carrier_contract_merges_b5_b6_and_sizes_rows_for_long_text():
    payload = _sample_payload()
    payload["parties"]["carrier"]["address"] = (
        "190002, г. Образцов, ул. Очень Длинная Улица Для Проверки Высоты Строк, "
        "дом 99, корпус 2, строение 3, литера А, помещение 45, офис 108, контактный терминал северный"
    )
    _prepared, blob = render_xlsm(payload, EMPTY_DIRECTORY, use_profile=False)

    # Macros and zip structure stay intact.
    with zipfile.ZipFile(io.BytesIO(blob)) as archive:
        assert "xl/vbaProject.bin" in archive.namelist()

    wb = load_workbook(io.BytesIO(blob), data_only=False)
    try:
        tz = wb["Договор-заявка ТЭ"]
        merges = {str(rng) for rng in tz.merged_cells.ranges}
        assert "B5:B6" in merges
        assert "D5:D6" in merges
        assert tz["B5"].alignment.wrap_text is True
        assert tz["B5"].alignment.vertical == "top"
        assert tz["D5"].alignment.wrap_text is True
        assert tz["D5"].alignment.vertical == "top"
        h5 = tz.row_dimensions[5].height or 0
        h6 = tz.row_dimensions[6].height or 0
        assert h5 + h6 > 62.25
    finally:
        wb.close()


# --- #30: carrier ATI code in D7 + «Код АТИ» column in «Контрагенты» --------

def test_carrier_ati_code_is_written_to_d7_and_directory_column():
    directory = {
        "counterparties": [{
            "name": "ООО «Образец-Перевозчик»",
            "short_name": "Образец-Перевозчик",
            "inn": "9696000555",
            "ati_code": "654321",
        }],
        "drivers": [],
    }
    payload = _sample_payload()
    payload["parties"]["carrier"].pop("ati_code")  # should be inherited from directory

    prepared = prepare(payload, directory, use_profile=False)
    assert prepared["parties"]["carrier"]["ati_code"] == "654321"

    _prepared, blob = render_xlsm(payload, directory, use_profile=False)
    wb = load_workbook(io.BytesIO(blob), data_only=True)
    try:
        tz = wb["Договор-заявка ТЭ"]
        assert str(tz["B7"].value) == "111222"
        assert str(tz["D7"].value) == "654321"
        kg = wb["Контрагенты"]
        assert kg["Y1"].value == "Код АТИ"
        ati_values = [row[24] for row in kg.iter_rows(min_row=2, values_only=True) if len(row) > 24 and row[24]]
        assert "654321" in [str(v) for v in ati_values]
    finally:
        wb.close()


def test_old_directory_without_ati_column_still_reads_cleanly():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Короткое имя", "Тип", "Полное название", "", "ИНН"])
    ws.append(["ПРИМЕР", "ЮЛ", "ООО «ПРИМЕР»", "", "9696000254"])
    records = _read_sheet(ws, COUNTERPARTY_COLUMNS, "short_name")
    assert len(records) == 1
    assert records[0]["short_name"] == "ПРИМЕР"
    assert "ati_code" not in records[0]


# --- #32: «Адрес погрузки:» label in «1. Поручение»!A17 ---------------------

def test_loading_address_label_is_present_in_a17_and_b17_stays_intact():
    _prepared, blob = render_xlsm(_sample_payload(), EMPTY_DIRECTORY, use_profile=False)
    wb = load_workbook(io.BytesIO(blob), data_only=True)
    try:
        order = wb["1. Поручение"]
        assert order["A17"].value == "Адрес погрузки:"
        assert "Складская" in str(order["B17"].value or "")
    finally:
        wb.close()


# --- #33: accountant letter date formula is locale-independent + ruble format -

def test_accountant_letter_uses_locale_independent_date_and_currency_format():
    _prepared, blob = render_xlsm(_sample_payload(), EMPTY_DIRECTORY, use_profile=False)

    wb_f = load_workbook(io.BytesIO(blob), data_only=False)
    try:
        order = wb_f["1. Поручение"]
        f_a45 = str(order["A45"].value or "")
        f_b46 = str(order["B46"].value or "")
        assert "DD.MM.YYYY" not in f_a45
        assert "DAY(" in f_a45 and "MONTH(" in f_a45 and "YEAR(" in f_a45
        assert "ДД.ММ.ГГГГ" not in f_b46
        assert "DAY(" in f_b46 and "MONTH(" in f_b46 and "YEAR(" in f_b46
        assert "₽" in (order["A46"].number_format or "")
    finally:
        wb_f.close()

    wb_v = load_workbook(io.BytesIO(blob), data_only=True)
    try:
        order = wb_v["1. Поручение"]
        assert "от 06.12.2026" in str(order["A45"].value or "")
        assert "DD.MM.YYYY" not in str(order["A45"].value or "")
        assert "от 06.12.2026" in str(order["B46"].value or "")
        assert "ДД.ММ.ГГГГ" not in str(order["B46"].value or "")
        assert order["A46"].value == 59170
    finally:
        wb_v.close()


# --- #40: no duplicate postal index in forwarder requisites ------------------

def test_forwarder_requisites_does_not_duplicate_postal_index():
    with_dup = format_forwarder_requisites({
        "name": "ООО «ПРИМЕР»",
        "inn": "9696000180",
        "index": "190000",
        "address": "190000, г. Примерск, ул. Учебная, д. 1",
        "phone": "+7-000-000-00-01",
    })
    assert with_dup.count("190000") == 1
    assert "190000, г. Примерск" in with_dup

    without_in_addr = format_forwarder_requisites({
        "name": "ООО «ПРИМЕР»",
        "inn": "9696000180",
        "index": "190000",
        "address": "г. Примерск, ул. Учебная, д. 1",
    })
    assert "190000, г. Примерск" in without_in_addr


# --- #48: volume prints with a comma and reads back via /excel ---------------

def test_volume_prints_with_comma_and_roundtrips_through_excel_parser(tmp_path):
    _prepared, blob = render_xlsm(_sample_payload(), EMPTY_DIRECTORY, use_profile=False)
    path = tmp_path / "ufz.xlsm"
    path.write_bytes(blob)

    wb = load_workbook(path, data_only=True)
    try:
        b21 = str(wb["1. Поручение"]["B21"].value or "")
        assert "1,8 м.куб." in b21
        assert "1.8 м.куб." not in b21
        b46 = str(wb["1. Поручение"]["B46"].value or "")
        assert "1,8 м.куб." in b46
    finally:
        wb.close()

    card = excel_to_card(str(path))
    assert card.cargo_items[0].volume == 1.8
