"""Regression tests for 3. Доверенность (A11 short + merge + wrap, A27 alignment), forwarder.ati_code default, and vertical Водители_и_ТС block."""

from __future__ import annotations

import io
import shutil
import subprocess
import zipfile
from xml.etree import ElementTree as ET

import pytest
from openpyxl import load_workbook

from epd_service.defaults import DEFAULT_KEYS, field_catalog
from epd_service.intake.assemble import render_xlsm
from epd_service.intake.directory import TEMPLATE_PATH


def _fictional_payload(forwarder_pos: str = "", forwarder_ati: str = "") -> dict:
    return {
        "doc_number": "ОБР-202",
        "doc_date": "2026-12-23",
        "parties": {
            "client": {"name": "ООО «ПРИМЕР-ЗАКАЗЧИК»", "short_name": "ПРИМЕР-ЗАКАЗЧИК", "inn": "0000000025"},
            "consignee": {"name": "ООО «ПРИМЕР-ПОЛУЧАТЕЛЬ»", "short_name": "ПРИМЕР-ПОЛУЧАТЕЛЬ", "inn": "0000000032"},
            "forwarder": {
                "name": "ООО «ПРИМЕР-ЭКСПЕДИТОР»",
                "short_name": "ПРИМЕР-ЭКСПЕДИТОР",
                "inn": "0000000018",
                "kpp": "000001001",
                "ogrn": "0000000000001",
                "address": "190000, Российская Федерация, г. Примерск, внутригородская территория округ Учебный, ул. Тестовая, д. 15, корп. 1, лит. А, кв. 42",
                "phone": "+7-000-000-00-01",
                "signatory_fio": "Образцов Пётр Учебнович",
                "signatory_position": forwarder_pos,
                "ati_code": forwarder_ati,
            },
            "carrier": {
                "name": "ИП Примернов Иван Учебнович",
                "short_name": "ИП Примернов И.У.",
                "inn": "000000000184",
                "ati_code": "900002",
            },
        },
        "driver": {
            "last_name": "Примернов",
            "first_name": "Иван",
            "middle_name": "Учебнович",
            "phone": "+70000000002",
            "passport_series": "4001",
            "passport_number": "123456",
            "passport_issued_by": "ТП №10 ОУФМС по г. Примерску",
            "passport_issued_date": "2010-05-15",
            "make": "ГАЗель",
            "plate": "А123ВС77",
        },
        "shipment": {
            "cargo.name": "Образец груза",
            "load.address": "190000, г. Примерск, ул. Учебная, д. 1",
            "unload.address": "190001, г. Образцов, ул. Тестовая, д. 2",
        },
    }


def test_doverennost_a11_short_merged_wrapped_and_a27_aligned_with_defaults():
    assert "forwarder.ati_code" in DEFAULT_KEYS
    assert any(item["key"] == "forwarder.ati_code" for item in field_catalog())

    saved = {
        "forwarder.signatory_position": "Генеральный директор",
        "forwarder.ati_code": "900001",
    }
    _prep, blob = render_xlsm(_fictional_payload(), {"counterparties": [], "drivers": []}, use_profile=False, saved=saved)

    with zipfile.ZipFile(TEMPLATE_PATH, 'r') as tmpl, zipfile.ZipFile(io.BytesIO(blob), 'r') as out:
        assert out.read('xl/vbaProject.bin') == tmpl.read('xl/vbaProject.bin')
        assert out.read('xl/drawings/drawing8.xml') == tmpl.read('xl/drawings/drawing8.xml')

    wb = load_workbook(io.BytesIO(blob), keep_vba=True)
    try:
        ws3 = wb["3. Доверенность"]
        a11 = ws3["A11"].value
        assert a11 == "ООО «ПРИМЕР-ЭКСПЕДИТОР» (ИНН 0000000018, КПП 000001001, ОГРН 0000000000001)"
        assert "внутригородская" not in a11
        assert "A11:D11" in {str(r) for r in ws3.merged_cells.ranges}
        assert ws3["A11"].alignment.wrap_text is True

        a27 = ws3["A27"].value
        assert "Генеральный директор" in a27
        assert a27.index("_____________") >= 45

        ws_tz = wb["Договор-заявка ТЭ"]
        assert str(ws_tz["B7"].value) == "900001"
        assert str(ws_tz["D7"].value) == "900002"
        assert str(wb["Договор-заявка ИПК"]["B6"].value) == "900001"
    finally:
        wb.close()


def test_doverennost_a27_pads_signature_line_even_without_position():
    _prep, blob = render_xlsm(_fictional_payload(forwarder_pos=""), {"counterparties": [], "drivers": []}, use_profile=False)
    wb = load_workbook(io.BytesIO(blob), data_only=False)
    try:
        a27 = wb["3. Доверенность"]["A27"].value
        assert a27.index("_____________") >= 45
        assert "Образцов Пётр Учебнович" in a27
    finally:
        wb.close()


@pytest.mark.skipif(shutil.which('soffice') is None, reason='LibreOffice not installed')
def test_vertical_driver_block_links_to_row2_and_recalculates_cleanly(tmp_path):
    _prep, blob = render_xlsm(_fictional_payload(), {"counterparties": [], "drivers": []}, use_profile=False)
    wb_f = load_workbook(io.BytesIO(blob), data_only=False)
    wb_v = load_workbook(io.BytesIO(blob), data_only=True)
    try:
        ws_f = wb_f["Водители_и_ТС"]
        ws_v = wb_v["Водители_и_ТС"]
        assert ws_f["AB1"].value and ws_f["AC1"].value
        assert ws_f["AC3"].value == "Примернов"
        assert ws_f["AC17"].value == "А123ВС77"
        assert ws_f["B2"].value == '=IF(AC3="","",AC3)'
        assert ws_f["P2"].value == '=IF(AC17="","",AC17)'
        assert ws_v["B2"].value == "Примернов"
        assert ws_v["P2"].value == "А123ВС77"
        assert ws_f["AC10"].number_format == ws_f["I2"].number_format
        assert ws_f["AC10"].is_date
        # Column A below row 2 stays clean for ДАННЫЕ!C12 dropdown validation
        for r in range(3, 30):
            assert ws_f[f"A{r}"].value in (None, "")
    finally:
        wb_f.close()
        wb_v.close()

    out = tmp_path / 'ufz_vertical.xlsm'
    out.write_bytes(blob)
    cp = subprocess.run(
        ['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', str(tmp_path), str(out)],
        capture_output=True, text=True, check=False,
    )
    assert cp.returncode == 0, cp.stderr
    recalc = load_workbook(tmp_path / 'ufz_vertical.xlsx', data_only=True)
    try:
        ws_p = recalc["1. Поручение"]
        assert "ГАЗель" in str(ws_p["B34"].value or "")
        assert "А123ВС77" in str(ws_p["B34"].value or "")
        assert "Примернов" in str(ws_p["B35"].value or "")
        assert "4001" in str(ws_p["B36"].value or "")
        for coord in ("B34", "B35", "B36"):
            val = str(ws_p[coord].value or "")
            assert not any(err in val for err in ("#REF!", "#VALUE!", "#NAME?", "#N/A"))
    finally:
        recalc.close()
