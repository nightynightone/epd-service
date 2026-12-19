"""Regression & end-to-end tests for #52 (VIN, color, model) and #49 (batch Excel -> zip).

All companies, drivers, vehicles and numbers here are fictional.
"""

import io
import zipfile
from pathlib import Path

from fastapi.testclient import TestClient

from epd_service.api.main import app
from epd_service.intake.assemble import prepare, render_xlsm
from epd_service.intake.driver_parser import parse_driver_text
from epd_service.intake.structured_text import parse_structured_text
from epd_service.models.shipment import ShipmentCard
from tests.session_login import login_work
from tests.test_xsd_documents import _card

ROOT = Path(__file__).resolve().parent.parent
EMPTY_DIRECTORY = {"counterparties": [], "drivers": []}


def _make_sample_ufz(tmp_path: Path, number: str) -> bytes:
    from tests.test_excel_ufz import HAND, _fill

    values = dict(HAND)
    values["doc.number"] = number
    path = _fill(tmp_path / f"{number}.xlsm", values, printed=True)
    return path.read_bytes()


# --- #52: VIN, color and model of vehicle -----------------------------------

def test_structured_text_parses_vin_color_and_model():
    text = """#ТС
Марка: ГАЗ
Модель: ГАЗель NEXT
VIN: x96a21r32g0000001
Цвет: белый
Госномер: А123ВС77
#ВОДИТЕЛЬ
ФИО: Образцов Пётр Учебнович
"""
    parsed = parse_structured_text(text, default_section="driver")
    d = parsed["driver"]
    assert d["make"] == "ГАЗ"
    assert d["model"] == "ГАЗель NEXT"
    assert d["vin"] == "X96A21R32G0000001"
    assert d["color"] == "белый"
    assert d["plate"] == "А123ВС77"
    assert parsed["warnings"] == []


def test_free_text_driver_parser_extracts_vin_color_and_model():
    text = (
        "Водитель Примернов Сергей Иванович, автомобиль ГАЗ, модель 3302, "
        "цвет серый, VIN: X96330200G1234567, госномер А123ВС77"
    )
    res = parse_driver_text(text)
    d = res["driver"]
    assert d["vin"] == "X96330200G1234567"
    assert d["color"] == "серый"
    assert d["model"] == "3302"


def test_vin_color_model_preserved_in_assemble_model_and_intake_ui():
    prepared = prepare(
        {
            "doc_number": "1001",
            "doc_date": "2026-12-06",
            "parties": {"client": {"name": "ООО «ПРИМЕР»", "short_name": "ПРИМЕР", "inn": "9696000180"}},
            "driver": {
                "last_name": "Образцов",
                "first_name": "Пётр",
                "plate": "А123ВС77",
                "make": "ГАЗ",
                "model": "3302",
                "vin": "X96330200G1234567",
                "color": "белый",
            },
            "shipment": {"cargo.name": "панели"},
        },
        EMPTY_DIRECTORY,
        use_profile=False,
    )
    assert prepared["driver"]["model"] == "3302"
    assert prepared["driver"]["vin"] == "X96330200G1234567"
    assert prepared["driver"]["color"] == "белый"

    card = _card(vehicle_model="3302", vehicle_vin="X96330200G1234567", vehicle_color="белый")
    assert isinstance(card, ShipmentCard)
    assert card.vehicle_vin == "X96330200G1234567"
    assert card.vehicle_color == "белый"
    assert card.vehicle_model == "3302"

    intake_html = (ROOT / "intake.html").read_text(encoding="utf-8")
    assert '["model", "Модель"]' in intake_html
    assert '["vin", "VIN"]' in intake_html
    assert '["color", "Цвет"]' in intake_html


# --- #49: Batch processing: multiple UFZ -> zip with XML and report ---------

def test_batch_excel_to_zip_with_three_valid_files_and_one_broken(tmp_path, monkeypatch):
    client = TestClient(app)
    login_work(client, monkeypatch)

    ufz1 = _make_sample_ufz(tmp_path, "П-101")
    ufz2 = _make_sample_ufz(tmp_path, "П-102")
    ufz3 = _make_sample_ufz(tmp_path, "П-103")
    broken = b"not-an-excel-file-at-all"

    resp = client.post(
        "/shipments/from-excel/batch",
        files=[
            ("files", ("trip_101.xlsm", ufz1, "application/vnd.ms-excel.sheet.macroEnabled.12")),
            ("files", ("trip_102.xlsm", ufz2, "application/vnd.ms-excel.sheet.macroEnabled.12")),
            ("files", ("broken_trip.xlsx", broken, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
            ("files", ("trip_103.xlsm", ufz3, "application/vnd.ms-excel.sheet.macroEnabled.12")),
        ],
        data={"documents": "pe1,ezz,etrn"},
    )
    assert resp.status_code == 200
    assert resp.headers["content-type"].startswith("application/zip")
    assert resp.headers["x-batch-total"] == "4"
    assert resp.headers["x-batch-failed"] == "1"

    with zipfile.ZipFile(io.BytesIO(resp.content)) as z:
        names = z.namelist()
        assert "отчёт.txt" in names
        report = z.read("отчёт.txt").decode("utf-8")
        assert "Всего файлов: 4" in report
        assert "trip_101.xlsm" in report
        assert "trip_102.xlsm" in report
        assert "trip_103.xlsm" in report
        assert "broken_trip.xlsx — ОШИБКА" in report
        xml_files = [n for n in names if n.endswith(".xml")]
        # At least one XML per valid UFZ (e.g. PE1 draft/ready)
        assert len(xml_files) >= 3
        assert any(n.startswith("01_trip_101/") for n in xml_files)
        assert any(n.startswith("02_trip_102/") for n in xml_files)
        assert any(n.startswith("04_trip_103/") for n in xml_files)


def test_excel_page_has_batch_ui_and_keeps_single_mode_and_signers():
    page = (ROOT / "excel_to_xml.html").read_text(encoding="utf-8")
    assert 'id="batch-form"' in page
    assert 'id="batch-files"' in page
    assert 'multiple' in page
    assert '/shipments/from-excel/batch' in page
    # Single mode and signer overrides panel still intact
    assert 'id="form"' in page
    assert 'id="signers-panel"' in page
    assert 'id="override-signer-fio"' in page
    assert 'id="download-all"' in page
