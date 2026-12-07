"""A PDF is never decoded as text, and «Распознано» never receives the bytes."""

from __future__ import annotations

import json
import zlib
from pathlib import Path

from fastapi.testclient import TestClient
from pypdf import PdfWriter

from epd_service.api.main import app
from epd_service.intake.carrier_parser import parse_carrier_file, parse_carrier_text
from epd_service.intake.common import SCAN_WARNING, UNREADABLE_WARNING, is_garbage_text, pdf_text
from epd_service.intake.driver_parser import parse_driver_file, parse_driver_text
from epd_service.intake.order_parser import parse_order_file, parse_order_text

FIXTURES = Path(__file__).resolve().parent / "fixtures"
CARRIER_PDF = FIXTURES / "sample_carrier.pdf"
DRIVER_PDF = FIXTURES / "sample_driver.pdf"
CONTRACT_PDF = FIXTURES / "sample_paper_contract.pdf"
EDO = "2BM-000000000184-000000000000000000000000001"
NUMBER_ROW = "-5.04 1456 3 40 3 3 53.76"
MARKERS = ("%PDF", "endstream", "endobj", "FlateDecode", "startxref", NUMBER_ROW, "\ufffd", "# Pr")


def _blob(payload) -> str:
    return json.dumps(payload, ensure_ascii=False)


def _assert_clean(payload) -> None:
    blob = _blob(payload)
    for marker in MARKERS:
        assert marker not in blob, marker


def _write(path: Path, data: bytes) -> str:
    path.write_bytes(data)
    return str(path)


def _pdf(parts: list[bytes]) -> bytes:
    body = b"%PDF-1.4\n" + b"".join(parts)
    offsets = []
    cursor = len(b"%PDF-1.4\n")
    for part in parts:
        offsets.append(cursor)
        cursor += len(part)
    xref = b"xref\n0 %d\n0000000000 65535 f \n" % (len(parts) + 1)
    xref += b"".join(f"{offset:010d} 00000 n \n".encode() for offset in offsets)
    trailer = (
        b"trailer\n<< /Size " + str(len(parts) + 1).encode()
        + b" /Root 1 0 R >>\nstartxref\n" + str(len(body)).encode()
        + b"\n%%EOF\n"
    )
    return body + xref + trailer


def _page(stream: bytes, extra: list[bytes], *, flate: bool = False) -> bytes:
    data = zlib.compress(stream) if flate else stream
    if flate:
        contents = b"<< /Length %d /Filter /FlateDecode >>\nstream\n" % len(data)
        contents += data + b"\nendstream\nendobj\n"
    else:
        contents = b"<< /Length %d >>\nstream\n" % len(data) + data + b"endstream\nendobj\n"
    return _pdf([
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 400] "
        b"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>\nendobj\n",
        b"4 0 obj\n" + contents,
        *extra,
    ])


def _operator_pdf(*, flate: bool) -> bytes:
    stream = b"BT /F1 12 Tf 40 200 Td (-5.04 1456 3 40 3 3 53.76 text # Pr) Tj ET\n"
    font = b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n"
    return _page(stream, [font], flate=flate)


def _cid_pdf(*, flate: bool) -> bytes:
    """CID font without a ToUnicode map. Extraction is not the page text."""
    stream = b"BT /F1 12 Tf 40 200 Td <0A1B0C2D0E3F1020> Tj ET\n-5.04 1456 3 40 3 3 53.76 10 Td\n"
    font = [
        b"5 0 obj\n<< /Type /Font /Subtype /Type0 /BaseFont /CIDFont "
        b"/Encoding /Identity-H /DescendantFonts [6 0 R] >>\nendobj\n",
        b"6 0 obj\n<< /Type /Font /Subtype /CIDFontType2 /BaseFont /CIDFont "
        b"/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 500 >>\nendobj\n",
    ]
    return _page(stream, font, flate=flate)


def test_sample_pdfs_still_parse_and_misnamed_copies_do_too(tmp_path):
    carrier = parse_carrier_file(str(CARRIER_PDF), edo_id=EDO)
    assert carrier["selected_inn"] == "000000000184"
    assert "Образцова" in carrier["entities"][0]["name"]
    _assert_clean(carrier)

    driver = parse_driver_file(str(DRIVER_PDF))
    assert driver["driver"]["last_name"] == "Образцов"
    assert driver["driver"]["plate"]
    _assert_clean(driver)

    contract = parse_carrier_file(str(CONTRACT_PDF))
    assert contract["entities"][0]["inn"] == "000000000184"
    assert "Образцова" in contract["entities"][0]["name"]
    _assert_clean(contract)

    # The production failure: the same PDF stored without a .pdf suffix
    # (phone upload "blob", or a .txt name) used to be utf-8-decoded.
    for source, parser, marker in (
        (CARRIER_PDF, lambda path: parse_carrier_file(path, edo_id=EDO), "000000000184"),
        (DRIVER_PDF, parse_driver_file, "Образцов"),
        (CONTRACT_PDF, parse_carrier_file, "000000000184"),
    ):
        data = source.read_bytes()
        assert b"FlateDecode" in data or b"%PDF" in data
        for name in ("card.bin", "card.txt", "blob", "card.pdf "):
            path = _write(tmp_path / f"{source.stem}-{name}", data)
            parsed = parser(path)
            blob = _blob(parsed)
            assert marker in blob
            _assert_clean(parsed)
            # Unique names: the loop reuses tmp_path, so remove the copy.
            Path(path).unlink()


def test_plain_text_upload_still_parses(tmp_path):
    path = tmp_path / "order.txt"
    path.write_text(
        'Заказчик: ООО "Образец-заказчик", ИНН 0000000025, КПП 000000002\n'
        "Адрес погрузки: г. Примерск, ул. Образцовая, д. 8\n",
        encoding="utf-8",
    )
    parsed = parse_order_file(str(path))
    assert parsed["parties"]["client"]["inn"] == "0000000025"
    assert "Образцовая" in parsed["shipment"]["load.address"]
    assert UNREADABLE_WARNING not in parsed["warnings"]


def test_scan_without_text_layer_is_not_bytes(tmp_path):
    path = tmp_path / "scan.pdf"
    writer = PdfWriter()
    writer.add_blank_page(width=300, height=300)
    with path.open("wb") as handle:
        writer.write(handle)
    text, warnings = pdf_text(str(path))
    assert text == ""
    assert SCAN_WARNING in warnings

    for parser in (parse_order_file, parse_carrier_file, parse_driver_file):
        parsed = parser(str(path))
        assert SCAN_WARNING in parsed["warnings"]
        _assert_clean(parsed)
    order = parse_order_file(str(path))
    assert order["parties"]["client"] == {}
    assert parse_carrier_file(str(path))["entities"] == []
    driver = parse_driver_file(str(path))
    assert driver["driver"] == {}
    assert driver["scan_without_text"] is True


def test_compressed_stream_and_cid_without_tounicode_are_not_shown(tmp_path):
    operator = tmp_path / "operators.pdf"
    operator.write_bytes(_operator_pdf(flate=True))
    extracted, warnings = pdf_text(str(operator))
    assert extracted == ""
    assert warnings == [UNREADABLE_WARNING]
    assert is_garbage_text(NUMBER_ROW + " text # Pr")

    cid = tmp_path / "cid.pdf"
    cid.write_bytes(_cid_pdf(flate=True))
    cid_text, cid_warnings = pdf_text(str(cid))
    assert cid_text == ""
    assert cid_warnings == [UNREADABLE_WARNING]

    for path in (operator, cid):
        assert b"FlateDecode" in path.read_bytes()
        for parser in (parse_order_file, parse_carrier_file, parse_driver_file):
            parsed = parser(str(path))
            assert UNREADABLE_WARNING in parsed["warnings"]
            _assert_clean(parsed)
            if parser is parse_carrier_file:
                assert parsed["entities"] == []
            if parser is parse_driver_file:
                assert parsed["driver"] == {}
        order = parse_order_file(str(path))
        assert order["parties"]["client"] == {}
        assert order["shipment"] == {}


def test_pasted_pdf_dump_and_photo_do_not_become_a_name(tmp_path):
    dump = CARRIER_PDF.read_bytes().decode("utf-8", errors="replace")
    assert "%PDF" in dump
    for parser in (parse_carrier_text, parse_driver_text, parse_order_text):
        parsed = parser(dump)
        assert UNREADABLE_WARNING in parsed["warnings"]
        _assert_clean(parsed)
    assert parse_carrier_text(dump)["entities"] == []

    photo = tmp_path / "photo.jpg"
    photo.write_bytes(
        b"\xff\xd8\xff\xe0\x00\x10JFIF\x00\x01"
        + "ИП Образцова ИНН 000000000184 text # Pr".encode("utf-8")
        + b"\xff\xd9"
    )
    parsed = parse_carrier_file(str(photo))
    assert parsed["entities"] == []
    assert UNREADABLE_WARNING in parsed["warnings"]
    _assert_clean(parsed)
    assert "000000000184" not in _blob(parsed)


def test_api_hides_bytes_on_intake_and_client(tmp_path):
    data = CARRIER_PDF.read_bytes()
    jpeg = b"\xff\xd8\xff\xe0" + b"\x00" * 16 + b"%PDF endstream # Pr"
    with TestClient(app) as client:
        named = client.post(
            "/intake/parse/carrier",
            data={"edo_id": EDO},
            files={"file": ("blob", data, "application/octet-stream")},
        )
        assert named.status_code == 200
        body = named.json()
        assert body["selected_inn"] == "000000000184"
        _assert_clean(body)

        as_text = client.post(
            "/intake/parse/carrier",
            files={"file": ("card.txt", data, "text/plain")},
        )
        assert as_text.status_code == 200
        assert any(item["inn"] == "000000000184" for item in as_text.json()["entities"])
        _assert_clean(as_text.json())

        photo = client.post(
            "/intake/parse/carrier",
            files={"file": ("photo.jpg", jpeg, "image/jpeg")},
        )
        assert photo.status_code == 200
        assert photo.json()["entities"] == []
        assert UNREADABLE_WARNING in photo.json()["warnings"]
        _assert_clean(photo.json())

        pasted = client.post("/intake/parse/driver", data={"text": NUMBER_ROW + " text # Pr endstream"})
        assert pasted.status_code == 200
        assert pasted.json()["driver"] == {}
        assert UNREADABLE_WARNING in pasted.json()["warnings"]
        _assert_clean(pasted.json())

        client_blob = client.post(
            "/client/parse",
            files={"file": ("blob", CONTRACT_PDF.read_bytes(), "application/pdf")},
        )
        assert client_blob.status_code == 200
        _assert_clean(client_blob.json())

        client_txt = client.post(
            "/client/parse",
            files={"file": ("order.txt", data, "text/plain")},
        )
        assert client_txt.status_code == 200
        _assert_clean(client_txt.json())
        assert "endstream" not in client_txt.text
        assert "%PDF" not in client_txt.text
