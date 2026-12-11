"""Client-facing order page. Nothing from these requests is stored."""

from __future__ import annotations

import os
import re
import tempfile
from typing import Any
from urllib.parse import quote

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from pydantic import BaseModel, Field

from ..adapters.epd_sheet import describe_missing, ensure_document_ready
from ..auth import is_work
from ..adapters.excel import ExcelTemplateError, excel_to_card
from ..generators.etrn import generate_etrn
from ..generators.ezz import generate_ezz
from ..generators.pe1 import generate_pe1
from ..xsd_check import OfficialSchemaRejected, xsd_headers
from ..intake.client_order import (
    excel_filename,
    forwarder_party,
    public_order,
    sample_order,
    workbook_bytes,
    xml_filename,
)
from ..intake.common import sniff_bytes
from ..intake.order_parser import parse_order_file, parse_order_text

router = APIRouter()

_UPLOAD_SUFFIXES = {".xls", ".xlsx", ".xlsm", ".pdf", ".docx", ".txt", ".text"}


class ClientOrderBody(BaseModel):
    order_number: str = ""
    order_date: str = ""
    parties: dict[str, Any] = Field(default_factory=dict)
    shipment: dict[str, Any] = Field(default_factory=dict)
    warnings: list[Any] = Field(default_factory=list)


def _demo_forwarder() -> dict:
    from ..intake.demo_data import demo_directory

    for party in demo_directory()["counterparties"]:
        blob = f"{party.get('name') or ''} {party.get('short_name') or ''}".casefold()
        if "экспедитор" in blob:
            shown = {}
            for key in ("name", "short_name", "type", "address"):
                text = str(party.get(key) or "").strip()
                if text:
                    shown[key] = text
            return shown
    return {"name": "ООО «Образец-экспедитор»", "short_name": "Образец-экспедитор", "type": "ЮЛ"}


def _payload(body: ClientOrderBody) -> dict:
    if hasattr(body, "model_dump"):
        return body.model_dump()
    return body.dict()


def _page():
    candidates = [
        "/app/client.html",
        os.path.join(os.getcwd(), "client.html"),
        os.path.join(os.path.dirname(__file__), "..", "..", "client.html"),
    ]
    for path in candidates:
        if os.path.exists(path):
            return FileResponse(path)
    raise HTTPException(status_code=404, detail="client page not found")


@router.get("/client/", include_in_schema=False)
@router.get("/client")
def client_page():
    return _page()


@router.get("/client/forwarder")
def client_forwarder(request: Request):
    if not is_work(request):
        party = _demo_forwarder()
        return {"party": party, "found": True, "demo": True}
    party = forwarder_party()
    return {"party": party, "found": bool(party.get("name")), "demo": False}


@router.get("/client/sample")
def client_sample():
    content = workbook_bytes(sample_order(), sample=True)
    return _file(content, "Образец-заявки.xlsx", _XLSX)


@router.post("/client/parse")
async def parse_client_order(
    request: Request,
    file: UploadFile | None = File(None),
    text: str = Form(""),
):
    if file is not None and file.filename:
        suffix = os.path.splitext(file.filename.lower())[1].strip()
        if suffix == ".doc":
            raise HTTPException(
                status_code=400,
                detail="Файл .doc не читается. Сохраните его как .docx.",
            )
        data = await file.read()
        # Magic bytes win: a PDF named "blob" or "card.txt" is still a PDF.
        if sniff_bytes(data[:8192]) == "pdf":
            suffix = ".pdf"
        elif suffix not in _UPLOAD_SUFFIXES:
            suffix = ".bin"
        path = await _store_bytes(data, suffix)
        try:
            parsed = parse_order_file(path)
        finally:
            if os.path.exists(path):
                os.unlink(path)
        return public_order(parsed, use_profile=is_work(request))
    if text.strip():
        return public_order(parse_order_text(text), use_profile=is_work(request))
    raise HTTPException(status_code=400, detail="Вставьте текст заявки или выберите файл.")


@router.post("/client/excel")
def client_excel(body: ClientOrderBody, request: Request):
    work = is_work(request)
    order = public_order(_payload(body), use_profile=work)
    content = workbook_bytes(order, use_profile=False)
    return _file(content, excel_filename(order.get("order_number") or ""), _XLSX)


@router.post("/client/xml")
def client_xml(body: ClientOrderBody, request: Request, document: str = "pe1"):
    document = (document or "pe1").lower()
    if document not in {"pe1", "ezz", "etrn"}:
        raise HTTPException(status_code=400, detail="Документ: pe1, ezz или etrn")
    work = is_work(request)
    order = public_order(_payload(body), use_profile=work)
    missing = (order.get("missing") or {}).get(document, {}).get("fields") or []
    if missing:
        labels = {item["key"]: item["label"] for item in missing}
        text, items = describe_missing([item["key"] for item in missing], labels)
        return JSONResponse(status_code=400, content={"detail": text, "missing": items})
    path = _write_temp(workbook_bytes(order, use_profile=False))
    encoding = "utf-8" if document == "pe1" else "windows-1251"
    try:
        try:
            saved = None
            rules = False
            if work:
                from ..defaults import load_company_defaults, rules_enabled

                saved = load_company_defaults()
                rules = rules_enabled(saved)
            card = excel_to_card(path, saved=saved, vehicle_rules=rules)
            ensure_document_ready(card, document)
        except ExcelTemplateError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        from .main import _document_xml, _fns_filename

        xml = _document_xml(lambda: _generate_client_xml(card, document), encoding)
    finally:
        if os.path.exists(path):
            os.unlink(path)
    filename = _fns_filename(xml, xml_filename(order.get("order_number") or ""))
    headers = {"Content-Disposition": _content_disposition(filename)}
    headers.update(_xsd_headers(document, xml, encoding))
    return Response(
        content=xml.encode(encoding),
        media_type=f"application/xml; charset={encoding}",
        headers=headers,
    )


def _generate_client_xml(card, document: str) -> str:
    forwarder = (card.forwarder.edo_id or "").strip() if card.forwarder else ""
    if document == "ezz":
        carrier = (card.carrier.edo_id or "").strip() if card.carrier else ""
        return generate_ezz(card, carrier, forwarder)
    if document == "etrn":
        carrier = (card.carrier.edo_id or "").strip() if card.carrier else ""
        consignee = (card.consignee.edo_id or "").strip() if card.consignee else ""
        return generate_etrn(card, carrier, consignee, forwarder)
    return generate_pe1(card, **_box_ids(card))


def _xsd_headers(document: str, xml: str, encoding: str) -> dict:
    try:
        return xsd_headers(document, xml, encoding)
    except OfficialSchemaRejected as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


def _box_ids(card) -> dict:
    """Pass an ЭДО id only when the card already has one. No stand-in ids."""
    kwargs = {}
    expeditor = (card.forwarder.edo_id or "").strip() if card.forwarder else ""
    client_id = (card.customer.edo_id or "").strip() if card.customer else ""
    if expeditor:
        kwargs["expeditor_box_id"] = expeditor
    if client_id:
        kwargs["client_box_id"] = client_id
    return kwargs


_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _file(content: bytes, filename: str, media_type: str) -> Response:
    return Response(
        content=content,
        media_type=media_type,
        headers={"Content-Disposition": _content_disposition(filename)},
    )


async def _store_bytes(data: bytes, suffix: str) -> str:
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix or ".bin") as tmp:
        tmp.write(data)
        return tmp.name


def _write_temp(content: bytes) -> str:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp.write(content)
        return tmp.name


def _content_disposition(filename: str) -> str:
    cleaned = filename.replace("\r", "").replace("\n", "").replace('"', "")
    ascii_name = cleaned.encode("ascii", "ignore").decode("ascii")
    ascii_name = re.sub(r"[^A-Za-z0-9._-]+", "", ascii_name).strip(".-_")
    if not re.search(r"[A-Za-z0-9]", ascii_name):
        ascii_name = "document.bin"
    return f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quote(cleaned, safe='')}"
