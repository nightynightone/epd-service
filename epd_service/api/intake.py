"""HTTP intake: parse documents, review the card, download УФЗ and XML."""

from __future__ import annotations

import os
import tempfile
from typing import Any
from urllib.parse import quote

from fastapi import APIRouter, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from pydantic import BaseModel, Field

from ..adapters.epd_sheet import describe_missing
from ..adapters.excel import ExcelTemplateError
from ..generators.etrn import generate_etrn
from ..generators.ezz import generate_ezz
from ..generators.pe1 import generate_pe1
from ..auth import current_user, is_work, require_work
from ..profiles import load_profile, profile_is_empty, save_profile
from ..company import box_id
from ..intake.assemble import prepare, render_xlsm
from ..intake.carrier_parser import choose_entity, parse_carrier_file, parse_carrier_text
from ..intake.demo_data import demo_directory
from ..defaults import public_defaults, save_company_defaults
from ..intake.directory import load_directory, save_directory, update_counterparty
from ..intake.driver_parser import parse_driver_file, parse_driver_text
from ..intake.common import sniff_bytes
from ..intake.order_parser import parse_order_file, parse_order_text
from ..xsd_check import OfficialSchemaRejected, xsd_headers

router = APIRouter()


def _party_box(party) -> str:
    return box_id(getattr(party, "edo_id", None) if party is not None else None)


class IntakeBody(BaseModel):
    doc_number: str = ""
    doc_date: str = ""
    order_date: str = ""
    client_rate: float | None = None
    vat_percent: float | None = None
    carrier_rate: float | None = None
    accompanying_documents: str | None = None
    shipment: dict[str, Any] = Field(default_factory=dict)
    parties: dict[str, dict[str, Any]] = Field(default_factory=dict)
    driver: dict[str, Any] = Field(default_factory=dict)
    edited_fields: dict[str, list[str]] = Field(default_factory=dict)
    edited_keys: list[str] = Field(default_factory=list)
    excerpts: dict[str, str] = Field(default_factory=dict)
    notices: list[str] = Field(default_factory=list)
    trial_id: str = ""
    changed_fields: list[str] = Field(default_factory=list)


class DirectoryBody(BaseModel):
    counterparties: list[dict[str, Any]]
    drivers: list[dict[str, Any]]


class DefaultsBody(BaseModel):
    values: dict[str, Any] = Field(default_factory=dict)
    mode: str = "replace"
    overwrite: bool = True


class ProfileBody(BaseModel):
    greeting_name: str = ""
    sender_name: str = ""
    sender_position: str = ""
    company: str = ""
    phone: str = ""
    email: str = ""


def _intake_page():
    candidates = [
        "/app/intake.html",
        os.path.join(os.getcwd(), "intake.html"),
        os.path.join(os.path.dirname(__file__), "..", "..", "intake.html"),
    ]
    for path in candidates:
        if os.path.exists(path):
            return FileResponse(path)
    raise HTTPException(status_code=404, detail="intake page not found")


@router.get("/intake/", include_in_schema=False)
@router.get("/intake")
def intake_page():
    return _intake_page()


@router.get("/intake/session")
def intake_session(request: Request):
    user_id = current_user(request)
    if user_id:
        return {"mode": "work", "configured": _auth_configured(), "user": user_id, "profile_empty": profile_is_empty(load_profile(user_id))}
    return {"mode": "demo", "configured": _auth_configured(), "user": None, "profile_empty": False}


@router.get("/intake/profile")
def read_profile_endpoint(request: Request):
    user_id = require_work(request)
    profile = load_profile(user_id)
    return {"user": user_id, "profile": profile, "empty": profile_is_empty(profile)}


@router.put("/intake/profile")
def write_profile_endpoint(body: ProfileBody, request: Request):
    user_id = require_work(request)
    saved = save_profile(user_id, body.model_dump())
    return {"status": "saved", "user": user_id, "profile": saved, "empty": profile_is_empty(saved)}


@router.get("/intake/demo")
def intake_demo():
    return demo_directory()


@router.get("/intake/directory")
def read_directory_endpoint(request: Request):
    require_work(request)
    return load_directory()


@router.put("/intake/directory")
def write_directory_endpoint(body: DirectoryBody, request: Request):
    require_work(request)
    current = load_directory()
    data = {"counterparties": body.counterparties, "drivers": body.drivers}
    if current.get("defaults"):
        data["defaults"] = current["defaults"]
    save_directory(data)
    return {"status": "saved", "counterparties": len(body.counterparties), "drivers": len(body.drivers)}


@router.get("/intake/defaults")
def read_defaults_endpoint(request: Request):
    require_work(request)
    return public_defaults()


@router.put("/intake/defaults")
def write_defaults_endpoint(body: DefaultsBody, request: Request):
    require_work(request)
    mode = (body.mode or "replace").strip().lower()
    if mode not in {"replace", "merge"}:
        raise HTTPException(status_code=400, detail="Режим должен быть replace или merge.")
    saved = save_company_defaults(body.values, mode=mode, overwrite=body.overwrite)
    return {"status": "saved", "saved": saved, "mode": mode}


class DirectoryUpdateBody(BaseModel):
    inn: str = ""
    name: str = ""
    fields: dict[str, str] = Field(default_factory=dict)


@router.post("/intake/directory/update")
def update_directory_endpoint(body: DirectoryUpdateBody, request: Request):
    require_work(request)
    directory = load_directory()
    try:
        result = update_counterparty(directory, body.inn, body.name, body.fields)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    save_directory(directory)
    return result


@router.get("/intake/trial.json")
def trial_json(request: Request):
    require_work(request)
    from ..trial import export_rows

    return {"rows": export_rows()}


@router.get("/intake/trial.csv")
def trial_csv(request: Request):
    require_work(request)
    from ..trial import export_csv

    return Response(
        content=export_csv(),
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": "attachment; filename=\"trial.csv\""},
    )


@router.post("/intake/parse/order")
async def parse_order_endpoint(
    file: UploadFile | None = File(None),
    text: str = Form(""),
):
    if file is not None and file.filename:
        path = await _store_upload(file)
        try:
            return parse_order_file(path)
        finally:
            os.unlink(path)
    if text.strip():
        return parse_order_text(text)
    raise HTTPException(status_code=400, detail="Нужен файл заявки или текст")


@router.post("/intake/parse/carrier")
async def parse_carrier_endpoint(
    file: UploadFile | None = File(None),
    text: str = Form(""),
    edo_id: str = Form(""),
):
    if file is not None and file.filename:
        path = await _store_upload(file)
        try:
            return parse_carrier_file(path, edo_id=edo_id)
        finally:
            os.unlink(path)
    if text.strip():
        return parse_carrier_text(text, edo_id=edo_id)
    raise HTTPException(status_code=400, detail="Нужна карточка перевозчика: PDF или текст")


@router.post("/intake/parse/driver")
async def parse_driver_endpoint(
    file: UploadFile | None = File(None),
    text: str = Form(""),
):
    if file is not None and file.filename:
        path = await _store_upload(file)
        try:
            return parse_driver_file(path)
        finally:
            os.unlink(path)
    if text.strip():
        return parse_driver_text(text)
    raise HTTPException(status_code=400, detail="Нужна карточка водителя: PDF или текст")


def _company_defaults(request: Request):
    """Saved company values for a work session. Public and demo requests get none."""
    if not is_work(request):
        return None
    from ..defaults import load_company_defaults

    return load_company_defaults()


@router.post("/intake/review")
def review_endpoint(body: IntakeBody, request: Request):
    prepared = prepare(
        body.model_dump(),
        _directory_for(request),
        use_profile=is_work(request),
        saved=_company_defaults(request),
    )
    if is_work(request):
        from ..trial import start_trial

        prepared["trial_id"] = start_trial()
    return _public_review(prepared)


@router.post("/intake/xlsm")
def xlsm_endpoint(body: IntakeBody, request: Request):
    user_id = current_user(request)
    prepared, blob = render_xlsm(
        body.model_dump(),
        _directory_for(request),
        use_profile=user_id is not None,
        saved=_company_defaults(request),
        letter_profile=load_profile(user_id) if user_id else None,
    )
    _finish_trial(request, body, "xlsm")
    number = prepared["values"].get("doc.number") or "ufz"
    return Response(
        content=blob,
        media_type="application/vnd.ms-excel.sheet.macroEnabled.12",
        headers={"Content-Disposition": _content_disposition(f"UFZ_{number}.xlsm")},
    )


@router.post("/intake/xml")
def xml_endpoint(body: IntakeBody, request: Request, document: str = "pe1"):
    document = (document or "pe1").lower()
    if document not in {"pe1", "ezz", "etrn"}:
        raise HTTPException(status_code=400, detail="Документ: pe1, ezz или etrn")
    from .main import _ready, _shipment_id, shipments

    prepared, _blob = render_xlsm(
        body.model_dump(),
        _directory_for(request),
        use_profile=is_work(request),
        saved=_company_defaults(request),
    )
    gaps = (prepared.get("missing") or {}).get(document, {}).get("fields") or []
    if gaps:
        labels = {item["key"]: item["label"] for item in gaps}
        text, items = describe_missing([item["key"] for item in gaps], labels)
        return JSONResponse(status_code=400, content={"detail": text, "missing": items})
    try:
        from ..adapters.epd_sheet import card_from_mapping

        card = card_from_mapping(prepared["projected"])
    except ExcelTemplateError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    _ready(card, document)
    shipment_id = _shipment_id(card.number)
    if is_work(request):
        shipments[shipment_id] = card
    from .main import _document_xml, _fns_filename

    if document == "pe1":
        xml = _document_xml(
            lambda: generate_pe1(card, _party_box(card.forwarder), _party_box(card.customer)),
            "utf-8",
        )
        encoding = "utf-8"
        filename = _fns_filename(xml, f"PE1_{shipment_id}.xml")
    elif document == "ezz":
        xml = _document_xml(
            lambda: generate_ezz(card, _party_box(card.carrier), _party_box(card.forwarder)),
            "windows-1251",
        )
        encoding = "windows-1251"
        filename = _fns_filename(xml, f"EZZ_{shipment_id}.xml")
    else:
        xml = _document_xml(
            lambda: generate_etrn(
                card,
                _party_box(card.carrier),
                _party_box(card.consignee),
                _party_box(card.forwarder),
            ),
            "windows-1251",
        )
        encoding = "windows-1251"
        filename = _fns_filename(xml, f"ETRN_{shipment_id}.xml")
    headers = {
        "Content-Disposition": _content_disposition(filename),
        "X-Shipment-Id": shipment_id.encode("ascii", "ignore").decode("ascii") or "shipment",
    }
    headers.update(_xsd_headers(document, xml, encoding))
    _finish_trial(request, body, document)
    return Response(
        content=xml.encode(encoding),
        media_type="application/xml",
        headers=headers,
    )


def _xsd_headers(document: str, xml: str, encoding: str) -> dict:
    try:
        return xsd_headers(document, xml, encoding)
    except OfficialSchemaRejected as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


def carrier_choice(parsed: dict, inn: str = "") -> dict:
    """Helper for the UI and tests: the entity selected by 2BM-id or by hand."""
    return choose_entity(parsed, inn=inn, edo_id=parsed.get("edo_id") or "")


def _auth_configured() -> bool:
    from ..auth import configured

    return configured()


def _directory_for(request: Request):
    if is_work(request):
        return None
    return demo_directory()


def _finish_trial(request: Request, body: IntakeBody, document: str) -> None:
    if not is_work(request) or not body.trial_id:
        return
    from ..trial import finish_trial

    finish_trial(body.trial_id, body.changed_fields, document)


def _public_review(prepared: dict) -> dict:
    return {
        "warnings": prepared["warnings"],
        "matches": prepared["matches"],
        "driver_match": prepared["driver_match"],
        "missing": prepared["missing"],
        "checks": prepared["checks"],
        "decisions": prepared.get("decisions") or [],
        "sources": prepared.get("sources") or {},
        "trial_id": prepared.get("trial_id") or "",
        "values": prepared["values"],
        "projected": prepared["projected"],
        "parties": prepared["parties"],
        "driver": prepared["driver"],
        "carrier_rate": prepared.get("carrier_rate"),
    }


async def _store_upload(upload: UploadFile) -> str:
    data = await upload.read()
    name = (upload.filename or "").lower()
    suffix = os.path.splitext(name)[1].strip()
    # A phone or a browser often sends the PDF as "blob" or "file" with no
    # extension. The bytes, not the name, decide that it is a PDF.
    if sniff_bytes(data[:8192]) == "pdf":
        suffix = ".pdf"
    elif suffix not in {".xls", ".xlsx", ".xlsm", ".pdf", ".docx", ".txt", ".text"}:
        suffix = ".bin"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(data)
        return tmp.name


def _content_disposition(filename: str) -> str:
    cleaned = filename.replace("\r", "").replace("\n", "").replace('"', "")
    ascii_name = cleaned.encode("ascii", "ignore").decode("ascii") or "document.bin"
    return f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quote(cleaned, safe='')}"
