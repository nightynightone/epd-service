from fastapi import Body, FastAPI, Form, HTTPException, Request, UploadFile, File
from pydantic import BaseModel
from fastapi.responses import Response, FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.encoders import jsonable_encoder
from fastapi.exceptions import RequestValidationError
from starlette.exceptions import HTTPException as StarletteHTTPException
from starlette.types import ASGIApp, Receive, Scope, Send
from uvicorn.middleware.proxy_headers import ProxyHeadersMiddleware
from ..models.shipment import ShipmentCard
from ..generators.pe1 import generate_pe1
from ..generators.ezz import generate_ezz
from ..generators.etrn import generate_etrn
from ..adapters.excel import excel_to_card, ExcelTemplateError
from ..adapters.epd_sheet import ensure_document_ready
from ..auth import COOKIE, MAX_AGE, authenticate, require_work
from ..profiles import load_profile, profile_is_empty
from ..buildinfo import VERSION, info as build_info
import io
import logging
import re
import tempfile
import os
import zipfile
from urllib.parse import quote

logger = logging.getLogger(__name__)


class JsonErrorMiddleware:
    """Turn unhandled errors into JSON while still inside CORSMiddleware.

    FastAPI's handler for ``Exception`` is installed on ServerErrorMiddleware,
    which sits outside CORS. The plain-text 500 that produces has no
    Access-Control-Allow-Origin header, and Safari reports the upload as
    ``TypeError: Load failed``.
    """

    def __init__(self, app: ASGIApp) -> None:
        self.app = app

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] != "http":
            await self.app(scope, receive, send)
            return
        try:
            await self.app(scope, receive, send)
        except Exception as exc:
            response = _json_error(exc)
            await response(scope, receive, send)


def _json_error(exc: Exception) -> JSONResponse:
    if isinstance(exc, StarletteHTTPException):
        headers = dict(exc.headers) if exc.headers else None
        return JSONResponse(status_code=exc.status_code, content={"detail": exc.detail}, headers=headers)
    if isinstance(exc, RequestValidationError):
        return JSONResponse(status_code=422, content={"detail": jsonable_encoder(exc.errors())})
    logger.exception("Unhandled error")
    return JSONResponse(status_code=500, content={"detail": "Internal Server Error"})


app = FastAPI(
    title="EPD Service",
    description="Сервис подготовки электронных перевозочных документов по правилам ФНС (прототип)",
    version=VERSION
)

# Added first so it stays inside CORSMiddleware (last add_middleware is outermost).
# Proxy headers are outermost: Railway terminates TLS and forwards http unless
# X-Forwarded-Proto is trusted. A 307 Location of http://... becomes a 500 there.
app.add_middleware(JsonErrorMiddleware)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)
app.add_middleware(ProxyHeadersMiddleware, trusted_hosts="*")

shipments: dict[str, ShipmentCard] = {}


@app.get("/version")
def version():
    return build_info()


@app.get("/")
def root():
    return {
        "message": "EPD Service prototype",
        "docs": "/docs",
        "excel": "/excel",
        "intake": "/intake",
        "client": "/client",
        "documents": ["pe1", "ezz", "etrn"]
    }


def _excel_page_response():
    candidates = [
        "/app/excel_to_xml.html",
        os.path.join(os.getcwd(), "excel_to_xml.html"),
        os.path.join(os.path.dirname(__file__), "..", "..", "excel_to_xml.html"),
        os.path.join(os.path.dirname(__file__), "..", "excel_to_xml.html"),
    ]
    for path in candidates:
        if os.path.exists(path):
            return FileResponse(path)
    raise HTTPException(status_code=404, detail="excel page not found")


@app.get("/excel/", include_in_schema=False)
@app.get("/excel")
def excel_page():
    # Both paths are real routes. A 307 from /excel/ to /excel is built with the
    # internal http scheme behind Railway and the edge responds with 500.
    return _excel_page_response()


@app.post("/login")
def login(request: Request, password: str = Form("")):
    user_id, value = authenticate(password)
    response = JSONResponse({"mode": "work", "user": user_id, "profile_empty": profile_is_empty(load_profile(user_id))})
    response.set_cookie(
        COOKIE,
        value,
        max_age=MAX_AGE,
        httponly=True,
        samesite="lax",
        secure=_https(request),
        path="/",
    )
    return response


@app.post("/logout")
def logout():
    response = JSONResponse({"mode": "demo"})
    response.delete_cookie(COOKIE, path="/")
    return response


def _https(request: Request) -> bool:
    forwarded = request.headers.get("x-forwarded-proto", "")
    return forwarded.split(",")[0].strip().lower() == "https" or request.url.scheme == "https"


@app.post("/shipments", response_model=dict)
def create_shipment(card: ShipmentCard, request: Request):
    require_work(request)
    shipment_id = _shipment_id(card.number)
    shipments[shipment_id] = card
    return {"id": shipment_id, "status": "created"}


@app.get("/shipments/{shipment_id}")
def get_shipment(shipment_id: str, request: Request):
    require_work(request)
    if shipment_id not in shipments:
        raise HTTPException(status_code=404, detail="Shipment not found")
    return shipments[shipment_id]


def _excel_suffix(filename: str) -> str:
    # ``.xlsx`` also ends with ``.xls``, so the longer suffixes are checked first.
    if filename.endswith(".xlsm"):
        return ".xlsm"
    if filename.endswith(".xlsx"):
        return ".xlsx"
    if filename.endswith(".xls"):
        return ".xls"
    raise HTTPException(status_code=400, detail="Нужен файл .xlsx, .xlsm или .xls")


def _ready(card, document: str) -> None:
    try:
        ensure_document_ready(card, document)
    except ExcelTemplateError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


def _encoding_failure(encoding: str, exc: UnicodeEncodeError) -> HTTPException:
    return HTTPException(
        status_code=400,
        detail=f"Текст документа не кодируется в {encoding}: символ не входит в эту кодировку",
    )


@app.post("/shipments/from-excel")
async def create_from_excel(request: Request, file: UploadFile = File(...)):
    require_work(request)
    filename = (file.filename or "").lower()
    suffix = _excel_suffix(filename)
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name
    try:
        try:
            from ..defaults import load_company_defaults, rules_enabled

            saved = load_company_defaults()
            card = excel_to_card(tmp_path, saved=saved, vehicle_rules=rules_enabled(saved))
        except ExcelTemplateError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc
        shipment_id = _shipment_id(card.number)
        shipments[shipment_id] = card
        payload = {"id": shipment_id, "status": "created", "number": card.number}
        if card.warnings:
            payload["warnings"] = list(card.warnings)
        return payload
    finally:
        os.unlink(tmp_path)




def _safe_folder(filename: str, index: int, used: set[str]) -> str:
    stem = os.path.splitext(os.path.basename(filename or f"file-{index}"))[0].strip() or f"file-{index}"
    safe = re.sub(r'[\\/:*?"<>|]+', "_", stem).strip(" .") or f"file-{index}"
    candidate = f"{index:02d}_{safe}"
    while candidate in used:
        candidate += "_"
    used.add(candidate)
    return candidate


@app.post("/shipments/from-excel/batch")
async def batch_from_excel(
    request: Request,
    files: list[UploadFile] = File(...),
    documents: str = Form("pe1,ezz,etrn"),
    signer_fio: str = Form(""),
    signer_position: str = Form(""),
    client_signer_fio: str = Form(""),
):
    """Process multiple UFZ Excel files into one zip with per-trip XML folders and a summary report (#49)."""
    require_work(request)
    if not files:
        raise HTTPException(status_code=400, detail="Нужен хотя бы один файл Excel.")

    from ..defaults import load_company_defaults, rules_enabled

    allowed = ("pe1", "ezz", "etrn")
    selected = [k.strip().lower() for k in (documents or "").split(",") if k.strip().lower() in allowed]
    if not selected:
        selected = list(allowed)

    titles = {
        "pe1": "ПЭ",
        "ezz": "ЭЗЗ",
        "etrn": "ЭТрН",
    }
    overrides = None
    if any(x.strip() for x in (signer_fio, signer_position, client_signer_fio)):
        overrides = SignerOverrides(
            signer_fio=signer_fio.strip() or None,
            signer_position=signer_position.strip() or None,
            client_signer_fio=client_signer_fio.strip() or None,
        )

    saved = load_company_defaults()
    use_rules = rules_enabled(saved)

    buffer = io.BytesIO()
    used_folders: set[str] = set()
    report_blocks: list[str] = []
    ok_count = 0
    failed_count = 0
    xml_count = 0

    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for idx, upload in enumerate(files, start=1):
            orig_name = upload.filename or f"file-{idx}.xlsx"
            suffix = _excel_suffix(orig_name.lower())
            data = await upload.read()
            tmp_path = ""
            try:
                with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                    tmp.write(data)
                    tmp_path = tmp.name
                card = excel_to_card(tmp_path, saved=saved, vehicle_rules=use_rules)
                card = _with_signer_overrides(card, overrides)
            except Exception as exc:
                failed_count += 1
                report_blocks.append(
                    f"[{idx}] {orig_name} — ОШИБКА\n"
                    f"  Причина: {exc}"
                )
                continue
            finally:
                if tmp_path and os.path.exists(tmp_path):
                    os.unlink(tmp_path)

            folder = _safe_folder(orig_name, idx, used_folders)
            built: list[str] = []
            missing: list[str] = []
            for kind in selected:
                attempt = _document_attempt(card, kind)
                if attempt["ready"]:
                    rel = f"{folder}/{attempt['filename']}"
                    archive.writestr(rel, attempt["xml"].encode(attempt["encoding"]))
                    built.append(f"{titles[kind]} ({attempt['filename']})")
                    xml_count += 1
                else:
                    missing.append(f"{titles[kind]}: {attempt['detail']}")

            if built and not missing:
                status = "OK"
                ok_count += 1
            elif built:
                status = "ЧАСТИЧНО"
                ok_count += 1
            else:
                status = "ОШИБКА"
                failed_count += 1

            lines = [f"[{idx}] {orig_name} (№ {card.number or 'б/н'}) — {status}"]
            if built:
                lines.append("  Собраны XML: " + ", ".join(built))
            if card.warnings:
                lines.append("  Предупреждения / подстановки:")
                for w in card.warnings:
                    lines.append(f"    - {w}")
            if missing:
                lines.append("  Не собраны:")
                for m in missing:
                    lines.append(f"    - {m}")
            report_blocks.append("\n".join(lines))

        header = (
            f"Пакетная обработка УФЗ -> XML\n"
            f"Всего файлов: {len(files)} | С XML: {ok_count} | С ошибками: {failed_count} | XML в архиве: {xml_count}\n"
            + "=" * 60
            + "\n\n"
        )
        archive.writestr("отчёт.txt", (header + "\n\n".join(report_blocks) + "\n").encode("utf-8"))

    headers = {
        "Content-Disposition": _content_disposition("paket-xml.zip"),
        "X-Batch-Total": str(len(files)),
        "X-Batch-Ok": str(ok_count),
        "X-Batch-Failed": str(failed_count),
        "X-Batch-Xml-Count": str(xml_count),
    }
    return Response(
        content=buffer.getvalue(),
        media_type="application/zip",
        headers=headers,
    )


def _shipment_id(number: str) -> str:
    """One URL path segment. A slash in «б/н» otherwise 404s the XML route."""
    text = (number or "").strip()
    for char in (" ", "/", "\\"):
        text = text.replace(char, "-")
    return text or "bez-nomera"


def _header_value(value: str) -> str:
    """HTTP headers are latin-1. A Russian status such as «draft: пустой подписант»
    is percent-encoded (UTF-8), so the ПЭ draft download is not a 500."""
    try:
        value.encode("latin-1")
    except UnicodeEncodeError:
        return quote(value, safe=" :")
    return value


def _content_disposition(filename: str) -> str:
    """Header value that stays latin-1 when the document number is Cyrillic.

    Starlette encodes response headers as latin-1. ``filename=ПЭ-001.xml``
    raised UnicodeEncodeError and the XML download became a 500.
    """
    cleaned = filename.replace("\r", "").replace("\n", "").replace('"', "")
    ascii_name = cleaned.encode("ascii", "ignore").decode("ascii") or "document.xml"
    utf8_name = quote(cleaned, safe="")
    return f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{utf8_name}"


def _fns_filename(xml_content: str, fallback: str) -> str:
    match = re.search(r'ИдФайл="([^"]+)"', xml_content)
    name = match.group(1) if match else fallback
    if not name.lower().endswith(".xml"):
        name += ".xml"
    return name


def _document_xml(builder, encoding: str) -> str:
    from ..generators.fns_xml import DocumentIncomplete

    try:
        return builder()
    except DocumentIncomplete as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except UnicodeEncodeError as exc:
        raise _encoding_failure(encoding, exc) from exc


def _xml_response(xml_content: str, filename: str, encoding: str = "utf-8", document: str = ""):
    headers = {"Content-Disposition": _content_disposition(filename)}
    if document:
        headers.update(_xsd_headers(document, xml_content, encoding))
    headers = {key: _header_value(value) for key, value in headers.items()}
    return Response(
        content=xml_content.encode(encoding),
        media_type="application/xml",
        headers=headers,
    )


def _xsd_headers(document: str, xml: str, encoding: str) -> dict:
    from ..xsd_check import OfficialSchemaRejected, xsd_headers

    try:
        return xsd_headers(document, xml, encoding)
    except OfficialSchemaRejected as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


def _edo(party) -> str:
    if party is None:
        return ""
    return party.edo_id or ""


def _checked_document(
    card,
    kind: str,
    *,
    expeditor_box_id: str = "",
    client_box_id: str = "",
    carrier_box_id: str = "",
    consignee_box_id: str = "",
) -> tuple[str, str]:
    """XML that passed the required fields and the official schema, plus its encoding."""
    _ready(card, kind)
    if kind == "pe1":
        encoding = "utf-8"
        xml = _document_xml(
            lambda: generate_pe1(
                card,
                expeditor_box_id or _edo(card.forwarder),
                client_box_id or _edo(card.customer),
            ),
            encoding,
        )
    elif kind == "ezz":
        encoding = "windows-1251"
        xml = _document_xml(
            lambda: generate_ezz(
                card,
                carrier_box_id or _edo(card.carrier),
                _edo(card.forwarder),
            ),
            encoding,
        )
    elif kind == "etrn":
        encoding = "windows-1251"
        xml = _document_xml(
            lambda: generate_etrn(
                card,
                carrier_box_id or _edo(card.carrier),
                consignee_box_id or _edo(card.consignee),
                _edo(card.forwarder),
            ),
            encoding,
        )
    else:
        raise HTTPException(status_code=400, detail="Документ: pe1, ezz или etrn")
    _xsd_headers(kind, xml, encoding)
    return xml, encoding


def _document_attempt(card, kind: str) -> dict:
    try:
        xml, encoding = _checked_document(card, kind)
    except HTTPException as exc:
        if exc.status_code != 400:
            raise
        detail = exc.detail if isinstance(exc.detail, str) else str(exc.detail)
        return {"ready": False, "detail": detail, "xml": "", "encoding": "", "filename": ""}
    return {
        "ready": True,
        "detail": "",
        "xml": xml,
        "encoding": encoding,
        "filename": _fns_filename(xml, f"{kind}.xml"),
    }


class SignerOverrides(BaseModel):
    signer_fio: str = ""
    signer_position: str = ""
    client_signer_fio: str = ""


def _with_signer_overrides(card: ShipmentCard, overrides: SignerOverrides | None) -> ShipmentCard:
    if overrides is None:
        return card
    fio = (overrides.signer_fio or "").strip()
    pos = (overrides.signer_position or "").strip()
    client_fio = (overrides.client_signer_fio or "").strip()
    if not (fio or pos or client_fio):
        return card
    copy = card.model_copy(deep=True)
    def _set_party_signer(party, name: str = "", position: str = "") -> None:
        if party is None:
            return
        if name:
            party.signer = name
            inn_digits = re.sub(r"\D", "", party.inn or "")
            if len(inn_digits) != 12:
                party.last_name = None
                party.first_name = None
                party.middle_name = None
        if position:
            party.signer_position = position

    if fio or pos:
        _set_party_signer(copy.forwarder, fio, pos)
        _set_party_signer(copy.shipper, fio, pos)
    if client_fio:
        _set_party_signer(copy.customer, client_fio)
    return copy


def _card_or_404(shipment_id: str):
    if shipment_id not in shipments:
        raise HTTPException(status_code=404, detail="Shipment not found")
    return shipments[shipment_id]


@app.post("/shipments/{shipment_id}/documents/readiness")
def document_readiness(
    shipment_id: str,
    request: Request,
    overrides: SignerOverrides | None = Body(default=None),
):
    """Whether each XML can be downloaded, with the missing-field list."""
    require_work(request)
    card = _with_signer_overrides(_card_or_404(shipment_id), overrides)
    return {
        kind: {"ready": attempt["ready"], "detail": attempt["detail"]}
        for kind, attempt in (
            (kind, _document_attempt(card, kind)) for kind in ("pe1", "ezz", "etrn")
        )
    }


@app.post("/shipments/{shipment_id}/documents/archive")
def document_archive(
    shipment_id: str,
    request: Request,
    overrides: SignerOverrides | None = Body(default=None),
):
    """Zip of the XML files that pass. A note lists the ones that do not."""
    require_work(request)
    card = _with_signer_overrides(_card_or_404(shipment_id), overrides)
    titles = {
        "pe1": "ПЭ — поручение экспедитору",
        "ezz": "ЭЗЗ — электронный заказ (заявка) на перевозку",
        "etrn": "ЭТрН — транспортная накладная (титул грузоотправителя)",
    }
    ready = []
    notes = []
    for kind, title in titles.items():
        attempt = _document_attempt(card, kind)
        if attempt["ready"]:
            ready.append((attempt["filename"], attempt["xml"].encode(attempt["encoding"])))
        else:
            notes.append(f"{title}\n{attempt['detail']}")
    if not ready:
        raise HTTPException(status_code=400, detail="\n\n".join(notes))
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, payload in ready:
            archive.writestr(name, payload)
        if notes:
            archive.writestr("чего-не-хватает.txt", "\n\n".join(notes).encode("utf-8"))
    filename = f"dokumenty-{shipment_id}.zip"
    return Response(
        content=buffer.getvalue(),
        media_type="application/zip",
        headers={"Content-Disposition": _content_disposition(filename)},
    )


@app.post("/shipments/{shipment_id}/documents/pe1")
def generate_pe1_document(
    shipment_id: str,
    request: Request,
    expeditor_box_id: str = "",
    client_box_id: str = "",
    overrides: SignerOverrides | None = Body(default=None),
):
    require_work(request)
    card = _with_signer_overrides(_card_or_404(shipment_id), overrides)
    xml, encoding = _checked_document(
        card, "pe1", expeditor_box_id=expeditor_box_id, client_box_id=client_box_id
    )
    return _xml_response(xml, _fns_filename(xml, f"PE1_{shipment_id}.xml"), encoding, "pe1")


@app.post("/shipments/{shipment_id}/documents/ezz")
def generate_ezz_document(
    shipment_id: str,
    request: Request,
    carrier_box_id: str = "",
    overrides: SignerOverrides | None = Body(default=None),
):
    require_work(request)
    card = _with_signer_overrides(_card_or_404(shipment_id), overrides)
    xml, encoding = _checked_document(card, "ezz", carrier_box_id=carrier_box_id)
    return _xml_response(xml, _fns_filename(xml, f"EZZ_{shipment_id}.xml"), encoding, "ezz")


@app.post("/shipments/{shipment_id}/documents/etrn")
def generate_etrn_document(
    shipment_id: str,
    request: Request,
    carrier_box_id: str = "",
    consignee_box_id: str = "",
    overrides: SignerOverrides | None = Body(default=None),
):
    require_work(request)
    card = _with_signer_overrides(_card_or_404(shipment_id), overrides)
    xml, encoding = _checked_document(
        card, "etrn", carrier_box_id=carrier_box_id, consignee_box_id=consignee_box_id
    )
    return _xml_response(xml, _fns_filename(xml, f"ETRN_{shipment_id}.xml"), encoding, "etrn")


from .directory import router as directory_router
from .intake import router as intake_router
from .client import router as client_router
from .feedback import router as feedback_router

app.include_router(intake_router)
app.include_router(directory_router)
app.include_router(client_router)
app.include_router(feedback_router)
