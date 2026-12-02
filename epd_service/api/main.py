from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.responses import Response, FileResponse
from fastapi.middleware.cors import CORSMiddleware
from ..models.shipment import ShipmentCard
from ..generators.pe1 import generate_pe1
from ..generators.ezz import generate_ezz
from ..generators.etrn import generate_etrn
from ..adapters.excel import excel_to_card
import tempfile
import os

app = FastAPI(
    title="EPD Service",
    description="Сервис подготовки электронных перевозочных документов по правилам ФНС (прототип)",
    version="0.2.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

shipments: dict[str, ShipmentCard] = {}


@app.get("/")
def root():
    return {
        "message": "EPD Service prototype",
        "docs": "/docs",
        "excel": "/excel",
        "documents": ["pe1", "ezz", "etrn"]
    }


@app.get("/excel")
def excel_page():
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


@app.post("/shipments", response_model=dict)
def create_shipment(card: ShipmentCard):
    shipment_id = card.number.replace(" ", "-")
    shipments[shipment_id] = card
    return {"id": shipment_id, "status": "created"}


@app.get("/shipments/{shipment_id}")
def get_shipment(shipment_id: str):
    if shipment_id not in shipments:
        raise HTTPException(status_code=404, detail="Shipment not found")
    return shipments[shipment_id]


@app.post("/shipments/from-excel")
async def create_from_excel(file: UploadFile = File(...)):
    if not file.filename.endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Нужен файл .xlsx")
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp.write(await file.read())
        tmp_path = tmp.name
    try:
        card = excel_to_card(tmp_path)
        shipment_id = card.number.replace(" ", "-")
        shipments[shipment_id] = card
        return {"id": shipment_id, "status": "created", "number": card.number}
    finally:
        os.unlink(tmp_path)


def _xml_response(xml_content: str, filename: str, encoding: str = "utf-8"):
    return Response(
        content=xml_content.encode(encoding),
        media_type="application/xml",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


@app.post("/shipments/{shipment_id}/documents/pe1")
def generate_pe1_document(
    shipment_id: str,
    expeditor_box_id: str = "2BM-7813242538-781301001-201811270234049747424",
    client_box_id: str = "2BM-PLACEHOLDER-CLIENT"
):
    if shipment_id not in shipments:
        raise HTTPException(status_code=404, detail="Shipment not found")
    xml = generate_pe1(shipments[shipment_id], expeditor_box_id, client_box_id)
    return _xml_response(xml, f"PE1_{shipment_id}.xml", "utf-8")


@app.post("/shipments/{shipment_id}/documents/ezz")
def generate_ezz_document(shipment_id: str, carrier_box_id: str = "2BM-PLACEHOLDER-PEREVOZCHIK"):
    if shipment_id not in shipments:
        raise HTTPException(status_code=404, detail="Shipment not found")
    xml = generate_ezz(shipments[shipment_id], carrier_box_id)
    return _xml_response(xml, f"EZZ_{shipment_id}.xml", "windows-1251")


@app.post("/shipments/{shipment_id}/documents/etrn")
def generate_etrn_document(
    shipment_id: str,
    carrier_box_id: str = "2BM-PLACEHOLDER-PEREVOZCHIK",
    consignee_box_id: str = "2BM-PLACEHOLDER-GP"
):
    if shipment_id not in shipments:
        raise HTTPException(status_code=404, detail="Shipment not found")
    xml = generate_etrn(shipments[shipment_id], carrier_box_id, consignee_box_id)
    return _xml_response(xml, f"ETRN_{shipment_id}.xml", "windows-1251")
