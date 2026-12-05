"""Check generated XML against schema files published by the Federal Tax Service.

Only a file downloaded from nalog.gov.ru is treated as official. A schema
written in this repository is never given that name. When the published file
is not here, the result says so and nothing is validated in its place.
"""

from __future__ import annotations

from pathlib import Path

from lxml import etree

OFFICIAL_DIR = Path(__file__).resolve().parent / "schemas" / "official"

# Names from the orders. ``xx`` in the order is the schema version.
# The ЭЗЗ shipper file below is the one inside the FNS zip
# xsd_fns108_251224.zip on the page of приказ 13.02.2023 № ЕД-7-26/108@.
# The ПЭ and ЭТрН names are the ones the orders publish; those files were
# not on the FNS file path (HTTP 404) and are not in this directory.
OFFICIAL_FILENAMES = {
    "pe1": "ON_POREXPKLT_1_958_05_05_01_01.xsd",
    "ezz": "ON_ZAKZVGO_1_969_01_05_01_01.xsd",
    "etrn": "ON_TRNACLGROT_1_973_01_05_01_01.xsd",
}

_cache: dict[str, etree.XMLSchema] = {}


def official_status(document: str) -> dict:
    filename = OFFICIAL_FILENAMES.get(document, "")
    path = OFFICIAL_DIR / filename if filename else None
    return {
        "document": document,
        "filename": filename,
        "available": bool(path and path.is_file()),
    }


def validate_xml(document: str, xml: str, encoding: str = "utf-8") -> dict:
    status = official_status(document)
    if not status["available"]:
        return {**status, "ok": False, "errors": []}
    schema = _schema(status["filename"])
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    try:
        document_tree = etree.fromstring(xml.encode(encoding), parser)
    except etree.XMLSyntaxError as exc:
        return {**status, "ok": False, "errors": [str(exc)]}
    if schema.validate(document_tree):
        return {**status, "ok": True, "errors": []}
    errors = []
    for entry in schema.error_log:
        text = (entry.message or "").strip()
        if text and text not in errors:
            errors.append(text)
    return {**status, "ok": False, "errors": errors}


def xsd_headers(document: str, xml: str, encoding: str = "utf-8") -> dict:
    """Headers for a download. Raises OfficialSchemaRejected when the file exists and the XML fails it."""
    result = validate_xml(document, xml, encoding)
    if result["available"] and not result["ok"]:
        listed = "; ".join(result["errors"][:6]) or "схема отклонила документ"
        raise OfficialSchemaRejected(
            f"Официальная XSD {result['filename']} отклонила XML: {listed}"
        )
    return {
        "X-Xsd-Validation": "passed" if result["available"] else "unavailable",
        "X-Xsd-File": result["filename"],
    }


class OfficialSchemaRejected(Exception):
    pass


def _schema(filename: str) -> etree.XMLSchema:
    cached = _cache.get(filename)
    if cached is not None:
        return cached
    parser = etree.XMLParser(resolve_entities=False, no_network=True)
    tree = etree.parse(str(OFFICIAL_DIR / filename), parser)
    compiled = etree.XMLSchema(tree)
    _cache[filename] = compiled
    return compiled
