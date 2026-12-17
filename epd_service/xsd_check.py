"""Check generated XML against schema files published by the Federal Tax Service.

Only a file downloaded from nalog.gov.ru is treated as official. A schema
written in this repository is never given that name. When the published file
is not here, the result says so and nothing is validated in its place.
"""

from __future__ import annotations

from pathlib import Path

from lxml import etree

OFFICIAL_DIR = Path(__file__).resolve().parent / "schemas" / "official"

# Names of the files downloaded from nalog.gov.ru. Nothing else is treated
# as an official schema. ЭТрН is the _02 file of 05.02.2025: the FNS archive
# has no _01 file.
OFFICIAL_FILENAMES = {
    "pe1": "ON_POREXPKLT_1_958_05_05_01_01.xsd",
    "ezz": "ON_ZAKZVGO_1_969_01_05_01_01.xsd",
    "etrn": "ON_TRNACLGROT_1_973_01_05_01_02.xsd",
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
    """Headers for a download. Raises OfficialSchemaRejected when the file exists and the XML fails it.

    ПЭ without a client signatory is a draft: an empty ``ФИО`` is the only
    error Контур still accepts. Any other schema error is rejected.
    """
    result = validate_xml(document, xml, encoding)
    if result["available"] and not result["ok"]:
        if document == "pe1" and _only_empty_signer(result["errors"]):
            return {
                "X-Xsd-Validation": "draft: пустой подписант",
                "X-Xsd-File": result["filename"],
            }
        listed = "; ".join(result["errors"][:6]) or "схема отклонила документ"
        raise OfficialSchemaRejected(
            f"Официальная XSD {result['filename']} отклонила XML: {listed}"
        )
    return {
        "X-Xsd-Validation": "passed" if result["available"] else "unavailable",
        "X-Xsd-File": result["filename"],
    }


def _only_empty_signer(errors: list[str]) -> bool:
    if not errors:
        return False
    for error in errors:
        text = error.casefold()
        if "фио" not in text:
            return False
        if "фамил" not in text and "имя" not in text:
            return False
    return True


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
