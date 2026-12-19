"""Fill UFZ_2027_universal_v2.xlsm without letting openpyxl rewrite the package.

openpyxl drops drawings and can reshuffle defined names. The template is
copied as a zip; only the cells we own are replaced. Block 2 keeps its
INDEX/MATCH formulas. Cached ``<v>`` values are written so the existing
EPD-SHEET reader (openpyxl ``data_only``) sees the looked-up text without
Excel having to calculate the book.
"""

from __future__ import annotations

import io
import re
import zipfile
from datetime import date, datetime
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from openpyxl import load_workbook

from .common import (
    format_client_requisites,
    format_forwarder_requisites,
    format_signatory_line,
    parse_iso_date,
)
from .directory import (
    COUNTERPARTY_COLUMNS,
    DATE_FIELDS,
    DRIVER_COLUMNS,
    NUMBER_FIELDS,
    TEMPLATE_PATH,
)
from .sheet_formulas import print_updates

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"

# Trip cells on «ДАННЫЕ». A blank here clears the previous sample trip.
TRIP_LITERAL_KEYS = (
    "sel.client",
    "sel.forwarder",
    "sel.shipper",
    "sel.consignee",
    "sel.carrier",
    "sel.driver",
    "doc.trn_number",
    "doc.route",
    "doc.vehicle_count",
    "driver.waybill",
    "load.address",
    "load.lat",
    "load.lon",
    "load.date_from",
    "load.time_from",
    "load.date_to",
    "load.time_to",
    "pickup.address",
    "pickup.datetime",
    "unload.address",
    "unload.date_from",
    "unload.time_from",
    "unload.time_to",
    "cargo.name",
    "cargo.places",
    "cargo.packaging",
    "cargo.package_code",
    "cargo.weight_gross_kg",
    "cargo.weight_net_kg",
    "cargo.volume_m3",
    "cargo.dimensions",
    "cargo.value_rub",
    "cargo.condition",
    "cargo.documents",
    "cargo.hs_code",
    "cargo.food_flag",
    "cargo.temperature",
    "cargo.seal",
    "cargo.special_conditions",
    "cargo.loading_method",
    "rate.amount",
    "insurance.policy_number",
)
# The template says to type the document date over =TODAY() before XML export.
# The policy date is =C15, so an empty policy would otherwise copy the document date.
LITERAL_FORMULA_KEYS = {"doc.date", "insurance.policy_date"}
OPTIONAL_LITERAL_KEYS = ("rate.vat_percent",)
# Structural marks of the sheet. Every other literal is sample data and is
# cleared unless this trip actually has a value.
_KEEP_TEMPLATE_KEYS = {"meta.schema", "meta.template_version"}
# Print cells that store the sample company as plain text, not as a formula.
_SAMPLE_LITERALS = (
    ("3. Доверенность", "A11"),
    ("3. Доверенность", "A27"),
    ("3. Доверенность", "D4"),
    ("4. ТН стр.1-2", "B13"),
    ("4. ТН стр.1-2", "BF44"),
    ("Договор-заявка ТЭ", "B5"),
    ("Договор-заявка ТЭ", "B6"),
    ("Договор-заявка ТЭ", "B7"),
    ("Договор-заявка ТЭ", "B11"),
    ("Договор-заявка ТЭ", "D4"),
    ("Договор-заявка ТЭ", "D43"),
    ("Договор-заявка ИПК", "B5"),
    ("Договор-заявка ИПК", "B6"),
    ("Договор-заявка ИПК", "D4"),
    ("Договор-заявка ИПК", "D42"),
    ("Заявление", "G2"),
    ("Заявление", "D7"),
    ("Заявление", "J7"),
    ("Заявление", "F65"),
    ("1. Поручение", "A44"),
    ("1. Поручение", "A48"),
    ("1. Поручение", "A49"),
    ("1. Поручение", "A51"),
    ("1. Поручение", "A52"),
    ("форма ЭПЭ", "C19"),
    ("форма ЭПЭ", "C21"),
    ("форма ЭПЭ", "C25"),
    ("форма ЭПЭ", "C31"),
    ("форма ЭПЭ", "E31"),
    ("форма ЭПЭ", "C39"),
    ("2. Эксп.расписка", "B8"),
    ("Договор-заявка ТЭ", "B27"),
    ("Договор-заявка ИПК", "B26"),
)
# Payment clauses in the template end with the sample office «000000, Образцов…».
_PAYMENT_BODY = (
    "({terms}). Не позднее 1 дня после доставки Исполнитель обязуется предоставить "
    "скан копии ТТН и Транспортной накладной с печатью грузо-получателя, и не позднее "
    "15 рабочих дней – оригиналы по почте"
)
_INDEX_RE = re.compile(
    r"INDEX\(\s*(?:'(?P<quoted>[^']+)'|(?P<bare>[^!(]+))!\$(?P<col>[A-Z]+)\$2:\$[A-Z]+\$200\s*,\s*MATCH\(\s*(?P<sel>\$[A-Z]+\$\d+)",
    re.IGNORECASE,
)
_SEL_KEYS = {
    "$C$7": "sel.client",
    "$C$8": "sel.forwarder",
    "$C$9": "sel.shipper",
    "$C$10": "sel.consignee",
    "$C$11": "sel.carrier",
    "$C$12": "sel.driver",
}
_COUNTERPARTY_BY_COL = {letter: field for letter, field in COUNTERPARTY_COLUMNS}
_DRIVER_BY_COL = {letter: field for letter, field in DRIVER_COLUMNS}


def template_path() -> str:
    return str(TEMPLATE_PATH)


def fill_template(spec: dict, template: str | None = None) -> bytes:
    source = template or template_path()
    layout = _layout(source)
    with zipfile.ZipFile(source, "r") as archive:
        files = {name: archive.read(name) for name in archive.namelist()}
        infos = archive.infolist()
    paths = _sheet_paths(files["xl/workbook.xml"], files["xl/_rels/workbook.xml.rels"])
    data_xml = files[paths["ДАННЫЕ"]].decode("utf-8")
    values = dict(spec.get("values") or {})
    for key in TRIP_LITERAL_KEYS:
        values.setdefault(key, "")
    for key in OPTIONAL_LITERAL_KEYS:
        if key in (spec.get("values") or {}):
            values[key] = spec["values"][key]
    for key, meta in layout["keys"].items():
        if key in _KEEP_TEMPLATE_KEYS:
            continue
        if meta["formula"] and key not in LITERAL_FORMULA_KEYS:
            continue
        values.setdefault(key, "")

    trip_literals = {key: value for key, value in (spec.get("trip_literals") or {}).items() if value not in (None, "")}
    values.update(trip_literals)
    for key, raw in list(values.items()):
        meta = layout["keys"].get(key)
        if meta is None:
            continue
        if meta["formula"] and key not in LITERAL_FORMULA_KEYS and key not in trip_literals:
            continue
        data_xml = _replace_cell(
            data_xml,
            meta["coord"],
            _literal_element(meta["coord"], _style_of(data_xml, meta["coord"]), _coerce(key, raw)),
        )

    data_xml = _refresh_formula_caches(
        data_xml, layout, values, spec.get("parties") or [], spec.get("drivers") or [], set(trip_literals)
    )
    files[paths["ДАННЫЕ"]] = data_xml.encode("utf-8")

    files[paths["Контрагенты"]] = _write_directory(
        files[paths["Контрагенты"]].decode("utf-8"),
        spec.get("parties") or [],
        COUNTERPARTY_COLUMNS,
    ).encode("utf-8")
    files[paths["Водители_и_ТС"]] = _write_directory(
        files[paths["Водители_и_ТС"]].decode("utf-8"),
        spec.get("drivers") or [],
        DRIVER_COLUMNS,
    ).encode("utf-8")

    # E1 is =4422447+A1 in the template and caches the sample number 1000006.
    # Titles on the print sheets point at this cell, so it is a literal or blank.
    order_xml = files[paths["1. Поручение"]].decode("utf-8")
    files[paths["1. Поручение"]] = _replace_cell(
        order_xml,
        "E1",
        _literal_element("E1", _style_of(order_xml, "E1"), _coerce("doc.number", values.get("doc.number"))),
    ).encode("utf-8")

    carrier_rate = spec.get("carrier_rate")
    if carrier_rate not in (None, ""):
        sheet_name = "Договор-заявка ТЭ"
        contract_xml = files[paths[sheet_name]].decode("utf-8")
        files[paths[sheet_name]] = _replace_cell(
            contract_xml,
            "A27",
            _literal_element("A27", _style_of(contract_xml, "A27"), _coerce("rate.amount", carrier_rate)),
        ).encode("utf-8")

    # Sample literals first, so formulas that point at them cache the new text.
    _write_sample_literals(files, paths, values, spec.get("parties") or [])
    _write_print_caches(files, paths, layout)
    _scrub_texts(files, spec.get("drop_texts") or [])

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for info in infos:
            archive.writestr(info, files[info.filename])
    return buffer.getvalue()


def _layout(path: str) -> dict:
    workbook = load_workbook(path, data_only=False, read_only=False, keep_vba=True)
    try:
        sheet = workbook["ДАННЫЕ"]
        keys = {}
        for row in range(1, (sheet.max_row or 0) + 1):
            key = sheet.cell(row, 1).value
            if not isinstance(key, str) or "." not in key:
                continue
            cell = sheet.cell(row, 3)
            formula = cell.value if isinstance(cell.value, str) and cell.value.startswith("=") else ""
            keys[key] = {
                "coord": cell.coordinate,
                "style": cell.style_id or "",
                "formula": formula,
                "value": None if formula else cell.value,
            }
        return {"keys": keys}
    finally:
        workbook.close()


def _sheet_paths(workbook_xml: bytes, rels_xml: bytes) -> dict[str, str]:
    workbook = ET.fromstring(workbook_xml)
    rels = ET.fromstring(rels_xml)
    targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
    paths = {}
    for sheet in workbook.findall(f"{{{_MAIN}}}sheets/{{{_MAIN}}}sheet"):
        target = targets[sheet.attrib[f"{{{_REL}}}id"]]
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")
        paths[sheet.attrib["name"]] = target
    return paths


def _refresh_formula_caches(
    xml: str, layout: dict, values: dict, parties: list, drivers: list, literal_keys: set | None = None
) -> str:
    for key, meta in layout["keys"].items():
        formula = meta["formula"]
        if not formula or key in LITERAL_FORMULA_KEYS or key in (literal_keys or set()):
            continue
        cached = _evaluate(formula, values, parties, drivers)
        if cached is _UNSET:
            continue
        xml = _replace_cell(xml, meta["coord"], _formula_with_cache(xml, meta["coord"], cached))
    return xml


class _Unset:
    pass


_UNSET = _Unset()


def _evaluate(formula: str, values: dict, parties: list, drivers: list):
    compact = formula.replace(" ", "")
    if compact in {"='1.Поручение'!E1", "='1. Поручение'!E1"} or "Поручение'!E1" in formula:
        return _coerce("doc.number", values.get("doc.number"))
    if compact in {"=C15", "=C15"}:
        return _coerce("doc.date", values.get("doc.date"))
    if "C46*C181" in compact:
        cargo = values.get("cargo.value_rub")
        percent = values.get("insurance.premium_percent")
        if cargo in (None, "") or percent in (None, ""):
            return ""
        try:
            return float(cargo) * float(percent) / 100
        except (TypeError, ValueError):
            return ""
    match = _INDEX_RE.search(formula)
    if not match:
        return _UNSET
    sheet = match.group("quoted") or match.group("bare")
    column = match.group("col").upper()
    selection = values.get(_SEL_KEYS.get(match.group("sel").upper(), ""), "")
    coerce_text = '&""' in formula or "&\"\"" in formula
    if sheet == "Контрагенты":
        field = _COUNTERPARTY_BY_COL.get(column, "")
        found = _find(parties, "short_name", selection)
    elif sheet == "Водители_и_ТС":
        field = _DRIVER_BY_COL.get(column, "")
        found = _find(drivers, "key", selection)
    else:
        return _UNSET
    raw = found.get(field, "") if found else ""
    if raw in (None, ""):
        return ""
    if field in DATE_FIELDS and not coerce_text:
        return parse_iso_date(raw) or raw
    if field in NUMBER_FIELDS and not coerce_text:
        try:
            number = float(raw)
        except (TypeError, ValueError):
            return str(raw)
        return int(number) if number.is_integer() else number
    return str(raw)


def _find(records: list, field: str, key: str) -> dict | None:
    if key in (None, ""):
        return None
    for record in records:
        if str(record.get(field) or "") == str(key):
            return record
    return None


def _coerce(key: str, value):
    if value in (None, ""):
        return ""
    if key == "doc.number":
        text = str(value).strip()
        if text.isdigit():
            return int(text)
        return text
    if key in {"doc.date", "load.date_from", "load.date_to", "unload.date_from", "contract.date", "insurance.policy_date"} or key in DATE_FIELDS:
        parsed = parse_iso_date(value)
        return parsed or value
    if key in {
        "doc.vehicle_count",
        "cargo.places",
        "cargo.weight_gross_kg",
        "cargo.weight_net_kg",
        "cargo.volume_m3",
        "cargo.value_rub",
        "rate.amount",
        "rate.vat_percent",
        "load.lat",
        "load.lon",
        "insurance.premium_percent",
    }:
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return value
        text = str(value).strip().replace(" ", "").replace(",", ".")
        if not text:
            return ""
        try:
            number = float(text)
        except ValueError:
            return str(value)
        if key in {"doc.vehicle_count", "cargo.places"} or number.is_integer():
            if key in {"cargo.weight_gross_kg", "cargo.volume_m3", "cargo.value_rub", "rate.amount", "rate.vat_percent"} and not float(number).is_integer():
                return number
            if number.is_integer() and key != "cargo.volume_m3":
                return int(number)
            return int(number) if number.is_integer() else number
        return number
    return value


def _literal_element(coord: str, style, value) -> str:
    style_attr = f' s="{style}"' if style not in (None, "", 0) else ""
    if value in (None, ""):
        return f'<c r="{coord}"{style_attr}/>'
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        serial = (value - date(1899, 12, 30)).days
        return f'<c r="{coord}"{style_attr} t="n"><v>{serial}</v></c>'
    if isinstance(value, bool):
        return f'<c r="{coord}"{style_attr} t="b"><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and value.is_integer():
            rendered = str(int(value))
        elif isinstance(value, float):
            rendered = format(value, "f").rstrip("0").rstrip(".")
        else:
            rendered = str(value)
        return f'<c r="{coord}"{style_attr} t="n"><v>{rendered}</v></c>'
    text = escape(str(value))
    space = ' xml:space="preserve"' if (str(value)[:1].isspace() or str(value)[-1:].isspace() or "\n" in str(value)) else ""
    return f'<c r="{coord}"{style_attr} t="inlineStr"><is><t{space}>{text}</t></is></c>'


def _write_sample_literals(files: dict, paths: dict[str, str], values: dict, parties: list) -> None:
    """Replace the template's sample company. An unknown value stays blank."""
    forwarder = _find(parties, "short_name", values.get("sel.forwarder")) or {}
    shipper = _find(parties, "short_name", values.get("sel.shipper")) or {}
    carrier = _find(parties, "short_name", values.get("sel.carrier")) or {}
    carrier_signer = format_signatory_line(carrier)
    city = values.get("doc.city") or ""
    insurer = values.get("insurance.insurer") or ""
    forwarder_line = format_forwarder_requisites(forwarder)
    signatory = format_signatory_line(forwarder)
    filled = {
        ("3. Доверенность", "A11"): forwarder_line,
        ("3. Доверенность", "A27"): signatory,
        ("3. Доверенность", "D4"): city,
        ("4. ТН стр.1-2", "B13"): format_client_requisites(shipper),
        ("Договор-заявка ТЭ", "B5"): forwarder_line,
        ("Договор-заявка ТЭ", "B7"): forwarder.get("ati_code") or "",
        ("Договор-заявка ТЭ", "D4"): city,
        ("Договор-заявка ТЭ", "D43"): carrier_signer,
        ("Договор-заявка ИПК", "B5"): forwarder_line,
        ("Договор-заявка ИПК", "B6"): forwarder.get("ati_code") or "",
        ("Договор-заявка ИПК", "D4"): city,
        ("Договор-заявка ИПК", "D42"): carrier_signer,
        ("1. Поручение", "A44"): "Добрый день!",
        ("1. Поручение", "A48"): "Спасибо!",
        ("1. Поручение", "A49"): "С уважением,",
        ("1. Поручение", "A51"): signatory,
        ("1. Поручение", "A52"): forwarder.get("phone") or "",
        ("Заявление", "G2"): insurer,
        ("Заявление", "D7"): forwarder.get("name") or "",
        ("Заявление", "J7"): forwarder.get("phone") or "",
        ("Заявление", "F65"): forwarder.get("signatory_short") or forwarder.get("signatory_fio") or "",
        ("Договор-заявка ТЭ", "B27"): _payment_clause(values.get("rate.vat_percent"), "до 5 дней", forwarder),
        ("Договор-заявка ИПК", "B26"): _payment_clause(None, "3-5 дней", forwarder, vat_label="без НДС"),
    }
    for sheet, coord in _SAMPLE_LITERALS:
        if sheet not in paths:
            continue
        xml = files[paths[sheet]].decode("utf-8")
        if _cell_xml(xml, coord) is None:
            continue
        value = filled.get((sheet, coord), "")
        files[paths[sheet]] = _replace_cell(
            xml, coord, _literal_element(coord, _style_of(xml, coord), value or "")
        ).encode("utf-8")


def _payment_clause(vat, window: str, forwarder: dict, vat_label: str = "") -> str:
    """Payment terms without the template's sample postal address."""
    if vat_label:
        head = vat_label
    elif vat not in (None, ""):
        head = f"в т.ч. НДС {vat}%"
    else:
        head = "в т.ч. НДС"
    line = f"{head} {_PAYMENT_BODY.format(terms=f'100% оплата {window} по факту выгрузки по сканам ТТН или ТН')}"
    index = str(forwarder.get("index") or "").strip()
    address = str(forwarder.get("address") or "").strip()
    place = ", ".join(part for part in (index, address) if part)
    if place:
        line += " на адрес " + place
        person = str(forwarder.get("signatory_fio") or "").strip()
        if person:
            line += " " + person
    return line


def _write_print_caches(files: dict, paths: dict[str, str], layout: dict) -> None:
    grouped: dict[str, list[tuple[str, str, object]]] = {}
    for (sheet, coord), (formula, value) in print_updates(
        files, paths, layout, _SAMPLE_LITERALS + (("1. Поручение", "E1"),)
    ).items():
        grouped.setdefault(sheet, []).append((coord, formula, value))
    for sheet, cells in grouped.items():
        xml = files[paths[sheet]].decode("utf-8")
        for coord, formula, value in cells:
            xml = _replace_cell(xml, coord, _formula_element(coord, _style_of(xml, coord), formula, value))
        files[paths[sheet]] = xml.encode("utf-8")


def _formula_element(coord: str, style, formula: str, value) -> str:
    style_attr = f' s="{style}"' if style not in (None, "", 0) else ""
    formula_xml = f"<f>{escape(formula)}</f>"
    if value in (None, ""):
        return f'<c r="{coord}"{style_attr} t="str">{formula_xml}<v></v></c>'
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        serial = (value - date(1899, 12, 30)).days
        return f'<c r="{coord}"{style_attr} t="n">{formula_xml}<v>{serial}</v></c>'
    if isinstance(value, bool):
        return f'<c r="{coord}"{style_attr} t="b">{formula_xml}<v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and value.is_integer():
            rendered = str(int(value))
        elif isinstance(value, float):
            rendered = format(value, "f").rstrip("0").rstrip(".")
        else:
            rendered = str(value)
        return f'<c r="{coord}"{style_attr} t="n">{formula_xml}<v>{rendered}</v></c>'
    return f'<c r="{coord}"{style_attr} t="str">{formula_xml}<v>{escape(str(value))}</v></c>'


def _formula_with_cache(xml: str, coord: str, value) -> str:
    element = _cell_xml(xml, coord)
    if element is None or "<f" not in element:
        style = _style_of_element(element or "")
        return _literal_element(coord, style, value)
    formula = re.search(r"<f\b[^>]*>.*?</f>|<f\b[^>]*/>", element, flags=re.DOTALL)
    formula_xml = formula.group(0) if formula else ""
    style = _style_of_element(element)
    style_attr = f' s="{style}"' if style else ""
    if value in (None, ""):
        return f'<c r="{coord}"{style_attr} t="str">{formula_xml}<v></v></c>'
    if isinstance(value, datetime):
        value = value.date()
    if isinstance(value, date):
        serial = (value - date(1899, 12, 30)).days
        return f'<c r="{coord}"{style_attr} t="n">{formula_xml}<v>{serial}</v></c>'
    if isinstance(value, bool):
        return f'<c r="{coord}"{style_attr} t="b">{formula_xml}<v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and value.is_integer():
            rendered = str(int(value))
        elif isinstance(value, float):
            rendered = format(value, "f").rstrip("0").rstrip(".")
        else:
            rendered = str(value)
        return f'<c r="{coord}"{style_attr} t="n">{formula_xml}<v>{rendered}</v></c>'
    return f'<c r="{coord}"{style_attr} t="str">{formula_xml}<v>{escape(str(value))}</v></c>'


def _scrub_texts(files: dict, texts) -> None:
    """Drop leftover directory strings so another person's record cannot ride along in the file."""
    needles = sorted({_xml_text(text) for text in texts if _xml_text(text)}, key=len, reverse=True)
    if not needles:
        return
    for name, data in list(files.items()):
        if not name.endswith(".xml"):
            continue
        try:
            xml = data.decode("utf-8")
        except UnicodeDecodeError:
            continue
        updated = xml
        for needle in needles:
            updated = updated.replace(f">{needle}</t>", "></t>")
            updated = updated.replace(f">{needle}</v>", "></v>")
        if updated != xml:
            files[name] = updated.encode("utf-8")


def _xml_text(value) -> str:
    text = "" if value is None else str(value).strip()
    if len(text) < 4:
        return ""
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _write_directory(xml: str, records: list[dict], columns) -> str:
    for index, record in enumerate(records, start=2):
        for letter, field in columns:
            coord = f"{letter}{index}"
            xml = _replace_cell(xml, coord, _literal_element(coord, _style_of(xml, coord), _directory_value(field, record.get(field))))
    return _clear_directory_tail(xml, columns, len(records) + 2)


def _clear_directory_tail(xml: str, columns, start_row: int) -> str:
    """Blank every leftover directory row so another driver's record cannot leave with this trip."""
    key_letter = columns[0][0]
    row = start_row
    for _ in range(80):
        key_coord = f"{key_letter}{row}"
        key_xml = _cell_xml(xml, key_coord)
        if key_xml is None:
            break
        had_value = _cell_has_value(key_xml)
        for letter, _field in columns:
            coord = f"{letter}{row}"
            if _cell_xml(xml, coord) is None:
                continue
            xml = _replace_cell(xml, coord, _literal_element(coord, _style_of(xml, coord), ""))
        row += 1
        if not had_value:
            break
    return xml


def _cell_has_value(element: str) -> bool:
    match = re.search(r"<v>(.*?)</v>", element, re.DOTALL)
    return bool(match and match.group(1).strip())


def _directory_value(field: str, value):
    if value in (None, ""):
        return ""
    if field in DATE_FIELDS:
        return parse_iso_date(value) or value
    if field in NUMBER_FIELDS:
        try:
            number = float(value)
        except (TypeError, ValueError):
            return value
        return int(number) if number.is_integer() else number
    return value


def _replace_cell(xml: str, coord: str, element: str) -> str:
    pattern = _cell_pattern(coord)
    updated, count = pattern.subn(lambda _match: element, xml, count=1)
    if count != 1:
        raise ValueError(f"В шаблоне нет ячейки {coord}")
    return updated


def _cell_xml(xml: str, coord: str) -> str | None:
    match = _cell_pattern(coord).search(xml)
    return match.group(0) if match else None


def _cell_pattern(coord: str) -> re.Pattern:
    return re.compile(rf'<c r="{re.escape(coord)}"(?:\s[^>]*?)?(?:/>|>.*?</c>)', re.DOTALL)


def _style_of(xml: str, coord: str) -> str:
    element = _cell_xml(xml, coord) or ""
    return _style_of_element(element)


def _style_of_element(element: str) -> str:
    match = re.search(r'\ss="(\d+)"', element)
    return match.group(1) if match else ""
