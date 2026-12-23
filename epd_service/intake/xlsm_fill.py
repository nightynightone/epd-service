"""Fill UFZ_2027_universal_v2.xlsm without letting openpyxl rewrite the package.

openpyxl drops drawings and can reshuffle defined names. The template is
copied as a zip; only the cells we own are replaced. Block 2 keeps its
INDEX/MATCH formulas. Cached ``<v>`` values are written so the existing
EPD-SHEET reader (openpyxl ``data_only``) sees the looked-up text without
Excel having to calculate the book.
"""

from __future__ import annotations

import io
import math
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
    ("Договор-заявка ТЭ", "D7"),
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
    ("1. Поручение", "A50"),
    ("1. Поручение", "A51"),
    ("1. Поручение", "A52"),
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
    infos = _remove_sheet(files, infos, "форма ЭПЭ")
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
        _ensure_counterparty_ati_column(files[paths["Контрагенты"]].decode("utf-8")),
        spec.get("parties") or [],
        COUNTERPARTY_COLUMNS,
    ).encode("utf-8")
    files[paths["Водители_и_ТС"]] = _write_drivers_with_vertical_block(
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
    _patch_template_sheets(files, paths)
    _write_sample_literals(files, paths, values, spec.get("parties") or [], spec.get("letter_profile"))
    _write_print_caches(files, paths, layout)
    _fit_carrier_header_rows(files, paths)
    _scrub_texts(files, spec.get("drop_texts") or [])

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for info in infos:
            archive.writestr(info, files[info.filename])
    return buffer.getvalue()


def _remove_sheet(files: dict[str, bytes], infos: list[zipfile.ZipInfo], sheet_name: str) -> list[zipfile.ZipInfo]:
    """Remove a worksheet from the zip package via XML edits (without openpyxl) and shift localSheetId."""
    wb_xml = files["xl/workbook.xml"].decode("utf-8")
    wb_root = ET.fromstring(wb_xml.encode('utf-8'))
    ns = {"s": _MAIN}
    sheets = wb_root.findall(".//s:sheets/s:sheet", ns)
    removed_idx: int | None = None
    removed_rid: str | None = None
    for idx, elem in enumerate(sheets):
        if elem.attrib.get("name") == sheet_name:
            removed_idx = idx
            removed_rid = elem.attrib.get(f"{{{_REL}}}id")
            break
    if removed_idx is None or not removed_rid:
        return infos

    rels_xml = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    rels_root = ET.fromstring(rels_xml.encode('utf-8'))
    target = None
    for rel in rels_root:
        if rel.attrib.get("Id") == removed_rid:
            target = rel.attrib.get("Target")
            break

    drop_paths: set[str] = set()
    if target:
        norm_target = target.lstrip("/")
        if not norm_target.startswith("xl/"):
            norm_target = "xl/" + norm_target
        drop_paths.add(norm_target)
        parent, _, fname = norm_target.rpartition("/")
        rel_part = f"{parent}/_rels/{fname}.rels" if parent else f"_rels/{fname}.rels"
        if rel_part in files:
            drop_paths.add(rel_part)

    # Update xl/workbook.xml: drop <sheet>, shift localSheetId and activeTab
    wb_xml = re.sub(rf'<sheet\b[^>]*\bname="{re.escape(sheet_name)}"[^>]*/>', "", wb_xml, count=1)

    def _shift_defined_name(match: re.Match) -> str:
        tag = match.group(0)
        m_id = re.search(r'\blocalSheetId="(\d+)"', tag)
        if not m_id:
            return tag
        idx_val = int(m_id.group(1))
        if idx_val == removed_idx:
            return ""
        if idx_val > removed_idx:
            return tag[:m_id.start()] + f'localSheetId="{idx_val - 1}"' + tag[m_id.end():]
        return tag

    wb_xml = re.sub(r"<definedName\b[^>]*>.*?</definedName>|<definedName\b[^>]*/>", _shift_defined_name, wb_xml, flags=re.DOTALL)

    def _shift_active_tab(match: re.Match) -> str:
        val = int(match.group(1))
        if val > removed_idx:
            val -= 1
        elif val == removed_idx:
            val = max(0, removed_idx - 1)
        return f'activeTab="{val}"'

    wb_xml = re.sub(r'activeTab="(\d+)"', _shift_active_tab, wb_xml)
    files["xl/workbook.xml"] = wb_xml.encode("utf-8")

    # Update xl/_rels/workbook.xml.rels
    rels_xml = re.sub(rf'<Relationship\b[^>]*\bId="{re.escape(removed_rid)}"[^>]*/>', "", rels_xml, count=1)
    files["xl/_rels/workbook.xml.rels"] = rels_xml.encode("utf-8")

    # Update [Content_Types].xml
    if "[Content_Types].xml" in files and drop_paths:
        ct_xml = files["[Content_Types].xml"].decode("utf-8")
        for p in drop_paths:
            part_name = "/" + p.lstrip("/")
            ct_xml = re.sub(rf'<Override\b[^>]*\bPartName="{re.escape(part_name)}"[^>]*/>', "", ct_xml)
        files["[Content_Types].xml"] = ct_xml.encode("utf-8")

    for p in drop_paths:
        files.pop(p, None)
    return [info for info in infos if info.filename not in drop_paths]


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
    space = ' xml:space="preserve"' if (str(value)[:1].isspace() or str(value)[-1:].isspace() or "\n" in str(value) or "  " in str(value)) else ""
    return f'<c r="{coord}"{style_attr} t="inlineStr"><is><t{space}>{text}</t></is></c>'


def _write_sample_literals(files: dict, paths: dict[str, str], values: dict, parties: list, letter_profile: dict | None = None) -> None:
    """Replace the template's sample company. An unknown value stays blank."""
    forwarder = _find(parties, "short_name", values.get("sel.forwarder")) or {}
    shipper = _find(parties, "short_name", values.get("sel.shipper")) or {}
    carrier = _find(parties, "short_name", values.get("sel.carrier")) or {}
    carrier_signer = format_signatory_line(carrier)
    city = values.get("doc.city") or ""
    insurer = values.get("insurance.insurer") or ""
    forwarder_line = format_forwarder_requisites(forwarder)
    forwarder_short = _format_forwarder_short(forwarder)
    forwarder_for_sign = dict(forwarder)
    if not forwarder_for_sign.get("signatory_position") and values.get("forwarder.signatory_position"):
        forwarder_for_sign["signatory_position"] = str(values["forwarder.signatory_position"]).strip()
    signatory = format_signatory_line(forwarder_for_sign)
    doverennost_signatory = _format_doverennost_signatory(forwarder_for_sign)
    forwarder_ati = str(forwarder.get("ati_code") or values.get("forwarder.ati_code") or "").strip()
    letter_cells = _format_letter_signature(letter_profile, signatory, forwarder.get("phone") or "")
    filled = {
        ("3. Доверенность", "A11"): forwarder_short,
        ("3. Доверенность", "A27"): doverennost_signatory,
        ("3. Доверенность", "D4"): city,
        ("4. ТН стр.1-2", "B13"): format_client_requisites(shipper),
        ("Договор-заявка ТЭ", "B5"): forwarder_line,
        ("Договор-заявка ТЭ", "B7"): forwarder_ati,
        ("Договор-заявка ТЭ", "D7"): carrier.get("ati_code") or "",
        ("Договор-заявка ТЭ", "D4"): city,
        ("Договор-заявка ТЭ", "D43"): carrier_signer,
        ("Договор-заявка ИПК", "B5"): forwarder_line,
        ("Договор-заявка ИПК", "B6"): forwarder_ati,
        ("Договор-заявка ИПК", "D4"): city,
        ("Договор-заявка ИПК", "D42"): carrier_signer,
        ("1. Поручение", "A44"): letter_cells["A44"],
        ("1. Поручение", "A48"): "Спасибо!",
        ("1. Поручение", "A49"): letter_cells["A49"],
        ("1. Поручение", "A50"): letter_cells["A50"],
        ("1. Поручение", "A51"): letter_cells["A51"],
        ("1. Поручение", "A52"): letter_cells["A52"],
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


def _format_letter_signature(profile: dict | None, fallback_signatory: str, fallback_phone: str) -> dict[str, str]:
    """Build accountant letter greeting (A44) and signature (A49-A52) from a user profile."""
    cleaned = {
        key: str((profile or {}).get(key) or "").strip()
        for key in ("greeting_name", "sender_name", "sender_position", "company", "phone", "email")
    }
    if not any(cleaned.values()):
        return {
            "A44": "Добрый день!",
            "A49": "С уважением,",
            "A50": "",
            "A51": fallback_signatory,
            "A52": fallback_phone,
        }
    greeting = f"Добрый день, {cleaned['greeting_name']}!" if cleaned["greeting_name"] else "Добрый день!"
    role_line = ", ".join(part for part in (cleaned["sender_position"], cleaned["company"]) if part)
    name_line = cleaned["sender_name"] or fallback_signatory
    contact_line = ", ".join(part for part in (cleaned["phone"], cleaned["email"]) if part)
    return {
        "A44": greeting,
        "A49": "С уважением,",
        "A50": role_line,
        "A51": name_line,
        "A52": contact_line,
    }


def _format_forwarder_short(forwarder: dict) -> str:
    """Short forwarder line for «3. Доверенность»!A11: Name (ИНН ..., КПП ..., ОГРН ...)."""
    name = str(forwarder.get("name") or "").strip()
    ids = []
    inn = str(forwarder.get("inn") or "").strip()
    kpp = str(forwarder.get("kpp") or "").strip()
    ogrn = str(forwarder.get("ogrn") or "").strip()
    if inn:
        ids.append(f"ИНН {inn}")
    if kpp:
        ids.append(f"КПП {kpp}")
    if ogrn:
        label = "ОГРНИП" if str(forwarder.get("type") or "").upper() == "ИП" or len(ogrn) == 15 else "ОГРН"
        ids.append(f"{label} {ogrn}")
    if name and ids:
        return f"{name} ({', '.join(ids)})"
    return name or ", ".join(ids)


def _format_doverennost_signatory(forwarder: dict) -> str:
    """Align the signature line in «3. Доверенность»!A27 under the signature image anchor."""
    position = str(forwarder.get("signatory_position") or "").strip()
    name = str(forwarder.get("name") or "").strip()
    short = str(forwarder.get("signatory_short") or forwarder.get("signatory_fio") or "").strip()
    left = " ".join(item for item in (position, name) if item)
    if not short:
        return left
    # Proportional width in space-units (Times New Roman 12pt): align underscores under Picture 3.
    visual_width = sum(2.6 if ch.isupper() else (1.0 if ch.isspace() else 2.0) for ch in left)
    pad = max(2, int(round(98 - visual_width)))
    return f"{left}{' ' * pad}_____________  {short}"


_DRIVER_VERTICAL_LABELS = (
    ("key", "Ключ (ФИО + госномер)"),
    ("last_name", "Фамилия"),
    ("first_name", "Имя"),
    ("middle_name", "Отчество"),
    ("phone", "Телефон водителя"),
    ("passport_series", "Паспорт: серия"),
    ("passport_number", "Паспорт: номер"),
    ("passport_issued_by", "Паспорт: кем выдан"),
    ("passport_issued_date", "Паспорт: когда выдан"),
    ("passport_dept_code", "Паспорт: код подразделения"),
    ("license_series", "ВУ: серия"),
    ("license_number", "ВУ: номер"),
    ("license_date", "ВУ: дата выдачи"),
    ("make", "Марка тягача"),
    ("body_type", "Тип кузова"),
    ("plate", "Госномер тягача"),
    ("sts", "СТС тягача"),
    ("ownership", "Тип владения тягача (1–5)"),
    ("capacity_t", "Грузоподъёмность, т"),
    ("volume_m3", "Объём кузова, м³"),
    ("trailer_make", "Марка прицепа"),
    ("trailer_plate", "Госномер прицепа"),
    ("trailer_type", "Тип прицепа"),
    ("trailer_sts", "СТС прицепа"),
    ("trailer_ownership", "Тип владения прицепа (1–5)"),
    ("note", "Откуда данные"),
)


def _write_drivers_with_vertical_block(xml: str, records: list[dict], columns) -> str:
    """Write «Водители_и_ТС» with a vertical input block in AB2:AC27 linked into row 2."""
    label_map = dict(_DRIVER_VERTICAL_LABELS)
    header_style = _style_of(xml, "A1")
    val_style = _style_of(xml, "B2") or _style_of(xml, "A2")
    xml = _upsert_cell_in_row(xml, 1, "AB1", _literal_element("AB1", header_style, "Поле (вертикальный ввод)"))
    xml = _upsert_cell_in_row(xml, 1, "AC1", _literal_element("AC1", header_style, "Значение (рейс)"))

    first = records[0] if records else {}
    fallback_style = _style_of(xml, "W2") or _style_of(xml, "A2")
    for offset, (letter, field) in enumerate(columns):
        vrow = offset + 2
        val = _directory_value(field, first.get(field))
        xml = _upsert_cell_in_row(xml, vrow, f"AB{vrow}", _literal_element(f"AB{vrow}", val_style, label_map.get(field, field)))
        ac_style = (_style_of(xml, f"{letter}2") or val_style) if field in DATE_FIELDS else val_style
        xml = _upsert_cell_in_row(xml, vrow, f"AC{vrow}", _literal_element(f"AC{vrow}", ac_style, val))
        coord = f"{letter}2"
        style = _style_of(xml, coord) or fallback_style
        formula = f'IF(AC{vrow}="","",AC{vrow})'
        xml = _upsert_cell_in_row(xml, 2, coord, _formula_element(coord, style, formula, val))

    for index, record in enumerate(records[1:], start=3):
        fb = _style_of(xml, f"W{index}") or _style_of(xml, f"A{index}")
        for letter, field in columns:
            coord = f"{letter}{index}"
            style = _style_of(xml, coord) or fb
            xml = _upsert_cell_in_row(xml, index, coord, _literal_element(coord, style, _directory_value(field, record.get(field))))

    tail_start = max(3, len(records) + 2)
    xml = _clear_directory_tail(xml, columns, tail_start)
    xml = re.sub(r'(<dimension ref="A1:)Z(\d+"/>)', r'\g<1>AC\2"/>', xml, count=1)
    return xml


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
        fallback_style = _style_of(xml, f"W{index}") or _style_of(xml, f"A{index}")
        for letter, field in columns:
            coord = f"{letter}{index}"
            style = _style_of(xml, coord) or fallback_style
            element = _literal_element(coord, style, _directory_value(field, record.get(field)))
            xml = _upsert_cell_in_row(xml, index, coord, element)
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


def _ensure_counterparty_ati_column(xml: str) -> str:
    """Add column Y («Код АТИ») to «Контрагенты» when the template stops at X."""
    if _cell_xml(xml, "Y1") is None:
        header_style = _style_of(xml, "X1")
        xml = _upsert_cell_in_row(xml, 1, "Y1", _literal_element("Y1", header_style, "Код АТИ"))
    xml = re.sub(r'(<dimension ref="A1:)X(\d+"/>)', r'\g<1>Y\2"/>', xml, count=1)
    return xml


def _upsert_cell_in_row(xml: str, row: int, coord: str, element: str) -> str:
    if _cell_xml(xml, coord) is not None:
        return _replace_cell(xml, coord, element)
    pattern = re.compile(rf'(<row r="{row}"[^>]*>)(.*?)(</row>)', re.DOTALL)
    updated, count = pattern.subn(lambda m: m.group(1) + m.group(2) + element + m.group(3), xml, count=1)
    if count != 1:
        raise ValueError(f"В шаблоне нет строки {row} для ячейки {coord}")
    return updated


def _patch_template_sheets(files: dict, paths: dict[str, str]) -> None:
    """Fix template quirks in memory without re-saving the .xlsm through openpyxl."""
    style_top_wrap: set[str] = set()
    style_numfmt: set[str] = set()

    if "1. Поручение" in paths:
        order_xml = files[paths["1. Поручение"]].decode("utf-8")
        if _cell_xml(order_xml, "A17") is None:
            label_style = _style_of(order_xml, "A16") or _style_of(order_xml, "A15")
            label = _literal_element("A17", label_style, "Адрес погрузки:")
            order_xml = re.sub(r'(<row r="17"[^>]*>)', lambda m: m.group(1) + label, order_xml, count=1)
            files[paths["1. Поручение"]] = order_xml.encode("utf-8")
        for coord in ("A30", "A46"):
            s_idx = _style_of(order_xml, coord)
            if s_idx:
                style_numfmt.add(s_idx)

    if "Договор-заявка ТЭ" in paths:
        tz_xml = files[paths["Договор-заявка ТЭ"]].decode("utf-8")
        if 'ref="B5:B6"' not in tz_xml:
            def _add_merge(match: re.Match) -> str:
                count = int(match.group(1)) + 1
                return f'<mergeCells count="{count}"><mergeCell ref="B5:B6"/>'
            tz_xml = re.sub(r'<mergeCells count="(\d+)">', _add_merge, tz_xml, count=1)
            files[paths["Договор-заявка ТЭ"]] = tz_xml.encode("utf-8")
        for coord in ("B5", "B6", "D5"):
            s_idx = _style_of(tz_xml, coord)
            if s_idx:
                style_top_wrap.add(s_idx)

    if "3. Доверенность" in paths:
        dov_xml = files[paths["3. Доверенность"]].decode("utf-8")
        if 'ref="A11:D11"' not in dov_xml:
            def _add_dov_merge(match: re.Match) -> str:
                count = int(match.group(1)) + 1
                return f'<mergeCells count="{count}"><mergeCell ref="A11:D11"/>'
            dov_xml = re.sub(r'<mergeCells count="(\d+)">', _add_dov_merge, dov_xml, count=1)
        wrap_style = _style_of(dov_xml, "A12")
        a11 = _cell_xml(dov_xml, "A11")
        if wrap_style and a11:
            updated_a11 = re.sub(r'\ss="\d+"', f' s="{wrap_style}"', a11, count=1)
            dov_xml = _replace_cell(dov_xml, "A11", updated_a11)
        files[paths["3. Доверенность"]] = dov_xml.encode("utf-8")

    if "xl/styles.xml" in files and (style_top_wrap or style_numfmt):
        styles_xml = files["xl/styles.xml"].decode("utf-8")
        files["xl/styles.xml"] = _patch_styles_xml(styles_xml, style_top_wrap, style_numfmt).encode("utf-8")


def _patch_styles_xml(styles_xml: str, top_wrap_indices: set[str], numfmt_indices: set[str]) -> str:
    """Update specific cellXfs entries in xl/styles.xml in place."""
    match = re.search(r'(<cellXfs[^>]*>)(.*?)(</cellXfs>)', styles_xml, re.DOTALL)
    if not match:
        return styles_xml
    xf_pattern = re.compile(r'<xf\b[^>]*(?:/>|>.*?</xf>)', re.DOTALL)
    counter = {"i": 0}

    def _rewrite_xf(m: re.Match) -> str:
        idx = str(counter["i"])
        counter["i"] += 1
        tag = m.group(0)
        if idx in top_wrap_indices:
            if "<alignment" in tag:
                tag = re.sub(r'vertical="[^"]*"', 'vertical="top"', tag)
                if 'vertical=' not in tag:
                    tag = tag.replace("<alignment ", '<alignment vertical="top" ', 1)
                tag = re.sub(r'wrapText="[^"]*"', 'wrapText="true"', tag)
                if 'wrapText=' not in tag:
                    tag = tag.replace("<alignment ", '<alignment wrapText="true" ', 1)
            elif tag.endswith("/>"):
                tag = tag[:-2] + ' applyAlignment="1"><alignment vertical="top" wrapText="true"/></xf>'
            else:
                tag = tag.replace("</xf>", '<alignment vertical="top" wrapText="true"/></xf>', 1)
        if idx in numfmt_indices and "applyNumberFormat=" not in tag:
            tag = tag.replace("<xf ", '<xf applyNumberFormat="1" ', 1)
        return tag

    rewritten = xf_pattern.sub(_rewrite_xf, match.group(2))
    return styles_xml[: match.start(2)] + rewritten + styles_xml[match.end(2) :]


def _fit_carrier_header_rows(files: dict, paths: dict[str, str]) -> None:
    """Size rows 5-6 on «Договор-заявка ТЭ» so both B5:B6 and D5:D6 fit without clipping."""
    sheet_name = "Договор-заявка ТЭ"
    if sheet_name not in paths:
        return
    xml = files[paths[sheet_name]].decode("utf-8")
    text_b5 = _cell_plain_text(_cell_xml(xml, "B5") or "")
    text_d5 = _cell_plain_text(_cell_xml(xml, "D5") or "")
    lines = max(_wrapped_lines(text_b5, 45), _wrapped_lines(text_d5, 45))
    total_ht = max(62.25, lines * 15.0 + 6.0)
    if total_ht <= 62.25:
        return
    half = f"{total_ht / 2:.2f}"
    for row in (5, 6):
        xml = _set_row_height(xml, row, half)
    files[paths[sheet_name]] = xml.encode("utf-8")


def _cell_plain_text(cell_xml: str) -> str:
    if not cell_xml:
        return ""
    texts = re.findall(r'<t(?:\s[^>]*)?>(.*?)</t>', cell_xml, re.DOTALL)
    if texts:
        return "".join(texts).replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
    match = re.search(r'<v>(.*?)</v>', cell_xml, re.DOTALL)
    if match:
        return match.group(1).replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
    return ""


def _wrapped_lines(text: str, width: int) -> int:
    if not text:
        return 1
    return sum(max(1, math.ceil(len(part) / width)) for part in text.splitlines())


def _set_row_height(xml: str, row: int, height: str) -> str:
    pattern = re.compile(rf'<row r="{row}"([^>]*)>')

    def _replace(match: re.Match) -> str:
        attrs = match.group(1)
        if re.search(r'\bht="[^"]*"', attrs):
            attrs = re.sub(r'\bht="[^"]*"', f'ht="{height}"', attrs)
        else:
            attrs += f' ht="{height}"'
        if re.search(r'\bcustomHeight="[^"]*"', attrs):
            attrs = re.sub(r'\bcustomHeight="[^"]*"', 'customHeight="1"', attrs)
        else:
            attrs += ' customHeight="1"'
        return f'<row r="{row}"{attrs}>'

    return pattern.sub(_replace, xml, count=1)
