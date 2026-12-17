"""Literals typed over print-sheet formulas.

Тройка edits «1. Поручение» and «Договор-заявка ТЭ» by hand. Those cells are
formulas in the template, so the typed value never reaches «ДАННЫЕ». A cell
that is a formula in the template and a literal in the upload wins, and the
card records «взято с печатного листа».
"""

from __future__ import annotations

import re
from functools import lru_cache

from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.utils import get_column_letter

from ..intake.common import parse_iso_date, parse_schedule, party_from_blob
from ..intake.directory import TEMPLATE_PATH
from .epd_sheet import SheetView
from .excel import _stringify

_DATA_CELL = re.compile(r"ДАННЫЕ!\$?C\$?(\d+)", re.IGNORECASE)
_CONTRACT_LINE = re.compile(
    r"№\s*(\S+)\s+от\s+(\d{1,2}[.]\d{1,2}[.]\d{2,4})",
    re.IGNORECASE,
)
_PLATE = re.compile(r"прицеп\s*[:.]?\s*([^\s)]+)", re.IGNORECASE)
_PASSPORT = re.compile(r"(\d{4})\s+(\d{6})")
_PRINT_SHEETS = ("1. Поручение", "Договор-заявка ТЭ")
# E1 is the order number: the template computes it (=4422447+A1), and
# «ДАННЫЕ»!C14 («doc.number») only points at it.
_ORDER_NUMBER_CELL = ("1. Поручение", "E1")
# Composite formulas. A single ДАННЫЕ cell is mapped automatically.
_SPECIAL = {
    ("1. Поручение", "B4"),
    ("1. Поручение", "B18"),
    ("1. Поручение", "G34"),
    ("1. Поручение", "G35"),
    ("1. Поручение", "G36"),
    ("1. Поручение", "G37"),
}


def apply_printed_literals(path: str, data_sheet: SheetView) -> list[str]:
    """Copy print-sheet literals onto the «ДАННЫЕ» sheet. Returns warnings."""
    if not str(path).lower().endswith((".xlsx", ".xlsm")):
        return []
    formulas, row_to_key, labels = _template_maps()
    uploaded = _literal_cells(path)
    updates: dict[str, object] = {}
    warnings: list[str] = []
    matched = set()
    taken: dict[str, list[str]] = {}
    for sheet_name in _PRINT_SHEETS:
        sheet_formulas = formulas.get(sheet_name, {})
        cells = uploaded.get(sheet_name, {})
        if not _same_form(sheet_formulas, cells) and not _same_labels(
            labels.get(sheet_name, {}), cells
        ):
            continue
        matched.add(sheet_name)
        for coord, formula in sheet_formulas.items():
            value = uploaded.get(sheet_name, {}).get(coord)
            if not _is_literal(value):
                continue
            if (sheet_name, coord) == _ORDER_NUMBER_CELL:
                number = _stringify(value).strip()
                if number:
                    updates["doc.number"] = number
                    taken.setdefault(sheet_name, []).append(coord)
                continue
            if (sheet_name, coord) in _SPECIAL:
                before = len(warnings)
                _special(sheet_name, coord, value, updates, warnings)
                _collect_taken(sheet_name, coord, warnings, before, taken)
                continue
            key = _single_key(formula, row_to_key)
            if not key and len(set(_DATA_CELL.findall(formula))) != 1:
                # A print-only formula, or one that joins several «ДАННЫЕ» cells
                # into a display line. A spreadsheet that saved it as its
                # displayed value is not an edit of one field.
                continue
            if not key:
                warnings.append(
                    f"взято с печатного листа: «{sheet_name}»!{coord} не разобрали, значение не перенесено."
                )
                continue
            if key == "contract.number" and _junk(value):
                warnings.append(
                    f"взято с печатного листа: «{sheet_name}»!{coord} содержит «№/от» без номера, поле оставлено пустым."
                )
                continue
            updates[key] = value
            taken.setdefault(sheet_name, []).append(coord)
    if "Договор-заявка ТЭ" in matched:
        _contract_side(uploaded, updates, warnings, taken)
    summary = _summary(taken)
    if summary:
        warnings.insert(0, summary)
    _write(data_sheet, updates)
    return warnings


def _formula_text(value) -> str | None:
    """The formula of a cell, also when a spreadsheet saved it as an array formula.

    Google Sheets and some converters rewrite every formula as
    ``<f t="array">`` and drop the leading ``=``; openpyxl then returns an
    ``ArrayFormula`` instead of a string.
    """
    if isinstance(value, ArrayFormula):
        return "=" + str(value.text or "").lstrip("=")
    if isinstance(value, str) and value.startswith("="):
        return value
    return None


def _same_form(formulas: dict, cells: dict) -> bool:
    """The print sheet is this template, not another book that reused the title."""
    shared = 0
    for coord, formula in formulas.items():
        value = _formula_text(cells.get(coord))
        if value is not None and _compact(value) == _compact(formula):
            shared += 1
            if shared >= 5:
                return True
    return False


def _same_labels(labels: dict, cells: dict) -> bool:
    """Recognise the template by its captions when the formulas were dropped.

    A spreadsheet may save the book with every formula replaced by its
    displayed value. The captions stay, so enough equal captions mean this is
    the same print form.
    """
    if len(labels) < 5:
        return False
    same = 0
    for coord, label in labels.items():
        value = cells.get(coord)
        if isinstance(value, str) and " ".join(value.split()) == label:
            same += 1
    return same >= 5 and same >= 0.8 * len(labels)


def _compact(formula: str) -> str:
    text = formula.replace("_xlfn.", "").replace("_xlws.", "")
    text = re.sub(r"'([^']+)'!", r"'\1!", text)
    return re.sub(r"\s+", "", text)


def _special(sheet_name: str, coord: str, value, updates: dict, warnings: list[str]) -> None:
    text = _stringify(value)
    note = f"взято с печатного листа: «{sheet_name}»!{coord}"
    if coord == "B4":
        if _contract_phrase(text, updates) or _contract_name_only(text, updates):
            warnings.append(note)
        return
    if coord == "B18":
        _schedule(text, updates, warnings, note)
        return
    if coord == "G34":
        make, body = _make_and_body(text)
        if make:
            updates["vehicle.make"] = make
        if body:
            updates["vehicle.body_type"] = body
        warnings.append(note)
        return
    if coord == "G35":
        plate, trailer = _plates(text)
        if plate:
            updates["vehicle.plate"] = plate
        if trailer:
            updates["trailer.plate"] = trailer
        warnings.append(note)
        return
    if coord == "G36":
        parts = [part for part in text.split() if part]
        if len(parts) >= 2:
            updates["driver.last_name"] = parts[0]
            updates["driver.first_name"] = parts[1]
            if len(parts) > 2:
                updates["driver.middle_name"] = " ".join(parts[2:])
            warnings.append(note)
        else:
            warnings.append(f"{note} — в ФИО водителя меньше двух слов, значение не перенесено.")
        return
    if coord == "G37":
        _passport(text, updates)
        warnings.append(note)


def _collect_taken(sheet_name, coord, warnings, before, taken) -> None:
    """A composite cell counts as taken when its handler added the plain note."""
    added = warnings[before:]
    note = f"взято с печатного листа: «{sheet_name}»!{coord}"
    if any(
        item == note or (item.startswith(note + ":") and "не разобрали" not in item)
        for item in added
    ):
        taken.setdefault(sheet_name, []).append(coord)
    warnings[before:] = [item for item in added if item != note]


def _summary(taken: dict[str, list[str]]) -> str:
    parts = [
        f"«{sheet}»!" + ", ".join(coords)
        for sheet, coords in taken.items()
        if coords
    ]
    if not parts:
        return ""
    return "взято с печатного листа: " + "; ".join(parts)


def _contract_side(uploaded: dict, updates: dict, warnings: list[str], taken: dict) -> None:
    sheet = uploaded.get("Договор-заявка ТЭ", {})
    requisites = sheet.get("D5")
    if _is_literal(requisites):
        blob = party_from_blob(_stringify(requisites))
        if blob.get("name"):
            updates["carrier.name"] = blob["name"]
        if blob.get("inn"):
            updates["carrier.inn"] = blob["inn"]
        if blob.get("kpp"):
            updates["carrier.kpp"] = blob["kpp"]
        if blob.get("phone"):
            updates["carrier.phone"] = blob["phone"]
        taken.setdefault("Договор-заявка ТЭ", []).append("D5")
    code = sheet.get("D7")
    if _is_literal(code):
        text = _stringify(code)
        digits = re.sub(r"\D", "", text)
        if digits and len(digits) >= 10 and text.startswith("+"):
            updates["carrier.phone"] = text
        else:
            updates["carrier.ati_code"] = text
        taken.setdefault("Договор-заявка ТЭ", []).append("D7")


def _schedule(text: str, updates: dict, warnings: list[str], note: str) -> None:
    parsed = parse_schedule(text)
    if parsed.get("date"):
        shown = parse_iso_date(parsed["date"])
        if shown:
            updates["load.date_from"] = shown.strftime("%d.%m.%Y")
    if parsed.get("time_from"):
        updates["load.time_from"] = parsed["time_from"]
    if parsed.get("time_to"):
        updates["load.time_to"] = parsed["time_to"]
    if parsed.get("time_from") or parsed.get("date"):
        warnings.append(note)
        leftover = (parsed.get("note") or "").strip()
        if leftover:
            warnings.append(
                f"{note}: остаток «{leftover}» в окно погрузки не перенесён."
            )
        return
    warnings.append(f"{note}: время «{text}» не разобрали, поле оставлено пустым.")


def _contract_phrase(text: str, updates: dict) -> bool:
    if _junk(text):
        return False
    match = _CONTRACT_LINE.search(text)
    if not match or _junk(match.group(1)):
        return False
    updates["contract.number"] = match.group(1).strip(" .,;")
    updates["contract.date"] = match.group(2)
    name = text[: match.start()].strip(" ,;:")
    if name:
        updates["contract.name"] = name
    return True


def _contract_name_only(text: str, updates: dict) -> bool:
    """«Договор ТЭО №/от»: the number and date sit in C4/D4, the name is still real."""
    name = re.split(r"№", text, maxsplit=1)[0].strip(" ,;:/")
    if not name or _junk(name) or not re.search(r"[А-Яа-яЁё]{3,}", name):
        return False
    updates["contract.name"] = name
    return True


def _make_and_body(text: str) -> tuple[str, str]:
    if "," in text:
        make, body = text.split(",", 1)
        return make.strip(), body.strip()
    if "/" in text:
        make, body = text.split("/", 1)
        return make.strip(), body.strip()
    return text.strip(), ""


def _plates(text: str) -> tuple[str, str]:
    trailer = ""
    match = _PLATE.search(text)
    if match:
        trailer = match.group(1).strip()
        text = text[: match.start()].strip(" (,;")
    plate = text.split()[0] if text.split() else ""
    return plate, trailer


def _passport(text: str, updates: dict) -> None:
    match = _PASSPORT.search(text)
    if match:
        updates["driver.passport_series"] = match.group(1)
        updates["driver.passport_number"] = match.group(2)
    issued = re.search(r"выдан\s+(.+?)(?:\s+\d{1,2}[.]\d{1,2}[.]\d{2,4}|$)", text, re.IGNORECASE)
    if issued and issued.group(1).strip(" ,."):
        updates["driver.passport_issued_by"] = issued.group(1).strip(" ,.")
    when = re.search(r"(\d{1,2}[.]\d{1,2}[.]\d{2,4})", text)
    if when:
        updates["driver.passport_issued_date"] = when.group(1)


def _write(sheet: SheetView, updates: dict) -> None:
    if not updates:
        return
    seen = set()
    for row in sheet.rows:
        if not row:
            continue
        key = str(row[0] or "").strip()
        if key not in updates:
            continue
        while len(row) < 3:
            row.append(None)
        row[2] = updates[key]
        seen.add(key)
    missing = [key for key in updates if key not in seen]
    for key in missing:
        sheet.rows.append([key, key, updates[key]])


def _is_literal(value) -> bool:
    if value is None:
        return False
    if isinstance(value, ArrayFormula):
        return False
    if isinstance(value, str) and (not value.strip() or value.strip().startswith("=")):
        return False
    return True


def _junk(value) -> bool:
    text = re.sub(r"\s+", "", _stringify(value)).casefold()
    return text in {"/от", "№/от", "договортэо№/от"} or text.endswith("№/от")


def _single_key(formula: str, row_to_key: dict[int, str]) -> str | None:
    rows = list(dict.fromkeys(_DATA_CELL.findall(formula or "")))
    if len(rows) != 1:
        return None
    return row_to_key.get(int(rows[0]))


@lru_cache(maxsize=1)
def _template_maps() -> tuple[dict, dict, dict]:
    formulas: dict[str, dict[str, str]] = {name: {} for name in _PRINT_SHEETS}
    labels: dict[str, dict[str, str]] = {name: {} for name in _PRINT_SHEETS}
    row_to_key: dict[int, str] = {}
    if not TEMPLATE_PATH.is_file():
        return formulas, row_to_key, labels
    workbook = load_workbook(TEMPLATE_PATH, data_only=False, read_only=True, keep_vba=True)
    try:
        data = workbook["ДАННЫЕ"] if "ДАННЫЕ" in workbook.sheetnames else None
        if data is not None:
            for index, row in enumerate(data.iter_rows(min_col=1, max_col=1, values_only=True), start=1):
                key = str(row[0] or "").strip()
                if key:
                    row_to_key[index] = key
        for name in _PRINT_SHEETS:
            if name not in workbook.sheetnames:
                continue
            sheet = workbook[name]
            for row in sheet.iter_rows():
                for cell in row:
                    value = cell.value
                    formula = _formula_text(value)
                    if formula is not None:
                        formulas[name][cell.coordinate] = formula
                    elif isinstance(value, str) and len(value.split()) and not value.strip().startswith("="):
                        labels[name][cell.coordinate] = " ".join(value.split())
    finally:
        workbook.close()
    return formulas, row_to_key, labels


def _literal_cells(path: str) -> dict[str, dict[str, object]]:
    found: dict[str, dict[str, object]] = {name: {} for name in _PRINT_SHEETS}
    workbook = load_workbook(path, data_only=False, read_only=True)
    try:
        for name in _PRINT_SHEETS:
            if name not in workbook.sheetnames:
                continue
            sheet = workbook[name]
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    found[name][f"{get_column_letter(cell.column)}{cell.row}"] = cell.value
    finally:
        workbook.close()
    return found
