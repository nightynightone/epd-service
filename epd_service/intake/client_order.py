"""Client order workbook: a readable sheet plus an EPD-SHEET v1 data sheet.

The forwarder comes from the company profile when one is configured.
Tax ids and ЭДО identifiers are copied from that profile, the matching
directory row, or what the client typed. This module does not invent them.
"""

from __future__ import annotations

import io
import re
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from ..adapters.epd_sheet import (
    DATE_KEYS,
    INTEGER_KEYS,
    KEY_LABELS,
    KNOWN_KEYS,
    NUMERIC_KEYS,
    SCHEMA_PREFIX,
    describe_key,
    document_check_keys,
    possible_check_keys,
    TIME_KEYS,
)
from ..company import party_from_profile
from .common import digits, fold, needs_ip_confirm, parse_iso_date
from .directory import load_directory

TEMPLATE_VERSION = "client-order"
SCHEMA_VALUE = f"{SCHEMA_PREFIX} v1"
SAMPLE_BANNER = (
    "ОБРАЗЕЦ. Не отправляйте этот файл. Подставьте свои реквизиты и данные рейса. "
    "ИНН и КПП в образце — слово «ПРИМЕР», это не настоящие номера."
)

PUBLIC_FORWARDER_FIELDS = ("name", "inn", "kpp", "address", "edo_id")

_PARTY_ROLES = ("client", "shipper", "consignee", "forwarder")
_PARTY_FIELDS = (
    "type",
    "name",
    "inn",
    "kpp",
    "ogrn",
    "address",
    "index",
    "phone",
    "email",
    "contact_person",
    "edo_id",
    "signatory_fio",
    "signatory_position",
    "signatory_basis",
)
_DIRECTORY_FIELDS = (
    "type",
    "name",
    "inn",
    "kpp",
    "ogrn",
    "address",
    "index",
    "phone",
    "email",
    "contact_person",
    "edo_id",
    "signatory_position",
    "signatory_basis",
)
_KPP_ROLES = ("client", "shipper", "consignee", "forwarder")
_PARTY_SHOW = (
    "name",
    "inn",
    "kpp",
    "ogrn",
    "address",
    "index",
    "phone",
    "email",
    "contact_person",
    "edo_id",
)

_TITLE_FONT = Font(name="Calibri", size=16, bold=True, color="1F4E79")
_SECTION_FONT = Font(name="Calibri", size=12, bold=True, color="1F4E79")
_LABEL_FONT = Font(name="Calibri", size=11, color="595959")
_VALUE_FONT = Font(name="Calibri", size=11)
_BANNER_FONT = Font(name="Calibri", size=13, bold=True, color="9B1C1C")
_BANNER_FILL = PatternFill("solid", fgColor="FDECEA")
_SECTION_FILL = PatternFill("solid", fgColor="E8EEF7")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_HEADER_FILL = PatternFill("solid", fgColor="2F5496")
_WRAP = Alignment(wrap_text=True, vertical="center")


def forwarder_party(directory: dict | None = None) -> dict:
    """Legal requisites from the company profile. Empty when it is not set."""
    directory = directory if directory is not None else load_directory()
    return _copy_party(party_from_profile(directory.get("counterparties") or []))


def _merge_defaults(order: dict, saved: dict | None) -> None:
    """Write company defaults into empty order fields. ``saved`` is already loaded."""
    if not saved:
        return
    from ..defaults import apply_to_values, rules_enabled

    base = sheet_values(order)
    filled = apply_to_values(base, saved, vehicle_rules=rules_enabled(saved))
    parties = order.setdefault("parties", {})
    shipment = dict(order.get("shipment") or {})
    for key, value in filled.items():
        if not _filled(value) or _filled(base.get(key)):
            continue
        role, _, field = key.partition(".")
        if role in _PARTY_ROLES and field in _PARTY_FIELDS:
            record = parties.setdefault(role, {})
            if not _filled(record.get(field)):
                record[field] = value
            continue
        if key in KNOWN_KEYS:
            shipment[key] = value
    order["shipment"] = shipment


def public_order(
    payload: dict | None,
    directory: dict | None = None,
    *,
    use_profile: bool = True,
    use_defaults: bool | None = None,
    public_profile: bool = False,
) -> dict:
    """Parsed or edited order with the applicable company requisites.

    Saved company defaults are applied only when ``use_defaults`` is true.
    Public requests use only the published forwarder fields.
    """
    if (use_profile or public_profile) and directory is None:
        directory = load_directory()
    order = apply_forwarder(normalize_order(payload), directory, use_profile=use_profile, public_profile=public_profile)
    if use_defaults is None:
        use_defaults = use_profile
    if use_defaults:
        from ..defaults import load_company_defaults

        _merge_defaults(order, load_company_defaults())
    order["missing"] = {
        "pe1": {
            "title": "Поручение экспедитору (ПЭ)",
            "fields": missing_for_document(order, "pe1"),
        },
        "ezz": {
            "title": "Заказ и заявка (ЭЗЗ)",
            "fields": missing_for_document(order, "ezz"),
        },
        "etrn": {
            "title": "Транспортная накладная (ЭТрН)",
            "fields": missing_for_document(order, "etrn"),
        },
    }
    forwarder = order["parties"]["forwarder"]
    order["forwarder_locked"] = bool(use_profile and forwarder_party(directory))
    if (forwarder.get("name") or forwarder.get("inn")) and not forwarder.get("edo_id"):
        note = (
            "У экспедитора нет идентификатора ЭДО. "
            "Черновик XML можно скачать: сегмент получателя в имени файла останется пустым. "
            "В Контуре проверьте отправителя и получателя перед подписью."
        )
        if note not in order["warnings"]:
            order["warnings"].append(note)
    return order


def normalize_order(payload: dict | None) -> dict:
    payload = payload or {}
    incoming = payload.get("parties") or {}
    parties = {}
    for role in _PARTY_ROLES:
        raw = incoming.get(role) or {}
        party = {}
        if isinstance(raw, dict):
            for field in _PARTY_FIELDS:
                text = _text(raw.get(field))
                if text:
                    party[field] = text
        parties[role] = party
    shipment = {}
    for key, value in (payload.get("shipment") or {}).items():
        if key not in KNOWN_KEYS or not _filled(value):
            continue
        if isinstance(value, str):
            text = value.strip()
            if text:
                shipment[key] = text
        else:
            shipment[key] = value
    warnings = []
    for item in payload.get("warnings") or []:
        text = _text(item)
        if text and text not in warnings:
            warnings.append(text)
    return {
        "warnings": warnings,
        "order_number": _text(payload.get("order_number")),
        "order_date": _text(payload.get("order_date")),
        "parties": parties,
        "shipment": shipment,
    }


def apply_forwarder(
    order: dict, directory: dict | None = None, *, use_profile: bool = True, public_profile: bool = False
) -> dict:
    """Use the company profile as the forwarder. Leave a typed forwarder when there is no profile."""
    parties = dict(order.get("parties") or {})
    incoming = dict(parties.get("forwarder") or {})
    warnings = list(order.get("warnings") or [])
    if not (use_profile or public_profile):
        parties["forwarder"] = incoming
    else:
        directory = directory if directory is not None else load_directory()
        found = forwarder_party(directory)
        if public_profile:
            found = {key: found[key] for key in PUBLIC_FORWARDER_FIELDS if found.get(key)}
        if found.get("name") or found.get("inn"):
            incoming_inn = digits(incoming.get("inn"))
            found_inn = digits(found.get("inn"))
            incoming_name = fold(incoming.get("name"))
            found_name = fold(found.get("name"))
            replaced = bool(incoming_inn and found_inn and incoming_inn != found_inn)
            replaced = replaced or bool(incoming_name and found_name and incoming_name != found_name)
            if replaced:
                message = "Экспедитор из текста заменён на экспедитора из профиля компании."
                if message not in warnings:
                    warnings.append(message)
            same_party = bool(incoming_inn and incoming_inn == found_inn) or (
                not (incoming_inn and found_inn) and bool(incoming_name and incoming_name == found_name)
            )
            if same_party:
                if public_profile:
                    found = {**incoming, **found}
                else:
                    for key in PUBLIC_FORWARDER_FIELDS:
                        if not found.get(key) and incoming.get(key):
                            found[key] = incoming[key]
                    for key in ("edo_id", "signatory_fio", "signatory_position", "signatory_basis"):
                        if incoming.get(key):
                            found[key] = incoming[key]
            parties["forwarder"] = found
        else:
            if not incoming.get("name") and not incoming.get("inn"):
                message = "Профиль компании не задан: реквизиты экспедитора не подставлены."
                if message not in warnings:
                    warnings.append(message)
            parties["forwarder"] = incoming
    updated = dict(order)
    updated["parties"] = parties
    updated["warnings"] = warnings
    return updated


def missing_for_document(order: dict, document: str) -> list[dict]:
    if document == "pe1":
        return missing_fields(order)
    values = sheet_values(order)
    missing = []
    for key in document_check_keys(document, values):
        if not _filled(values.get(key)):
            missing.append(describe_key(key))
    return missing


def missing_fields(order: dict) -> list[dict]:
    values = sheet_values(order)
    missing = []
    for key in document_check_keys("pe1", values):
        if not _filled(values.get(key)):
            missing.append(describe_key(key))
    for role in _KPP_ROLES:
        if not _kpp_required(order, role):
            continue
        key = f"{role}.kpp"
        if not _filled(values.get(key)):
            missing.append(describe_key(key))
    for role in _PARTY_ROLES:
        party = (order.get("parties") or {}).get(role) or {}
        if needs_ip_confirm(party.get("name") or "", party.get("inn") or "", party.get("type") or ""):
            key = f"{role}.type"
            missing.append(describe_key(key, {key: "Тип"}))
    return missing


def sheet_values(order: dict) -> dict:
    values = {
        "meta.schema": SCHEMA_VALUE,
        "meta.template_version": TEMPLATE_VERSION,
    }
    number = _text(order.get("order_number"))
    if number:
        values["doc.number"] = number
    doc_date = _text(order.get("order_date"))
    if doc_date:
        values["doc.date"] = doc_date
    for role in _PARTY_ROLES:
        party = (order.get("parties") or {}).get(role) or {}
        for field in _PARTY_FIELDS:
            key = f"{role}.{field}"
            if key in KNOWN_KEYS and _filled(party.get(field)):
                values[key] = party[field]
    for key, value in (order.get("shipment") or {}).items():
        if key in KNOWN_KEYS and _filled(value):
            values[key] = value
    return values


def workbook_bytes(payload: dict | None, *, sample: bool = False, use_profile: bool = True) -> bytes:
    order = normalize_order(payload)
    if not sample and use_profile:
        order = apply_forwarder(order, use_profile=True)
    values = sheet_values(order)
    workbook = Workbook()
    human = workbook.active
    human.title = "Заявка"
    data = workbook.create_sheet("ДАННЫЕ")
    _write_human(human, order, values, sample=sample)
    _write_data(data, values, sample=sample)
    workbook.properties.title = "Заявка экспедитору"
    workbook.properties.creator = "epd-service"
    buffer = io.BytesIO()
    workbook.save(buffer)
    workbook.close()
    return buffer.getvalue()


def blank_workbook_bytes() -> bytes:
    """A single editable EPD-SHEET with the fields required for ПЭ."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "ДАННЫЕ"
    keys = dict.fromkeys((
        *(key for _, group in _HUMAN_GROUPS for key in group),
        *possible_check_keys("pe1"),
        "client.signatory_fio", "client.signatory_position", "client.signatory_basis",
    ), "")
    values = {"meta.schema": SCHEMA_VALUE, "meta.template_version": TEMPLATE_VERSION, **keys}
    _write_data(sheet, values, sample=False, blank=True)
    buffer = io.BytesIO()
    workbook.save(buffer)
    workbook.close()
    return buffer.getvalue()


def sample_order() -> dict:
    """Filled example. Tax-id cells say ПРИМЕР so they cannot be mistaken for real ones."""

    def party(name: str, address: str) -> dict:
        return {
            "name": f"{name} (образец, не отправлять)",
            "inn": "ПРИМЕР",
            "kpp": "ПРИМЕР",
            "address": address,
            "phone": "+7 000 000-00-00",
            "email": "primer@example.com",
            "contact_person": "Иван Примеров (образец)",
            "signatory_fio": "Иван Примеров (образец)",
        }

    return {
        "order_number": "ОБРАЗЕЦ-000",
        "order_date": "2026-01-01",
        "parties": {
            "client": party("ООО «Пример»", "000000, г. Примерск, ул. Образцовая, д. 1"),
            "shipper": party("ООО «Пример-отправитель»", "000000, г. Примерск, склад, ул. Образцовая, д. 1"),
            "consignee": party("ООО «Пример-получатель»", "000000, г. Образцов, ул. Учебная, д. 2"),
            "forwarder": party("ООО «Пример-экспедитор»", "000000, г. Примерск, ул. Образцовая, д. 2"),
        },
        "shipment": {
            "doc.route": "Примерск — Образцов (образец)",
            "load.address": "г. Примерск, ул. Образцовая, д. 1, склад (образец)",
            "load.date_from": "2026-01-01",
            "load.time_from": "09:00",
            "load.time_to": "12:00",
            "unload.address": "г. Образцов, ул. Учебная, д. 2 (образец)",
            "unload.date_from": "2026-01-02",
            "unload.time_from": "10:00",
            "unload.time_to": "16:00",
            "cargo.name": "Образец груза (не настоящий)",
            "cargo.weight_gross_kg": 100,
            "cargo.weight_net_kg": 80,
            "contract.number": "ОБРАЗЕЦ-ТЭО",
            "contract.date": "2026-01-01",
            "cargo.volume_m3": 1,
            "cargo.places": 1,
            "cargo.packaging": "коробка (образец)",
            "cargo.dimensions": "100×80×60 см (образец)",
            "cargo.special_conditions": "Образец: особых условий нет",
        },
    }


def excel_filename(number: str) -> str:
    cleaned = re.sub(r"[^\w\-]+", "-", number or "", flags=re.UNICODE).strip("-")
    if cleaned:
        return f"Заявка-{cleaned}.xlsx"
    return "Заявка.xlsx"


def xml_filename(number: str) -> str:
    cleaned = re.sub(r"[^\w\-]+", "-", number or "", flags=re.UNICODE).strip("-")
    if cleaned:
        return f"Черновик-ПЭ-{cleaned}.xml"
    return "Черновик-ПЭ.xml"


def _copy_party(record: dict) -> dict:
    if not record:
        return {}
    party = {}
    for field in _DIRECTORY_FIELDS:
        text = _text(record.get(field))
        if text:
            party[field] = text
    signer = _text(record.get("signatory_fio")) or _text(record.get("signatory_short"))
    if signer:
        party["signatory_fio"] = signer
    if not party.get("name"):
        short = _text(record.get("short_name"))
        if short:
            party["name"] = short
    return party


def _kpp_required(order: dict, role: str) -> bool:
    party = (order.get("parties") or {}).get(role) or {}
    kind = fold(party.get("type"))
    if kind in {"ип", "фл"}:
        return False
    if needs_ip_confirm(party.get("name") or "", party.get("inn") or "", party.get("type") or ""):
        return False
    inn = digits(party.get("inn"))
    if len(inn) != 10 and not _filled(party.get("name")):
        return False
    return True


def _party_keys(role: str) -> tuple[str, ...]:
    return tuple(f"{role}.{suffix}" for suffix in _PARTY_SHOW)


_HUMAN_GROUPS = (
    ("Документ", ("doc.number", "doc.date", "doc.route", "contract.number", "contract.date")),
    ("Заказчик", _party_keys("client")),
    ("Грузоотправитель", _party_keys("shipper")),
    ("Грузополучатель", _party_keys("consignee")),
    (
        "Экспедитор",
        _party_keys("forwarder") + ("forwarder.signatory_fio", "forwarder.signatory_position"),
    ),
    ("Погрузка", ("load.address", "load.date_from", "load.time_from", "load.time_to")),
    ("Выгрузка", ("unload.address", "unload.date_from", "unload.time_from", "unload.time_to")),
    (
        "Груз",
        (
            "cargo.name",
            "cargo.weight_gross_kg",
            "cargo.weight_net_kg",
            "cargo.volume_m3",
            "cargo.places",
            "cargo.packaging",
            "cargo.dimensions",
            "cargo.special_conditions",
        ),
    ),
)


def _write_human(sheet, order: dict, values: dict, *, sample: bool) -> None:
    sheet.sheet_view.showGridLines = False
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.horizontalCentered = True
    sheet.page_margins.left = 0.5
    sheet.page_margins.right = 0.5
    sheet.column_dimensions["A"].width = 38
    sheet.column_dimensions["B"].width = 78
    if sample:
        sheet.merge_cells("A1:B1")
        banner = sheet.cell(1, 1, SAMPLE_BANNER)
        banner.font = _BANNER_FONT
        banner.fill = _BANNER_FILL
        banner.alignment = _WRAP
        sheet.row_dimensions[1].height = 48
        row = 3
    else:
        sheet.cell(1, 1, "Заявка экспедитору").font = _TITLE_FONT
        name = ((order.get("parties") or {}).get("forwarder") or {}).get("name") or ""
        who = f"экспедитору {name}" if name else "экспедитору"
        sheet.merge_cells("A2:B2")
        note = sheet.cell(
            2,
            1,
            f"Отправьте этот файл {who}. "
            "Лист «Заявка» для чтения, лист «ДАННЫЕ» нужен программе экспедитора — не удаляйте его.",
        )
        note.alignment = _WRAP
        sheet.row_dimensions[2].height = 36
        row = 4

    shown = set()
    for title, keys in _HUMAN_GROUPS:
        row = _section(sheet, row, title)
        for key in keys:
            shown.add(key)
            row = _pair(sheet, row, _short_label(key), _display(key, values.get(key)))
        row += 1

    extras = [
        key
        for key, value in values.items()
        if key not in shown and not str(key).startswith("meta.") and _filled(value)
    ]
    if extras:
        row = _section(sheet, row, "Ещё из текста")
        for key in extras:
            row = _pair(sheet, row, _short_label(key), _display(key, values.get(key)))


def _write_data(sheet, values: dict, *, sample: bool, blank: bool = False) -> None:
    headers = ("Ключ", "Поле", "Значение", "Подсказка")
    for column, header in enumerate(headers, start=1):
        cell = sheet.cell(1, column, header)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
    widths = (34, 42, 72, 42)
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.auto_filter.ref = "A1:D1"
    sheet.freeze_panes = "A2"
    sheet.row_dimensions[1].height = 22

    ordered = ["meta.schema", "meta.template_version"]
    for _, keys in _HUMAN_GROUPS:
        for key in keys:
            if key not in ordered:
                ordered.append(key)
    for key in sorted(values):
        if key not in ordered:
            ordered.append(key)

    row = 2
    for key in ordered:
        if key not in values or (not blank and not _filled(values[key])):
            continue
        sheet.cell(row, 1, key).font = _LABEL_FONT
        sheet.cell(row, 2, KEY_LABELS.get(key, "")).font = _LABEL_FONT
        if _filled(values[key]):
            _write_value(sheet, row, key, values[key])
        else:
            cell = sheet.cell(row, 3)
            if key in DATE_KEYS:
                cell.number_format = "DD.MM.YYYY"
            elif key not in NUMERIC_KEYS:
                cell.number_format = "@"
        if key == "meta.schema":
            hint = "Не удаляйте эту строку."
            if sample:
                hint = "ОБРАЗЕЦ. " + hint
            sheet.cell(row, 4, hint).font = _LABEL_FONT
        row += 1
    sheet.auto_filter.ref = f"A1:D{max(row - 1, 1)}"


def _write_value(sheet, row: int, key: str, value) -> None:
    cell = sheet.cell(row, 3)
    cell.alignment = _WRAP
    cell.font = _VALUE_FONT
    if key in DATE_KEYS:
        written = _as_date(value)
        cell.value = written
        if isinstance(written, date):
            cell.number_format = "DD.MM.YYYY"
        return
    if key in TIME_KEYS:
        cell.value = _as_time(value)
        cell.number_format = "@"
        return
    if key in NUMERIC_KEYS:
        cell.value = _as_number(key, value)
        return
    if key in _text_keys() or str(key).endswith((".phone", ".edo_id", ".email", ".inn", ".kpp", ".ogrn")):
        cell.value = _text(value)
        cell.number_format = "@"
        return
    cell.value = _text(value) if not isinstance(value, (int, float)) else value


def _text_keys() -> set[str]:
    return {
        f"{role}.{field}"
        for role in _PARTY_ROLES
        for field in ("inn", "kpp", "ogrn", "index", "phone", "edo_id", "email")
    }


def _section(sheet, row: int, title: str) -> int:
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    cell = sheet.cell(row, 1, title)
    cell.font = _SECTION_FONT
    cell.fill = _SECTION_FILL
    sheet.row_dimensions[row].height = 22
    return row + 1


def _pair(sheet, row: int, label: str, value: str) -> int:
    label_cell = sheet.cell(row, 1, label)
    label_cell.font = _LABEL_FONT
    label_cell.alignment = Alignment(vertical="top")
    value_cell = sheet.cell(row, 2, value)
    value_cell.font = _VALUE_FONT
    value_cell.alignment = _WRAP
    return row + 1


def _short_label(key: str) -> str:
    label = KEY_LABELS.get(key, key)
    prefix = key.split(".", 1)[0]
    if prefix in _PARTY_ROLES and ": " in label:
        return label.split(": ", 1)[1]
    return label


def _display(key: str, value) -> str:
    if not _filled(value):
        return ""
    if key in DATE_KEYS:
        written = _as_date(value)
        if isinstance(written, date):
            return written.strftime("%d.%m.%Y")
    if key in TIME_KEYS:
        return _as_time(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return str(value)
    return _text(value)


def _as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    parsed = parse_iso_date(value)
    if parsed:
        return parsed
    return _text(value)


def _as_time(value) -> str:
    text = _text(value)
    match = re.fullmatch(r"(\d{1,2}):(\d{2})(?::\d{2})?", text)
    if not match:
        return text
    hours = int(match.group(1))
    minutes = int(match.group(2))
    if hours > 23 or minutes > 59:
        return text
    return f"{hours:02d}:{minutes:02d}"


def _as_number(key: str, value):
    if isinstance(value, bool):
        return _text(value)
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        text = _text(value).replace(" ", "").replace(",", ".")
        try:
            number = float(text)
        except ValueError:
            return _text(value)
    if key in INTEGER_KEYS or number.is_integer():
        return int(number)
    return number


def _filled(value) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def _text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()
