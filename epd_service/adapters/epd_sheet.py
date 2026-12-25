"""Read an EPD-SHEET v1 workbook into a shipment card.

The sheet is a vertical key-value table, independent of its Russian title
and of row numbers:

* column A — technical key (``doc.number``, ``client.inn``, …)
* column B — label a manager sees
* column C — value
* column D — hint, ignored by the parser

A sheet is detected when column A contains ``meta.schema`` and the value
starts with ``EPD-SHEET``. If that marker is missing, the first sheet whose
column A holds enough known keys is used instead. Anything else falls back
to the older templates in ``excel.py``.
"""

import os
import re
from datetime import date, datetime, time

import openpyxl

from ..models.shipment import CargoItem, Party, ShipmentCard

SCHEMA_PREFIX = "EPD-SHEET"
MIN_EPD_KEYS = 10

PE_REQUIRED_KEYS = (
    "doc.number",
    "doc.date",
    "client.name",
    "client.inn",
    "forwarder.name",
    "forwarder.inn",
    "shipper.name",
    "shipper.inn",
    "consignee.name",
    "consignee.inn",
    "load.address",
    "unload.address",
    "cargo.name",
)

# Required by the published ПЭ tables (ДогТрЭксп, ВесНетто, ФИО подписанта).
# Kept apart from PE_REQUIRED_KEYS so an older sheet still opens.
# Подписант клиента не блокирует ПЭ: без ФИО это черновик с пустым <ФИО/>.
PE_FORMAT_KEYS = (
    "contract.number",
    "contract.date",
    "cargo.weight_net_kg",
)

# Extras on top of the ПЭ list. A sheet can be uploaded for ПЭ while these
# are still empty; ЭЗЗ and ЭТрН then return 400 naming the missing keys.
EZZ_EXTRA_KEYS = (
    "carrier.name",
    "carrier.inn",
    "vehicle.capacity_t",
    "load.date_from",
    "load.time_from",
)
ETRN_EXTRA_KEYS = (
    "carrier.name",
    "carrier.inn",
    "driver.last_name",
    "driver.first_name",
    "driver.phone",
    "vehicle.plate",
    "vehicle.ownership",
    "vehicle.make",
    "load.date_from",
    "load.time_from",
)

# XSD values that used to be written as constants. They are required on the
# branch this service emits, and a constant is not a source.
PE_XSD_KEYS = (
    "load.date_from",
    "cargo.places",
    "cargo.weight_gross_kg",
    "cargo.marking",
    "cargo.origin_country",
    "cargo.origin_country_name",
    "address.country_code",
    "address.country_name",
    "vehicle.kind",
    "contract.name",
    "doc.cargo_docs",
    "roles.notify_on_arrival",
    "cargo.transport_sign",
    "cargo.dangerous",
    "cargo.restricted",
    "cargo.state_system",
    "cargo.has_packaging",
    "cargo.has_hs_code",
    "signer.authority",
)
EZZ_XSD_KEYS = (
    "doc.func",
    "pickup.address",
    "pickup.datetime",
    "cargo.food_flag",
    "cargo.condition",
    "cargo.package_code",
    "cargo.places",
    "cargo.mass_method",
    "cargo.volume_m3",
    "cargo.distributable",
    "cargo.divisible",
    "cargo.weight_gross_kg",
    "cargo.height_m",
    "cargo.length_m",
    "cargo.width_m",
    "cargo.special_conditions",
    "vehicle.body_type",
    "vehicle.volume_m3",
    "address.country_code",
    "shipper.phone",
    "carrier.phone",
    "shipper.signatory_fio",
    "shipper.signatory_position",
    "signer.authority",
)
ETRN_XSD_KEYS = (
    "cargo.condition",
    "cargo.packaging",
    "cargo.package_code",
    "cargo.places",
    "cargo.marking",
    "cargo.mass_method",
    "cargo.weight_gross_kg",
    "cargo.special_conditions",
    "vehicle.body_type",
    "vehicle.volume_m3",
    "address.country_code",
    "roles.redirect_party",
    "roles.go_is_forwarder",
    "roles.loader_same_as_go",
    "roles.owner_same_as_go",
    "load.arrived_at",
    "load.departed_at",
    "doc.operation",
    "doc.fact_title",
    "signer.status",
    "shipper.phone",
    "consignee.phone",
    "carrier.phone",
    "shipper.signatory_fio",
)
LEASE_KEYS = (
    "vehicle.lease_name",
    "vehicle.lease_number",
    "vehicle.lease_date",
)
EZZ_REQUIRED_KEYS = PE_REQUIRED_KEYS + EZZ_EXTRA_KEYS
ETRN_REQUIRED_KEYS = PE_REQUIRED_KEYS + ETRN_EXTRA_KEYS

DOCUMENT_REQUIRED_KEYS = {
    "pe1": PE_REQUIRED_KEYS,
    "ezz": EZZ_REQUIRED_KEYS,
    "etrn": ETRN_REQUIRED_KEYS,
}


def document_check_keys(document: str, values: dict | None = None) -> tuple:
    """Keys the readiness list treats as required for this document.

    The extra tuples are the XSD attributes this service used to fill with a
    constant. ОснАрЛиз is minOccurs 0. It is required only when the ownership
    code is 3, 4 or 5 — the schema's condition for a lease, finance lease or
    gratuitous-use document. Ownership 1 and 2 omit the element.
    """
    required = list(DOCUMENT_REQUIRED_KEYS.get(document, ()))
    if document == "pe1":
        required.extend(PE_FORMAT_KEYS)
        required.extend(PE_XSD_KEYS)
    elif document == "ezz":
        required.extend(EZZ_XSD_KEYS)
    elif document == "etrn":
        required.extend(ETRN_XSD_KEYS)
        ownership = str((values or {}).get("vehicle.ownership") or "").strip()
        if ownership in {"3", "4", "5"}:
            required.extend(LEASE_KEYS)
        flag = str((values or {}).get("roles.go_is_forwarder") or "").strip().casefold()
        if flag not in {"0", "нет", "no"}:
            required.append("client.phone")
    return tuple(dict.fromkeys(required))


def possible_check_keys(document: str) -> tuple:
    """Every key the readiness list can name, including the conditional ones."""
    keys = list(document_check_keys(document, {"vehicle.ownership": "3"}))
    return tuple(dict.fromkeys(keys))

PARTY_PREFIXES = ("client", "forwarder", "shipper", "consignee", "carrier")

_PARTY_FIELDS = {
    "type": "Тип",
    "name": "Наименование",
    "inn": "ИНН",
    "kpp": "КПП",
    "ogrn": "ОГРН / ОГРНИП",
    "address": "Юридический адрес",
    "index": "Индекс",
    "region_code": "Код региона",
    "phone": "Телефон",
    "email": "E-mail",
    "contact_person": "Контактное лицо",
    "edo_id": "ID участника ЭДО",
    "signatory_fio": "Подписант",
    "signatory_position": "Должность подписанта",
    "signatory_basis": "Основание подписанта",
    "ati_code": "Код АТИ",
}
_PARTY_TITLES = {
    "client": "Заказчик",
    "forwarder": "Экспедитор",
    "shipper": "Грузоотправитель",
    "consignee": "Грузополучатель",
    "carrier": "Перевозчик",
}

_OTHER_LABELS = {
    "meta.schema": "Маркер формы",
    "meta.template_version": "Версия шаблона",
    "doc.number": "Номер поручения / заявки",
    "doc.date": "Дата документа",
    "doc.trn_number": "Номер ТрН",
    "doc.func": "ЭЗЗ: Заказ или Заявка",
    "doc.city": "Город составления",
    "doc.route": "Маршрут",
    "doc.vehicle_count": "Количество ТС",
    "contract.name": "Наименование договора",
    "contract.number": "Номер договора ТЭО",
    "contract.date": "Дата договора ТЭО",
    "roles.go_is_forwarder": "Экспедитор — грузоотправитель",
    "roles.loader_same_as_go": "Погрузку делает ГО",
    "roles.owner_same_as_go": "Владелец пункта погрузки = ГО",
    "roles.notify_on_arrival": "Уведомить о прибытии",
    "roles.forwarder_takes_cargo": "Экспедитор принимает груз",
    "roles.redirect_party": "Кто может переадресовать груз",
    "load.address": "Адрес погрузки",
    "load.lat": "Широта пункта погрузки",
    "load.lon": "Долгота пункта погрузки",
    "load.date_from": "Погрузка: дата с",
    "load.time_from": "Погрузка: время с",
    "load.date_to": "Погрузка: дата по",
    "load.time_to": "Погрузка: время по",
    "unload.address": "Адрес выгрузки",
    "unload.date_from": "Выгрузка: дата с",
    "unload.time_from": "Выгрузка: время с",
    "unload.time_to": "Выгрузка: время по",
    "pickup.address": "Пункт подачи ТС",
    "pickup.datetime": "Подача ТС: дата и время",
    "load.arrived_at": "Фактическое прибытие на погрузку",
    "load.departed_at": "Фактическое убытие с погрузки",
    "cargo.name": "Наименование груза",
    "cargo.places": "Количество грузовых мест",
    "cargo.packaging": "Вид упаковки",
    "cargo.package_code": "Код вида тары",
    "cargo.weight_gross_kg": "Масса брутто, кг",
    "cargo.weight_net_kg": "Масса нетто, кг",
    "cargo.volume_m3": "Объём, м³",
    "cargo.dimensions": "Габариты",
    "cargo.value_rub": "Объявленная стоимость, руб",
    "cargo.currency_code": "Код валюты",
    "cargo.origin_country": "Код страны происхождения",
    "cargo.marking": "Маркировка",
    "cargo.condition": "Состояние груза",
    "cargo.temperature": "Температурный режим",
    "cargo.seal": "Пломба",
    "cargo.special_conditions": "Особые условия",
    "cargo.origin_country_name": "Страна происхождения",
    "cargo.dangerous": "Опасный груз",
    "cargo.restricted": "Изъятые или ограниченные вещества",
    "cargo.state_system": "Учет в государственной системе",
    "cargo.has_packaging": "Наличие упаковки",
    "cargo.has_hs_code": "Код ТН ВЭД",
    "cargo.transport_sign": "Признак контейнера",
    "address.country_code": "Код страны адреса",
    "address.country_name": "Страна адреса",
    "doc.cargo_docs": "Документы на груз",
    "doc.operation": "Содержание операции",
    "doc.fact_title": "Наименование по факту хозяйственной жизни",
    "signer.authority": "Полномочия подписанта",
    "signer.status": "Статус подписанта",
    "vehicle.lease_name": "Основание владения: документ",
    "vehicle.lease_number": "Основание владения: номер",
    "vehicle.lease_date": "Основание владения: дата",
    "poa.number": "Доверенность: номер",
    "poa.date": "Доверенность: дата",
    "loader.position": "Должность грузчика",
    "load.basis": "Основание погрузки",
    "load.point_owner": "Владелец пункта погрузки",
    "cargo.loading_method": "Способ погрузки",
    "cargo.documents": "Сопроводительные документы",
    "cargo.hs_code": "Товарный код",
    "cargo.food_flag": "Пищевой груз",
    "cargo.sanitary_notes": "Санитарные указания",
    "cargo.mass_method": "Метод определения массы",
    "cargo.height_m": "Высота грузового места, м",
    "cargo.length_m": "Длина грузового места, м",
    "cargo.width_m": "Ширина грузового места, м",
    "cargo.distributable": "Груз можно распределять",
    "cargo.divisible": "Груз делимый",
    "vehicle.make": "Марка и модель тягача",
    "vehicle.model": "Модель ТС",
    "vehicle.vin": "VIN ТС",
    "vehicle.color": "Цвет ТС",
    "vehicle.body_type": "Тип кузова",
    "vehicle.plate": "Госномер тягача",
    "vehicle.ownership": "Тип владения ТС",
    "vehicle.capacity_t": "Грузоподъёмность, т",
    "vehicle.volume_m3": "Вместимость кузова, м³",
    "vehicle.sts": "СТС",
    "vehicle.kind": "Вид транспорта",
    "trailer.plate": "Госномер прицепа",
    "trailer.type": "Тип прицепа",
    "trailer.ownership": "Тип владения прицепом",
    "driver.last_name": "Водитель: фамилия",
    "driver.first_name": "Водитель: имя",
    "driver.middle_name": "Водитель: отчество",
    "driver.phone": "Водитель: телефон",
    "driver.passport_series": "Паспорт: серия",
    "driver.passport_number": "Паспорт: номер",
    "driver.passport_issued_by": "Паспорт: кем выдан",
    "driver.passport_issued_date": "Паспорт: дата выдачи",
    "driver.license_series": "ВУ: серия",
    "driver.license_number": "ВУ: номер",
    "driver.license_date": "ВУ: дата выдачи",
    "driver.waybill": "Путевой лист",
    "rate.amount": "Ставка за рейс, руб",
    "rate.vat_text": "Условия оплаты / НДС",
    "rate.vat_percent": "НДС, %",
    "insurance.premium_percent": "Страхование, %",
    "insurance.premium_rub": "Страховой взнос, руб",
    "insurance.policy_number": "Номер полиса",
    "insurance.policy_date": "Дата полиса",
    "insurance.insurer": "Страховая компания",
}

KEY_LABELS = dict(_OTHER_LABELS)
for _prefix, _title in _PARTY_TITLES.items():
    for _suffix, _label in _PARTY_FIELDS.items():
        KEY_LABELS[f"{_prefix}.{_suffix}"] = f"{_title}: {_label}"

KNOWN_KEYS = frozenset(KEY_LABELS)

NUMERIC_KEYS = frozenset({
    "cargo.weight_gross_kg",
    "cargo.weight_net_kg",
    "cargo.volume_m3",
    "cargo.value_rub",
    "cargo.places",
    "doc.vehicle_count",
    "rate.amount",
    "rate.vat_percent",
    "insurance.premium_percent",
    "insurance.premium_rub",
    "vehicle.capacity_t",
    "vehicle.volume_m3",
    "load.lat",
    "load.lon",
    "cargo.height_m",
    "cargo.length_m",
    "cargo.width_m",
})
INTEGER_KEYS = frozenset({"cargo.places", "doc.vehicle_count"})
DATE_KEYS = frozenset({
    "doc.date",
    "contract.date",
    "load.date_from",
    "load.date_to",
    "unload.date_from",
    "driver.passport_issued_date",
    "driver.license_date",
    "insurance.policy_date",
    "vehicle.lease_date",
})
TIME_KEYS = frozenset({
    "load.time_from",
    "load.time_to",
    "unload.time_from",
    "unload.time_to",
})
IDENTIFIER_KEYS = frozenset(
    f"{prefix}.{suffix}"
    for prefix in PARTY_PREFIXES
    for suffix in ("inn", "kpp", "ogrn", "index", "region_code")
)
PLATE_KEYS = frozenset({"vehicle.plate", "trailer.plate"})
YES_NO_KEYS = frozenset({
    "roles.go_is_forwarder",
    "roles.notify_on_arrival",
    "roles.forwarder_takes_cargo",
})

_NUMBER_RE = re.compile(r"-?\d[\d\u00a0\s]*(?:[.,]\d+)?")
_EDO_INN_RE = re.compile(r"^2BM-(\d{10}|\d{12})(?:\D|$)", re.IGNORECASE)
_CELL_RE = re.compile(r"^([A-Z]+)(\d+)$")
_INN_10 = (2, 4, 10, 3, 5, 9, 4, 6, 8)
_INN_11 = (7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
_INN_12 = (3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8)


class _Cell:
    __slots__ = ("value",)

    def __init__(self, value):
        self.value = value


class SheetView:
    """The cell API both the legacy parsers and the key-value parser use.

    ``.xls`` (xlrd) and ``.xlsx`` (openpyxl) are copied into the same grid so
    neither parser has to know which engine opened the file.
    """

    def __init__(self, title: str, rows: list):
        self.title = title
        self.rows = rows

    @property
    def max_row(self) -> int:
        return len(self.rows)

    def cell(self, row: int, column: int) -> _Cell:
        if row < 1 or column < 1 or row > len(self.rows):
            return _Cell(None)
        data = self.rows[row - 1]
        if column > len(data):
            return _Cell(None)
        return _Cell(data[column - 1])

    def __getitem__(self, coord: str) -> _Cell:
        match = _CELL_RE.match(str(coord).strip().upper())
        if not match:
            return _Cell(None)
        column = 0
        for char in match.group(1):
            column = column * 26 + (ord(char) - 64)
        return self.cell(int(match.group(2)), column)


def inn_checksum_ok(inn: str) -> bool:
    """Russian INN checksum: 10 digits for a company, 12 for a person."""
    if not inn or not str(inn).isdigit():
        return False
    digits = [int(char) for char in str(inn)]

    def control(coeffs) -> int:
        total = sum(digit * coeff for digit, coeff in zip(digits, coeffs))
        return (total % 11) % 10

    if len(digits) == 10:
        return control(_INN_10) == digits[9]
    if len(digits) == 12:
        return control(_INN_11) == digits[10] and control(_INN_12) == digits[11]
    return False


def load_sheets(path: str) -> list:
    from .excel import ExcelTemplateError

    ext = os.path.splitext(path)[1].lower()
    try:
        if ext == ".xls":
            return _load_xls(path)
        return _load_xlsx(path)
    except ExcelTemplateError:
        raise
    except Exception as exc:
        raise ExcelTemplateError(f"Не удалось прочитать файл Excel: {exc}") from exc


def find_universal_sheet(sheets: list):
    """Return ``(sheet, marker, warnings)`` or ``(None, None, [])``.

    Marker sheets come first, in workbook order. Without a marker, the first
    sheet that carries at least ``MIN_EPD_KEYS`` known keys in column A is
    used, and a warning says the marker was absent.
    """
    marked = []
    for sheet in sheets:
        marker = _schema_marker(sheet)
        if marker:
            marked.append((sheet, marker))
    if marked:
        sheet, marker = marked[0]
        warnings = []
        if len(marked) > 1:
            listed = ", ".join(f"«{item[0].title}»" for item in marked)
            warnings.append(
                f"Несколько листов с маркером EPD-SHEET ({listed}). "
                f"Использован первый: «{sheet.title}»."
            )
        return sheet, marker, warnings

    keyed = [(sheet, _known_key_count(sheet)) for sheet in sheets]
    keyed = [(sheet, count) for sheet, count in keyed if count >= MIN_EPD_KEYS]
    if not keyed:
        return None, None, []
    sheet, count = keyed[0]
    warning = (
        f"Лист «{sheet.title}» без маркера meta.schema распознан как EPD-SHEET v1 "
        f"по ключам в столбце A ({count})."
    )
    return sheet, "EPD-SHEET v1", [warning]


def card_from_universal(
    sheet: SheetView,
    marker: str,
    notes: list,
    *,
    saved: dict | None = None,
    vehicle_rules: bool = False,
) -> ShipmentCard:
    from .excel import ExcelTemplateError

    values, labels = _read_kv(sheet)
    warnings = list(notes or [])
    problems = []
    norm = dict(values)
    _normalize(norm, values, labels, warnings, problems)
    _fill_defaults(norm, values, saved=saved, vehicle_rules=vehicle_rules)
    numbers = _read_numbers(values, labels, problems)
    dates = _read_dates(norm, labels, problems)
    times = _read_times(norm, labels, warnings, _key_cells(sheet))
    pickup = _read_pickup(norm, labels, warnings)
    _check_time_order(dates, times, warnings)

    missing = [key for key in PE_REQUIRED_KEYS if not _is_filled(norm.get(key))]
    if missing or problems:
        raise ExcelTemplateError(_compose_error(missing, labels, problems, warnings))

    card = _build_card(norm, numbers, dates, times, pickup, marker, labels, warnings)
    card.key_cells = _key_cells(sheet)
    # The upload answer lists the warnings, so the defaults note is added here too.
    from ..company_rules import apply_company_rules

    apply_company_rules(card)
    return card


def card_from_mapping(
    values: dict,
    marker: str = "EPD-SHEET v1",
    *,
    saved: dict | None = None,
    vehicle_rules: bool = False,
) -> ShipmentCard:
    """Build a card from the trip projection, including keys the УФЗ sheet has no row for.

    The workbook is still rendered. Keys that are not on the template would be
    dropped by a round-trip through the sheet, so the XML uses this mapping.
    """
    from .excel import ExcelTemplateError

    raw = {
        key: value
        for key, value in (values or {}).items()
        if key in KNOWN_KEYS or str(key).startswith("sel.")
    }
    warnings: list[str] = []
    problems: list[str] = []
    norm = dict(raw)
    labels = dict(KEY_LABELS)
    _normalize(norm, raw, labels, warnings, problems)
    _fill_defaults(norm, raw, saved=saved, vehicle_rules=vehicle_rules)
    numbers = _read_numbers(raw, labels, problems)
    dates = _read_dates(norm, labels, problems)
    times = _read_times(norm, labels, warnings)
    pickup = _read_pickup(norm, labels, warnings)
    if problems:
        raise ExcelTemplateError(_compose_error([], labels, problems, warnings))
    return _build_card(norm, numbers, dates, times, pickup, marker, labels, warnings)


def ensure_document_ready(card: ShipmentCard, document: str) -> None:
    """400-style error when an EPD-SHEET card is missing keys for this document.

    Legacy cards have no ``schema_version`` and are left alone: ПЭ, ЭЗЗ and
    ЭТрН already generate from the older templates.
    """
    from .excel import ExcelTemplateError

    version = (card.schema_version or "").casefold()
    if not version.startswith("epd-sheet"):
        return
    from ..company_rules import apply_company_rules

    apply_company_rules(card)
    required = document_check_keys(document, card.source_keys)
    if not required and document not in DOCUMENT_REQUIRED_KEYS:
        return
    missing = [key for key in required if not (card.source_keys.get(key) or "").strip()]
    confirms = _unconfirmed_ip_keys(card)
    parts = []
    if missing:
        if card.key_cells:
            parts.append(_format_missing_cells(missing, card.key_labels or {}, card.key_cells))
        else:
            parts.append(_format_missing(missing, card.key_labels or {}))
    if confirms:
        rendered = ", ".join(_labeled(key, card.key_labels or {}) for key in confirms)
        parts.append(f"Подтвердите тип, 12 цифр ИНН сами по себе не означают ИП: {rendered}")
    if parts:
        raise ExcelTemplateError(" ".join(parts))


def _load_xlsx(path: str) -> list:
    workbook = openpyxl.load_workbook(path, data_only=True)
    try:
        sheets = []
        for worksheet in workbook.worksheets:
            rows = [list(row) for row in worksheet.iter_rows(values_only=True)]
            sheets.append(SheetView(worksheet.title, rows))
        return sheets
    finally:
        workbook.close()


def _load_xls(path: str) -> list:
    import xlrd
    from xlrd import xldate_as_datetime

    book = xlrd.open_workbook(path)
    sheets = []
    for sheet in book.sheets():
        rows = []
        for row_index in range(sheet.nrows):
            row = []
            for column_index in range(sheet.ncols):
                cell = sheet.cell(row_index, column_index)
                row.append(_xlrd_value(cell, book.datemode, xldate_as_datetime, xlrd))
            rows.append(row)
        sheets.append(SheetView(sheet.name, rows))
    return sheets


def _xlrd_value(cell, datemode, xldate_as_datetime, xlrd):
    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
        return None
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            return xldate_as_datetime(cell.value, datemode)
        except Exception:
            return cell.value
    return cell.value


def _schema_marker(sheet: SheetView):
    for row in range(1, (sheet.max_row or 0) + 1):
        if _key_at(sheet, row) != "meta.schema":
            continue
        for column in (3, 2, 4):
            text = _text_value(sheet.cell(row=row, column=column).value)
            if text.casefold().startswith(SCHEMA_PREFIX.casefold()):
                return text
    return None


def _known_key_count(sheet: SheetView) -> int:
    found = set()
    for row in range(1, (sheet.max_row or 0) + 1):
        key = _key_at(sheet, row)
        if key in KNOWN_KEYS:
            found.add(key)
    return len(found)


def _read_kv(sheet: SheetView):
    from .excel import _stringify

    values = {}
    labels = {}
    for row in range(1, (sheet.max_row or 0) + 1):
        key = _key_at(sheet, row)
        if key not in KNOWN_KEYS:
            continue
        label = _stringify(sheet.cell(row=row, column=2).value)
        values[key] = sheet.cell(row=row, column=3).value
        if label:
            labels[key] = label
    return values, labels


def _key_at(sheet: SheetView, row: int) -> str:
    from .excel import _stringify

    return _stringify(sheet.cell(row=row, column=1).value).casefold().replace("ё", "е")


def _text_value(value) -> str:
    from .excel import _stringify

    return _stringify(value)


def _fill_defaults(
    norm: dict,
    mirror: dict | None = None,
    *,
    saved: dict | None = None,
    vehicle_rules: bool = False,
) -> None:
    """Apply an explicit company dict. An empty call leaves the sheet unchanged."""
    if not saved and not vehicle_rules:
        return
    from ..defaults import apply_to_values

    filled = apply_to_values(norm, saved, vehicle_rules=vehicle_rules)
    for key, value in filled.items():
        if _is_filled(norm.get(key)) or not _is_filled(value):
            continue
        norm[key] = value
        if mirror is not None and not _is_filled(mirror.get(key)):
            mirror[key] = value


def _is_filled(value) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def _was_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def describe_key(key: str, labels: dict | None = None) -> dict:
    """Russian section and name. The technical key stays on the record, not in front of the text."""
    from ..fields import field_place

    provided = (labels or {}).get(key) or ""
    catalog = KEY_LABELS.get(key) or ""
    section, title = field_place(key, catalog or provided or key)
    return {"key": key, "section": section, "label": title}


def describe_missing(keys, labels: dict | None = None) -> tuple[str, list[dict]]:
    items = [describe_key(key, labels) for key in keys]
    from ..fields import entry_text

    rendered = ", ".join(
        f"{entry_text(item['key'])} → {item['section']} → {item['label']}" for item in items
    )
    return f"Не заполнены обязательные поля: {rendered}", items


def _labeled(key: str, labels: dict) -> str:
    item = describe_key(key, labels)
    return f"{item['section']} → {item['label']}"


def _format_missing(keys, labels: dict) -> str:
    return describe_missing(keys, labels)[0]


def _compose_error(missing, labels, problems, warnings) -> str:
    parts = []
    if missing:
        parts.append(_format_missing(missing, labels))
    if problems:
        parts.append("Проверка данных: " + "; ".join(problems))
    if warnings:
        parts.append("Предупреждения: " + " ".join(warnings))
    return " ".join(parts) or "Лист EPD-SHEET не прошёл проверку"


def _identifier_digits(value) -> str:
    text = _text_value(value)
    compact = re.sub(r"\s+", "", text)
    if compact.isdigit():
        return compact
    return text


def _compact_edo(value):
    if not _is_filled(value):
        return "", False
    original = value if isinstance(value, str) else _text_value(value)
    compact = re.sub(r"\s+", "", original)
    internal = isinstance(original, str) and re.search(r"\s", original.strip()) is not None
    return compact, internal


def _compact_plate(value) -> str:
    if not _is_filled(value):
        return ""
    return re.sub(r"\s+", "", _text_value(value))


def _edo_inn(edo: str):
    match = _EDO_INN_RE.match(edo or "")
    return match.group(1) if match else None


def _normalize(norm, values, labels, warnings, problems) -> None:
    for key, raw in values.items():
        if key.endswith(".edo_id"):
            compact, internal = _compact_edo(raw)
            norm[key] = compact
            if internal:
                warnings.append(f"{_labeled(key, labels)}: удалены пробелы в идентификаторе ЭДО.")
            if _was_number(raw):
                warnings.append(f"{_labeled(key, labels)}: указан числом, а не текстом.")
        elif key in IDENTIFIER_KEYS:
            if _was_number(raw):
                warnings.append(
                    f"{_labeled(key, labels)}: указан числом, а не текстом. Ведущие нули могли пропасть."
                )
            norm[key] = _identifier_digits(raw) if _is_filled(raw) else ""
        elif key in PLATE_KEYS:
            plate = _compact_plate(raw)
            norm[key] = plate
            if plate and len(plate) > 9:
                problems.append(f"{_labeled(key, labels)}: «{plate}» длиннее 9 символов")
        elif key.endswith(".phone") and _was_number(raw):
            warnings.append(
                f"{_labeled(key, labels)}: указан числом, а не текстом. Ведущие нули могли пропасть."
            )
            norm[key] = _text_value(raw)

    for prefix in PARTY_PREFIXES:
        inn_key = f"{prefix}.inn"
        inn = norm.get(inn_key)
        inn_text = inn if isinstance(inn, str) else _text_value(inn)
        if not str(inn_text).strip():
            continue
        if not inn_checksum_ok(inn_text):
            warnings.append(
                f"{_labeled(inn_key, labels)}: ИНН «{inn_text}» не прошёл проверку контрольной суммы."
            )
        embedded = _edo_inn(norm.get(f"{prefix}.edo_id") or "")
        if embedded and embedded != inn_text:
            warnings.append(
                f"{prefix}.edo_id: ИНН в идентификаторе ЭДО ({embedded}) "
                f"не совпадает с {inn_key} ({inn_text})."
            )
        kpp = norm.get(f"{prefix}.kpp") or ""
        if isinstance(kpp, str) and kpp and (not kpp.isdigit() or len(kpp) != 9):
            warnings.append(f"{_labeled(f'{prefix}.kpp', labels)}: КПП должен содержать 9 цифр.")
        ogrn = norm.get(f"{prefix}.ogrn") or ""
        if isinstance(ogrn, str) and ogrn and (not ogrn.isdigit() or len(ogrn) not in (13, 15)):
            warnings.append(
                f"{_labeled(f'{prefix}.ogrn', labels)}: ОГРН должен содержать 13 или 15 цифр."
            )


def _parse_measure(value):
    from .excel import _parse_float

    if value is None or value == "":
        return None, True
    if isinstance(value, bool):
        return None, False
    if isinstance(value, (int, float)):
        return float(value), True
    text = _text_value(value)
    if not text:
        return None, True
    match = _NUMBER_RE.search(text)
    if not match:
        return None, False
    parsed = _parse_float(match.group(0), default=None)
    if parsed is None:
        return None, False
    return parsed, True


def _read_numbers(values, labels, problems) -> dict:
    parsed = {}
    for key in NUMERIC_KEYS:
        if key not in values or not _is_filled(values[key]):
            continue
        number, ok = _parse_measure(values[key])
        shown = _text_value(values[key])
        if not ok or number is None:
            problems.append(f"{_labeled(key, labels)}: ожидается число, получено «{shown}»")
            continue
        if key in INTEGER_KEYS and abs(number - round(number)) > 1e-6:
            problems.append(f"{_labeled(key, labels)}: ожидается целое число, получено «{shown}»")
            continue
        if key == "cargo.places" and number < 1:
            problems.append(f"{_labeled(key, labels)}: количество мест должно быть не меньше 1")
            continue
        parsed[key] = float(number)
    return parsed


def _read_dates(norm, labels, problems) -> dict:
    from .excel import _parse_date

    parsed = {}
    for key in DATE_KEYS:
        if key not in norm or not _is_filled(norm.get(key)):
            continue
        value = _parse_date(norm.get(key))
        if value is None:
            problems.append(
                f"{_labeled(key, labels)}: не удалось разобрать дату «{_text_value(norm.get(key))}»"
            )
            continue
        parsed[key] = value
    return parsed


def _parse_time(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.strftime("%H:%M")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = float(value)
        if number < 0:
            return None
        fraction = number % 1
        if number >= 1 and fraction == 0:
            return None
        minutes = int(round(fraction * 24 * 60)) % (24 * 60)
        hours, mins = divmod(minutes, 60)
        return f"{hours:02d}:{mins:02d}"
    text = _text_value(value).replace(" ", "")
    match = re.fullmatch(r"(\d{1,2})[:.,](\d{2})(?::\d{2})?", text)
    if not match:
        return None
    hours = int(match.group(1))
    minutes = int(match.group(2))
    if hours > 23 or minutes > 59:
        return None
    return f"{hours:02d}:{minutes:02d}"


# The print sheet cell a Тройка УФЗ fills by hand for these keys.
PRINTED_CELLS = {
    "contract.name": "«1. Поручение»!B4",
    "contract.number": "«1. Поручение»!C4",
    "contract.date": "«1. Поручение»!D4",
    "shipper.contact_person": "«1. Поручение»!B15",
    "shipper.phone": "«1. Поручение»!B16",
    "load.date_from": "«1. Поручение»!B18",
    "load.time_from": "«1. Поручение»!B18",
    "load.time_to": "«1. Поручение»!B18",
    "vehicle.make": "«1. Поручение»!G34",
    "vehicle.body_type": "«1. Поручение»!G34",
    "vehicle.plate": "«1. Поручение»!G35",
    "driver.last_name": "«1. Поручение»!G36",
    "driver.first_name": "«1. Поручение»!G36",
    "driver.phone": "«1. Поручение»!G38",
    "carrier.name": "«Договор-заявка ТЭ»!D5",
    "carrier.inn": "«Договор-заявка ТЭ»!D5",
}
# Filled from the company profile on the server when the УФЗ leaves them empty.
_PROFILE_KEYS = {
    "shipper.signatory_fio": "подписант экспедитора в профиле компании",
    "shipper.signatory_position": "должность подписанта экспедитора в профиле компании",
    "forwarder.signatory_fio": "подписант в профиле компании",
    "forwarder.signatory_position": "должность подписанта в профиле компании",
    "forwarder.kpp": "КПП в профиле компании или ID ЭДО",
}


def _format_missing_cells(keys, labels: dict, cells: dict[str, str]) -> str:
    """Missing keys of an uploaded УФЗ, named by the cell to fill."""
    from ..defaults import DEFAULT_KEYS

    in_sheet = []
    no_row = []
    for key in keys:
        item = describe_key(key, labels)
        title = f"{item['section']} → {item['label']}"
        extra = []
        printed = PRINTED_CELLS.get(key)
        if printed:
            extra.append(f"или {printed}")
        if key in _PROFILE_KEYS:
            extra.append(f"или {_PROFILE_KEYS[key]}")
        if key in DEFAULT_KEYS:
            extra.append("или «Постоянные значения» компании")
        tail = f" ({'; '.join(extra)})" if extra else ""
        cell = cells.get(key)
        if cell:
            in_sheet.append(f"{cell} «{item['label']}»{tail}")
        else:
            no_row.append(f"{title}{tail}")
    parts = []
    if in_sheet:
        parts.append("ячейки УФЗ " + ", ".join(in_sheet))
    if no_row:
        parts.append(
            "нет строки на листе «ДАННЫЕ» этого файла (есть в новом шаблоне УФЗ): " + ", ".join(no_row)
        )
    return "Не заполнены обязательные поля: " + "; ".join(parts)


def _key_cells(sheet: SheetView) -> dict[str, str]:
    """Where each key's value sits, so a warning can name the cell to fix."""
    from openpyxl.utils import get_column_letter

    cells: dict[str, str] = {}
    for index, row in enumerate(sheet.rows, start=1):
        if not row:
            continue
        key = str(row[0] or "").strip().casefold().replace("ё", "е")
        if key and key not in cells:
            column = 3 if len(row) >= 3 else len(row) + 1
            cells[key] = f"«{sheet.title}»!{get_column_letter(column)}{index}"
    return cells


def _read_times(norm, labels, warnings, cells: dict[str, str] | None = None) -> dict:
    """A clock that does not parse stays empty. It never rejects the workbook."""
    from ..intake.common import parse_schedule

    parsed = {}
    cells = cells or {}

    def where(key: str) -> str:
        cell = cells.get(key)
        return f"{_labeled(key, labels)} ({cell})" if cell else _labeled(key, labels)
    for key in TIME_KEYS:
        if key not in norm or not _is_filled(norm.get(key)):
            continue
        text = _text_value(norm.get(key))
        value = _parse_time(norm.get(key))
        if value:
            parsed[key] = value
            continue
        schedule = parse_schedule(text)
        if schedule.get("time_from"):
            parsed[key] = schedule["time_from"]
            twin = key.replace("time_from", "time_to")
            if key.endswith("time_from") and schedule.get("time_to") and not _is_filled(norm.get(twin)):
                parsed[twin] = schedule["time_to"]
            leftover = (schedule.get("note") or "").strip()
            if leftover:
                warnings.append(
                    f"{_labeled(key, labels)}: разобрали {schedule['time_from']}"
                    f"{('–' + schedule['time_to']) if schedule.get('time_to') else ''}, "
                    f"остаток «{leftover}» не перенесён."
                )
            continue
        warnings.append(
            f"{where(key)}: не разобрали время «{text}», поле оставлено пустым."
        )
    return parsed


def _read_pickup(norm, labels, warnings):
    raw = norm.get("pickup.datetime")
    if not _is_filled(raw):
        return None
    if isinstance(raw, datetime):
        return raw.strftime("%d.%m.%Y %H:%M")
    if isinstance(raw, date) and not isinstance(raw, datetime):
        return raw.strftime("%d.%m.%Y")
    from .excel import _parse_date

    text = _text_value(raw)
    match = re.search(r"(\d{1,2}[./]\d{1,2}[./]\d{2,4})(?:\s+(\d{1,2}[:.,]\d{2}))?", text)
    if match:
        parsed = _parse_date(match.group(1))
        if parsed:
            clock = _parse_time(match.group(2)) if match.group(2) else None
            if clock:
                return f"{parsed.strftime('%d.%m.%Y')} {clock}"
            return parsed.strftime("%d.%m.%Y")
    parsed = _parse_date(raw)
    if parsed:
        return parsed.strftime("%d.%m.%Y")
    warnings.append(
        f"{_labeled('pickup.datetime', labels)}: не разобрали дату и время «{text}», поле оставлено пустым."
    )
    return None


def _check_time_order(dates, times, warnings) -> None:
    start = times.get("load.time_from")
    end = times.get("load.time_to")
    if not start or not end or start <= end:
        return
    date_from = dates.get("load.date_from")
    date_to = dates.get("load.date_to")
    if date_to is None or date_to == date_from:
        warnings.append("load.time_from: время начала погрузки позже времени окончания.")


def _yes_no(value, key, labels, warnings):
    from .excel import _fold

    if not _is_filled(value):
        return None
    text = _fold(_text_value(value))
    if text in {"да", "yes", "true", "1"}:
        return True
    if text in {"нет", "no", "false", "0"}:
        return False
    warnings.append(f"{_labeled(key, labels)}: ожидается «да» или «нет», получено «{_text_value(value)}».")
    return None


def _is_individual(type_text: str, name: str, inn: str) -> bool:
    from ..intake.common import classify_party

    return classify_party(name, inn, type_text) == "ИП"


def _unconfirmed_ip_keys(card: ShipmentCard) -> list[str]:
    from ..intake.common import needs_ip_confirm

    found = []
    parties = (
        ("client", card.customer),
        ("forwarder", card.forwarder),
        ("shipper", card.shipper),
        ("consignee", card.consignee),
        ("carrier", card.carrier),
    )
    for role, party in parties:
        if party is None:
            continue
        if needs_ip_confirm(party.name, party.inn or "", party.party_type or ""):
            found.append(f"{role}.type")
    return found


def _party(prefix: str, norm) -> Party:
    from .excel import _parse_party

    def text(suffix: str) -> str:
        return _text_value(norm.get(f"{prefix}.{suffix}"))

    from ..intake.common import clean_partner_card_name, clean_party_address

    type_text = text("type")
    name = clean_partner_card_name(text("name"))
    inn = text("inn")
    party = _parse_party(name, inn, is_ip=_is_individual(type_text, name, inn))
    party.kpp = text("kpp") or None
    party.ogrn = text("ogrn") or None
    party.address = clean_party_address(text("address")) or None
    party.phone = text("phone") or None
    party.edo_id = text("edo_id") or None
    party.email = text("email") or None
    party.contact_person = text("contact_person") or None
    party.signer = text("signatory_fio") or None
    party.signer_position = text("signatory_position") or None
    party.signer_basis = text("signatory_basis") or None
    party.ati_code = text("ati_code") or None
    party.postal_index = text("index") or None
    party.region_code = text("region_code") or None
    party.party_type = type_text or None
    return party


def _party_if_any(prefix: str, norm):
    interesting = ("name", "inn", "kpp", "ogrn", "address", "phone", "edo_id", "signatory_fio")
    if not any(_text_value(norm.get(f"{prefix}.{suffix}")) for suffix in interesting):
        return None
    return _party(prefix, norm)


def _window(start, end):
    if start and end:
        return f"с {start} до {end}"
    return start or end or None


def _whole(number):
    if number is None:
        return None
    return int(round(number))


def _origin_parts(value) -> tuple[str, str]:
    """Country code and the name typed next to it. Nothing is invented."""
    text = _text_value(value)
    match = re.search(r"\d{3}", text)
    if not match:
        return "", text.strip()
    name = (text[:match.start()] + text[match.end():]).strip(" ,.-")
    return match.group(0), name


def _source_keys(norm, numbers, dates, times, pickup) -> dict:
    source = {}
    for key, raw in norm.items():
        if key in numbers:
            source[key] = _text_value(numbers[key])
        elif key in dates:
            source[key] = dates[key].strftime("%d.%m.%Y")
        elif key in times:
            source[key] = times[key]
        elif key == "pickup.datetime":
            source[key] = pickup or ""
        elif not _is_filled(raw):
            source[key] = ""
        else:
            source[key] = _text_value(raw)
    return source


def _passport(norm, issued_date):
    series = _text_value(norm.get("driver.passport_series"))
    number = _text_value(norm.get("driver.passport_number"))
    issued_by = _text_value(norm.get("driver.passport_issued_by"))
    chunks = []
    identity = " ".join(
        part for part in (f"серия {series}" if series else "", f"номер {number}" if number else "") if part
    )
    if identity:
        chunks.append(identity)
    if issued_by:
        chunks.append(f"выдан {issued_by}")
    if issued_date:
        chunks.append(issued_date.strftime("%d.%m.%Y"))
    return ", ".join(chunks) or None


def _contract_number(value, labels, warnings):
    from ..company_rules import junk_contract_number

    text = _text_value(value)
    if not text:
        return None
    if junk_contract_number(text):
        warnings.append(
            f"{_labeled('contract.number', labels)}: «{text}» — это подпись «№/от» без номера, поле оставлено пустым."
        )
        return None
    return text


def _build_card(norm, numbers, dates, times, pickup, marker, labels, warnings) -> ShipmentCard:
    customer = _party("client", norm)
    forwarder = _party("forwarder", norm)
    shipper = _party("shipper", norm)
    consignee = _party("consignee", norm)
    carrier = _party_if_any("carrier", norm)

    places = _whole(numbers.get("cargo.places"))
    weight_gross = numbers.get("cargo.weight_gross_kg")

    origin_code, origin_parsed = _origin_parts(norm.get("cargo.origin_country"))
    origin_name = _text_value(norm.get("cargo.origin_country_name")) or origin_parsed
    kind_text = _text_value(norm.get("vehicle.kind"))
    from ..fields import vehicle_kind_code
    kind_code = vehicle_kind_code(kind_text)
    make = _text_value(norm.get("vehicle.make"))
    plate = _text_value(norm.get("vehicle.plate"))
    vehicle = ", ".join(part for part in (make, plate) if part) or None
    driver_last = _text_value(norm.get("driver.last_name"))
    driver_first = _text_value(norm.get("driver.first_name"))
    driver_middle = _text_value(norm.get("driver.middle_name"))
    driver_name = " ".join(part for part in (driver_last, driver_first, driver_middle) if part) or None
    number = _text_value(norm.get("doc.number")) or "Без номера"
    merged_labels = dict(KEY_LABELS)
    merged_labels.update(labels)

    return ShipmentCard(
        number=number,
        date=dates.get("doc.date"),
        customer=customer,
        forwarder=forwarder,
        shipper=shipper,
        consignee=consignee,
        carrier=carrier,
        loading_address=_text_value(norm.get("load.address")),
        unloading_address=_text_value(norm.get("unload.address")),
        loading_date=dates.get("load.date_from"),
        unloading_date=dates.get("unload.date_from"),
        loading_date_to=dates.get("load.date_to"),
        loading_time_from=times.get("load.time_from"),
        loading_time_to=times.get("load.time_to"),
        unloading_time_from=times.get("unload.time_from"),
        unloading_time_to=times.get("unload.time_to"),
        loading_window=_window(times.get("load.time_from"), times.get("load.time_to")),
        unloading_window=_window(times.get("unload.time_from"), times.get("unload.time_to")),
        load_lat=numbers.get("load.lat"),
        load_lon=numbers.get("load.lon"),
        pickup_address=_text_value(norm.get("pickup.address")) or None,
        pickup_datetime=pickup,
        loading_arrived_at=_text_value(norm.get("load.arrived_at")) or None,
        loading_departed_at=_text_value(norm.get("load.departed_at")) or None,
        redirect_party=_text_value(norm.get("roles.redirect_party")) or None,
        cargo_items=[CargoItem(
            name=_text_value(norm.get("cargo.name")),
            places=places,
            weight_gross=weight_gross,
            weight_net=numbers.get("cargo.weight_net_kg"),
            volume=numbers.get("cargo.volume_m3"),
            country_code=origin_code,
            origin_country_name=origin_name or None,
            dangerous=_text_value(norm.get("cargo.dangerous")) or None,
            restricted=_text_value(norm.get("cargo.restricted")) or None,
            state_system=_text_value(norm.get("cargo.state_system")) or None,
            has_packaging=_text_value(norm.get("cargo.has_packaging")) or None,
            has_hs_code=_text_value(norm.get("cargo.has_hs_code")) or None,
            packaging=_text_value(norm.get("cargo.packaging")) or None,
            dimensions=_text_value(norm.get("cargo.dimensions")) or None,
            package_code=_text_value(norm.get("cargo.package_code")) or None,
            marking=_text_value(norm.get("cargo.marking")) or None,
            condition=_text_value(norm.get("cargo.condition")) or None,
            hs_code=_text_value(norm.get("cargo.hs_code")) or None,
            currency_code=_text_value(norm.get("cargo.currency_code")) or None,
            food_flag=_text_value(norm.get("cargo.food_flag")) or None,
            sanitary_notes=_text_value(norm.get("cargo.sanitary_notes")) or None,
            height_m=numbers.get("cargo.height_m"),
            length_m=numbers.get("cargo.length_m"),
            width_m=numbers.get("cargo.width_m"),
            mass_method=_text_value(norm.get("cargo.mass_method")) or None,
            distributable=_text_value(norm.get("cargo.distributable")) or None,
            divisible=_text_value(norm.get("cargo.divisible")) or None,
        )],
        contract_name=_text_value(norm.get("contract.name")) or None,
        contract_number=_contract_number(norm.get("contract.number"), labels, warnings),
        contract_date=dates.get("contract.date"),
        route=_text_value(norm.get("doc.route")) or None,
        vehicle_count=_whole(numbers.get("doc.vehicle_count")),
        temperature_mode=_text_value(norm.get("cargo.temperature")) or None,
        seal=_text_value(norm.get("cargo.seal")) or None,
        special_conditions=_text_value(norm.get("cargo.special_conditions")) or None,
        loading_method=_text_value(norm.get("cargo.loading_method")) or None,
        cargo_value=numbers.get("cargo.value_rub"),
        insurance_policy=_text_value(norm.get("insurance.policy_number")) or None,
        accompanying_documents=_text_value(norm.get("cargo.documents")) or None,
        freight_rate=numbers.get("rate.amount"),
        payment_terms=_text_value(norm.get("rate.vat_text")) or None,
        vehicle=vehicle,
        vehicle_make=make or None,
        vehicle_body_type=_text_value(norm.get("vehicle.body_type")) or None,
        vehicle_plate=plate or None,
        trailer_plate=_text_value(norm.get("trailer.plate")) or None,
        trailer_type=_text_value(norm.get("trailer.type")) or None,
        vehicle_ownership=_text_value(norm.get("vehicle.ownership")) or None,
        trailer_ownership=_text_value(norm.get("trailer.ownership")) or None,
        vehicle_capacity_t=numbers.get("vehicle.capacity_t"),
        vehicle_volume_m3=numbers.get("vehicle.volume_m3"),
        vehicle_sts=_text_value(norm.get("vehicle.sts")) or None,
        vehicle_type=kind_code,
        vehicle_kind=kind_text or None,
        address_country_code=_text_value(norm.get("address.country_code")) or None,
        address_country_name=_text_value(norm.get("address.country_name")) or None,
        cargo_docs=_text_value(norm.get("doc.cargo_docs")) or None,
        transport_sign=_text_value(norm.get("cargo.transport_sign")) or None,
        signer_authority=_text_value(norm.get("signer.authority")) or None,
        signer_status=_text_value(norm.get("signer.status")) or None,
        operation_text=_text_value(norm.get("doc.operation")) or None,
        fact_title=_text_value(norm.get("doc.fact_title")) or None,
        lease_doc_name=_text_value(norm.get("vehicle.lease_name")) or None,
        lease_doc_number=_text_value(norm.get("vehicle.lease_number")) or None,
        lease_doc_date=dates.get("vehicle.lease_date"),
        driver_name=driver_name,
        driver_last_name=driver_last or None,
        driver_first_name=driver_first or None,
        driver_middle_name=driver_middle or None,
        driver_phone=_text_value(norm.get("driver.phone")) or None,
        driver_passport=_passport(norm, dates.get("driver.passport_issued_date")),
        driver_passport_series=_text_value(norm.get("driver.passport_series")) or None,
        driver_passport_number=_text_value(norm.get("driver.passport_number")) or None,
        driver_passport_issued_by=_text_value(norm.get("driver.passport_issued_by")) or None,
        driver_passport_issued_date=dates.get("driver.passport_issued_date"),
        driver_license_series=_text_value(norm.get("driver.license_series")) or None,
        driver_license_number=_text_value(norm.get("driver.license_number")) or None,
        driver_license_date=dates.get("driver.license_date"),
        driver_waybill=_text_value(norm.get("driver.waybill")) or None,
        rate_vat_percent=numbers.get("rate.vat_percent"),
        insurance_premium_percent=numbers.get("insurance.premium_percent"),
        insurance_premium_rub=numbers.get("insurance.premium_rub"),
        insurance_policy_date=dates.get("insurance.policy_date"),
        insurance_insurer=_text_value(norm.get("insurance.insurer")) or None,
        shipper_contact=shipper.contact_person,
        consignee_contact=consignee.contact_person,
        customer_signatory=customer.signer,
        carrier_signatory=carrier.signer if carrier is not None else None,
        schema_version=marker,
        template_version=_text_value(norm.get("meta.template_version")) or None,
        trn_number=_text_value(norm.get("doc.trn_number")) or number,
        doc_func=_text_value(norm.get("doc.func")) or None,
        doc_city=_text_value(norm.get("doc.city")) or None,
        go_is_forwarder=_yes_no(norm.get("roles.go_is_forwarder"), "roles.go_is_forwarder", labels, warnings),
        loader_same_as_go=_text_value(norm.get("roles.loader_same_as_go")) or None,
        owner_same_as_go=_text_value(norm.get("roles.owner_same_as_go")) or None,
        notify_on_arrival=_yes_no(norm.get("roles.notify_on_arrival"), "roles.notify_on_arrival", labels, warnings),
        forwarder_takes_cargo=_yes_no(
            norm.get("roles.forwarder_takes_cargo"), "roles.forwarder_takes_cargo", labels, warnings
        ),
        warnings=warnings,
        source_keys=_source_keys(norm, numbers, dates, times, pickup),
        key_labels=merged_labels,
    )
