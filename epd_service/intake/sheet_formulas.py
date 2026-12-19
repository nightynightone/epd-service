"""Evaluate the print-sheet formulas that mirror the «ДАННЫЕ» block.

The universal template keeps the last Excel result cached next to each
formula. Filling «ДАННЫЕ» does not refresh those caches, so the printed
sheets keep the sample driver until Excel recalculates, and the carrier
cell on «Договор-заявка ТЭ» has no formula at all. This module recomputes
the driver, vehicle and carrier cells and hands back formula plus cache.
"""

from __future__ import annotations

import re
from datetime import date, timedelta
from html import unescape
from xml.etree import ElementTree as ET

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_CELL_RE = re.compile(
    r'<c r="([A-Z]{1,3}\d+)"([^>/]*?)(?:/>|>(.*?)</c>)',
    re.DOTALL,
)
_REF_RE = re.compile(
    r"(?:(?:'(?P<quoted>[^']+)'|(?P<bare>[A-Za-zА-Яа-яЁё0-9_.]+))!)?\$?(?P<col>[A-Z]{1,3})\$?(?P<row>\d+)"
)

# Show a 4-digit licence series as «99 14», the way the paper contract prints it.
_LICENSE_OLD = 'в/у "&ДАННЫЕ!$C$150&" "&ДАННЫЕ!$C$151'
_LICENSE_NEW = (
    'в/у: "&IF(LEN(ДАННЫЕ!$C$150)=4,LEFT(ДАННЫЕ!$C$150,2)&" "&RIGHT(ДАННЫЕ!$C$150,2),ДАННЫЕ!$C$150)'
    '&" "&ДАННЫЕ!$C$151'
)
# «Договор-заявка» D5:D6 is the merged carrier block. It was a blank (ТЭ) or a
# leftover sample (ИПК); both now follow the selected carrier.
CARRIER_FORMULA = (
    'IF(ДАННЫЕ!$C$130="","",UPPER(ДАННЫЕ!$C$130)&"; ИНН: "&ДАННЫЕ!$C$131'
    '&IF(ДАННЫЕ!$C$133="","","; "&IF(ДАННЫЕ!$C$129="ИП","ОГРНИП: ","ОГРН: ")&ДАННЫЕ!$C$133)'
    '&IF(ДАННЫЕ!$C$134="","","; Адрес: "&ДАННЫЕ!$C$134)'
    '&IF(ДАННЫЕ!$C$137="","","; Телефон: "&ДАННЫЕ!$C$137))'
)
# Forwarder as the customer of the carriage: name, INN, index, address, phone.
# A missing piece is left out; nothing is filled with the template sample.
FORWARDER_LINE_FORMULA = (
    'IF(ДАННЫЕ!$C$81="","",ДАННЫЕ!$C$81&", ИНН "&ДАННЫЕ!$C$83'
    '&IF(ДАННЫЕ!$C$87="","",", "&ДАННЫЕ!$C$87)'
    '&IF(ДАННЫЕ!$C$86="","",", "&ДАННЫЕ!$C$86)'
    '&IF(ДАННЫЕ!$C$90="","",CHAR(10)&"Телефон: "&ДАННЫЕ!$C$90))'
)
CLIENT_LINE_FORMULA = (
    'IF(ДАННЫЕ!$C$65="","",ДАННЫЕ!$C$65'
    '&IF(AND(ДАННЫЕ!$C$66="",ДАННЫЕ!$C$67=""),"","; ИНН/КПП: "&ДАННЫЕ!$C$66'
    '&IF(ДАННЫЕ!$C$67="","","/"&ДАННЫЕ!$C$67))'
    '&IF(ДАННЫЕ!$C$69="","","; Юр. Адрес: "&ДАННЫЕ!$C$69)'
    '&IF(ДАННЫЕ!$C$72="","",CHAR(10)&"Телефон: "&ДАННЫЕ!$C$72))'
)
SHIPPER_LINE_FORMULA = (
    'IF(ДАННЫЕ!$C$104="","",ДАННЫЕ!$C$104'
    '&IF(AND(ДАННЫЕ!$C$105="",ДАННЫЕ!$C$106=""),"","; ИНН/КПП: "&ДАННЫЕ!$C$105'
    '&IF(ДАННЫЕ!$C$106="","","/"&ДАННЫЕ!$C$106))'
    '&IF(ДАННЫЕ!$C$108="","","; Юр. Адрес: "&ДАННЫЕ!$C$108)'
    '&IF(ДАННЫЕ!$C$111="","",CHAR(10)&"Телефон: "&ДАННЫЕ!$C$111))'
)
_CARRIER_SHEETS = ("Договор-заявка ТЭ", "Договор-заявка ИПК")


class FormulaError(Exception):
    pass


def print_updates(
    files: dict[str, bytes],
    paths: dict[str, str],
    layout: dict,
    extra_dirty: tuple[tuple[str, str], ...] = (),
) -> dict[tuple[str, str], tuple[str, object]]:
    """Return ``{(sheet, coord): (formula, cached value)}`` for cells to rewrite."""
    strings = _shared_strings(files.get("xl/sharedStrings.xml", b""))
    data = _values(files[paths["ДАННЫЕ"]].decode("utf-8"), strings)
    sheets = {
        name: _cells(files[paths[name]].decode("utf-8"), strings)
        for name in paths
        if name not in {"ДАННЫЕ", "Контрагенты", "Водители_и_ТС"}
    }
    order = sheets.get("1. Поручение", {})
    passport = order.get("G37")
    if passport and passport.get("formula") and _LICENSE_OLD in passport["formula"]:
        passport["formula"] = passport["formula"].replace(_LICENSE_OLD, _LICENSE_NEW)
    for coord, formula in (
        ("B6", CLIENT_LINE_FORMULA),
        ("D6", FORWARDER_LINE_FORMULA),
        ("B13", SHIPPER_LINE_FORMULA),
        ("B34", 'IF(G34&G35="","",G34&IF(G35="",""," гос.№: "&G35))'),
        ("B40", 'IF(ДАННЫЕ!$C$76="","",ДАННЫЕ!$C$76)'),
        ("D40", 'IF(ДАННЫЕ!$C$99="",IF(ДАННЫЕ!$C$98="","",ДАННЫЕ!$C$98),ДАННЫЕ!$C$99)'),
        ("B21", 'IF(ДАННЫЕ!$C$42="","",SUBSTITUTE(ДАННЫЕ!$C$42,".",",")&" кг"'
         '&IF(ДАННЫЕ!$C$44="",""," / "&SUBSTITUTE(ДАННЫЕ!$C$44,".",",")&" м.куб."))'),
        ("A45", 'IF(ДАННЫЕ!$C$65="","","Прошу выставить счёт и УПД"'
         '&IF(A5="",""," от "&TEXT(DAY(A5),"00")&"."&TEXT(MONTH(A5),"00")&"."&YEAR(A5))'
         '&". Плательщик: "&ДАННЫЕ!$C$65&".")'),
    ):
        cell = order.get(coord)
        if cell is not None:
            cell["formula"] = formula
            cell["value"] = None
    for coord in ("B46", "J46"):
        cell = order.get(coord)
        if cell and cell.get("formula") and 'TEXT(\'1. Поручение\'!A5,"ДД.ММ.ГГГГ")' in cell["formula"]:
            cell["formula"] = cell["formula"].replace(
                'TEXT(\'1. Поручение\'!A5,"ДД.ММ.ГГГГ")',
                'IF(A5="","",TEXT(DAY(A5),"00")&"."&TEXT(MONTH(A5),"00")&"."&YEAR(A5))',
            )
            cell["value"] = None
    dated = order.get("A5")
    if dated and dated.get("formula") and "TODAY()" in dated["formula"]:
        dated["formula"] = 'IF(ДАННЫЕ!$C$15="","",ДАННЫЕ!$C$15)'
        dated["value"] = None
    premium = order.get("D25")
    if premium and premium.get("formula") and premium["formula"].replace(" ", "").endswith('="",0,ДАННЫЕ!$C$182)'):
        premium["formula"] = 'IF(ДАННЫЕ!$C$182="","",ДАННЫЕ!$C$182)'
        premium["value"] = None
    for name, row in zip(_CARRIER_SHEETS, (43, 42)):
        for coord, formula in (
            ("D5", CARRIER_FORMULA),
            (f"B{row}", """IF('1. Поручение'!D40="","",'1. Поручение'!D40)"""),
        ):
            cell = sheets.get(name, {}).get(coord)
            if cell is not None:
                cell["formula"] = formula
                cell["value"] = None

    # Every filled data cell can change a printed line. A cache that is not
    # refreshed keeps the sample trip, including contract number 105.
    dirty = {
        ("ДАННЫЕ", meta["coord"])
        for key, meta in layout["keys"].items()
        if not str(key).startswith("meta.")
    }
    dirty.update(extra_dirty)
    dirty.update((name, "D5") for name in _CARRIER_SHEETS)
    _close_dirty(sheets, dirty)

    known: dict[tuple[str, str], object] = {("ДАННЫЕ", coord): value for coord, value in data.items()}
    for name, cells in sheets.items():
        for coord, cell in cells.items():
            if not cell.get("formula"):
                known[(name, coord)] = cell.get("value") if cell.get("value") is not None else ""

    pending = {
        (name, coord): cell["formula"]
        for name, cells in sheets.items()
        for coord, cell in cells.items()
        if cell.get("formula")
    }
    for _ in range(len(pending) + 1):
        if not pending:
            break
        advanced = False
        for key, formula in list(pending.items()):
            try:
                known[key] = evaluate(formula, key[0], known)
            except FormulaError:
                continue
            del pending[key]
            advanced = True
        if not advanced:
            break

    updates = {}
    for name, cells in sheets.items():
        for coord, cell in cells.items():
            key = (name, coord)
            if key not in dirty or key not in known or not cell.get("formula"):
                continue
            updates[key] = (cell["formula"], known[key])
    return updates


def _drives_print(key: str) -> bool:
    if key in {"sel.carrier", "sel.driver"} or key.startswith(("driver.", "trailer.", "carrier.")):
        return True
    return key.startswith("vehicle.") and key != "vehicle.kind"


def _close_dirty(sheets: dict, dirty: set[tuple[str, str]]) -> None:
    changed = True
    while changed:
        changed = False
        for name, cells in sheets.items():
            for coord, cell in cells.items():
                if (name, coord) in dirty or not cell.get("formula"):
                    continue
                if _refs(cell["formula"], name) & dirty:
                    dirty.add((name, coord))
                    changed = True


def _refs(formula: str, sheet: str) -> set[tuple[str, str]]:
    found = set()
    for match in _REF_RE.finditer(formula):
        owner = match.group("quoted") or match.group("bare") or sheet
        found.add((owner, f"{match.group('col')}{match.group('row')}"))
    return found


def evaluate(formula: str, sheet: str, known: dict[tuple[str, str], object]):
    text = formula[1:] if formula.startswith("=") else formula
    parser = _Parser(text, sheet)
    node = parser.parse()
    if parser.i != len(parser.text):
        raise FormulaError(parser.text[parser.i:])
    return _eval(node, known)


def _values(xml: str, strings: list[str]) -> dict[str, object]:
    values = {}
    for coord, cell in _cells(xml, strings).items():
        if cell.get("formula"):
            values[coord] = "" if cell.get("value") is None else cell["value"]
        else:
            values[coord] = "" if cell.get("value") is None else cell["value"]
    return values


def _cells(xml: str, strings: list[str]) -> dict[str, dict]:
    cells = {}
    for match in _CELL_RE.finditer(xml):
        coord, attrs, body = match.group(1), match.group(2) or "", match.group(3) or ""
        style = _attr(attrs, "s")
        kind = _attr(attrs, "t")
        formula_match = re.search(r"<f\b[^>]*>(.*?)</f>", body, re.DOTALL)
        formula = unescape(formula_match.group(1)) if formula_match else ""
        cells[coord] = {"formula": formula, "style": style, "value": _cached(body, attrs, kind, strings)}
    return cells


def _cached(body: str, attrs: str, kind: str, strings: list[str]):
    inline = re.search(r"<t\b[^>]*>(.*?)</t>", body, re.DOTALL)
    if kind == "inlineStr" and inline:
        return unescape(inline.group(1))
    value_match = re.search(r"<v>(.*?)</v>", body, re.DOTALL)
    if not value_match:
        return ""
    raw = unescape(value_match.group(1))
    if kind == "s":
        try:
            return strings[int(raw)]
        except (ValueError, IndexError):
            return ""
    if kind == "b":
        return raw == "1"
    if kind == "str":
        return raw
    if raw == "":
        return ""
    try:
        number = float(raw)
    except ValueError:
        return raw
    return int(number) if number.is_integer() else number


def _attr(attrs: str, name: str) -> str:
    match = re.search(rf'\s{name}="([^"]*)"', attrs)
    return match.group(1) if match else ""


def _shared_strings(blob: bytes) -> list[str]:
    if not blob:
        return []
    root = ET.fromstring(blob)
    strings = []
    for item in root.findall(f"{{{_MAIN}}}si"):
        strings.append("".join((node.text or "") for node in item.iter(f"{{{_MAIN}}}t")))
    return strings


class _Parser:
    def __init__(self, text: str, sheet: str) -> None:
        self.text = text
        self.sheet = sheet
        self.i = 0

    def parse(self):
        node = self._expr()
        self._skip()
        return node

    def _expr(self):
        left = self._concat()
        self._skip()
        for op in ("<=", ">=", "<>", "=", "<", ">"):
            if self.text.startswith(op, self.i):
                self.i += len(op)
                return ("cmp", op, left, self._concat())
        return left

    def _concat(self):
        left = self._additive()
        while True:
            self._skip()
            if self.i < len(self.text) and self.text[self.i] == "&":
                self.i += 1
                left = ("bin", "&", left, self._additive())
            else:
                return left

    def _additive(self):
        left = self._multiplicative()
        while True:
            self._skip()
            if self.i < len(self.text) and self.text[self.i] in "+-":
                op = self.text[self.i]
                self.i += 1
                left = ("bin", op, left, self._multiplicative())
            else:
                return left

    def _multiplicative(self):
        left = self._unary()
        while True:
            self._skip()
            if self.i < len(self.text) and self.text[self.i] in "*/":
                op = self.text[self.i]
                self.i += 1
                left = ("bin", op, left, self._unary())
            else:
                return left

    def _unary(self):
        self._skip()
        if self.i < len(self.text) and self.text[self.i] in "+-":
            op = self.text[self.i]
            self.i += 1
            return ("unary", op, self._unary())
        return self._primary()

    def _primary(self):
        self._skip()
        if self.i >= len(self.text):
            raise FormulaError("конец формулы")
        char = self.text[self.i]
        if char == '"':
            return ("str", self._string())
        if char == "(":
            self.i += 1
            node = self._expr()
            self._expect(")")
            return node
        if char == "'":
            sheet = self._quoted()
            self._expect("!")
            return ("ref", sheet, self._coord(self._token()))
        if char == "$" or char.isalpha() or "А" <= char <= "я" or char in "Ёё":
            token = self._token()
            self._skip()
            if self.i < len(self.text) and self.text[self.i] == "!":
                self.i += 1
                return ("ref", token, self._coord(self._token()))
            if self.i < len(self.text) and self.text[self.i] == "(":
                self.i += 1
                args = self._args()
                return ("call", token.upper(), args)
            return ("ref", self.sheet, self._coord(token))
        if char.isdigit() or char == ".":
            return ("num", self._number())
        raise FormulaError(self.text[self.i:])

    def _args(self) -> list:
        args = []
        self._skip()
        if self.i < len(self.text) and self.text[self.i] == ")":
            self.i += 1
            return args
        while True:
            args.append(self._expr())
            self._skip()
            if self.i < len(self.text) and self.text[self.i] == ",":
                self.i += 1
                continue
            self._expect(")")
            return args

    def _string(self) -> str:
        self.i += 1
        chars = []
        while self.i < len(self.text):
            char = self.text[self.i]
            self.i += 1
            if char == '"':
                if self.i < len(self.text) and self.text[self.i] == '"':
                    self.i += 1
                    chars.append('"')
                    continue
                return "".join(chars)
            chars.append(char)
        raise FormulaError("строка")

    def _quoted(self) -> str:
        self.i += 1
        end = self.text.find("'", self.i)
        if end < 0:
            raise FormulaError("имя листа")
        sheet = self.text[self.i:end]
        self.i = end + 1
        return sheet

    def _token(self) -> str:
        self._skip()
        start = self.i
        while self.i < len(self.text) and (self.text[self.i].isalnum() or self.text[self.i] in "$_." or self.text[self.i] in "Ёё"):
            self.i += 1
        if start == self.i:
            raise FormulaError(self.text[self.i:] or "пусто")
        return self.text[start:self.i]

    def _coord(self, token: str) -> str:
        match = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d+)", token)
        if not match:
            raise FormulaError(token)
        return f"{match.group(1)}{match.group(2)}"

    def _number(self):
        start = self.i
        while self.i < len(self.text) and (self.text[self.i].isdigit() or self.text[self.i] == "."):
            self.i += 1
        number = float(self.text[start:self.i])
        return int(number) if number.is_integer() else number

    def _expect(self, char: str) -> None:
        self._skip()
        if self.i >= len(self.text) or self.text[self.i] != char:
            raise FormulaError(self.text[self.i:])
        self.i += 1

    def _skip(self) -> None:
        while self.i < len(self.text) and self.text[self.i] == " ":
            self.i += 1


def _eval(node, known):
    kind = node[0]
    if kind == "num":
        return node[1]
    if kind == "str":
        return node[1]
    if kind == "ref":
        key = (node[1], node[2])
        if key not in known:
            raise FormulaError(f"нет {key[0]}!{key[1]}")
        value = known[key]
        return "" if value is None else value
    if kind == "unary":
        number = _num(_eval(node[2], known))
        return number if node[1] == "+" else -number
    if kind == "bin":
        left = _eval(node[2], known)
        right = _eval(node[3], known)
        if node[1] == "&":
            return _as_text(left) + _as_text(right)
        pair = (_num(left), _num(right))
        if node[1] == "+":
            return _clean(pair[0] + pair[1])
        if node[1] == "-":
            return _clean(pair[0] - pair[1])
        if node[1] == "*":
            return _clean(pair[0] * pair[1])
        if right == 0:
            raise FormulaError("деление")
        return _clean(pair[0] / pair[1])
    if kind == "cmp":
        return _cmp(node[1], _eval(node[2], known), _eval(node[3], known))
    if kind == "call":
        return _call(node[1], node[2], known)
    raise FormulaError(kind)


def _call(name, args, known):
    if name == "IF":
        chosen = args[1] if _truthy(_eval(args[0], known)) else args[2] if len(args) > 2 else ("num", False)
        return _eval(chosen, known)
    if name == "IFERROR":
        try:
            return _eval(args[0], known)
        except FormulaError:
            return _eval(args[1], known) if len(args) > 1 else ""
    if name == "AND":
        return all(_truthy(_eval(arg, known)) for arg in args)
    if name == "OR":
        return any(_truthy(_eval(arg, known)) for arg in args)
    values = [_eval(arg, known) for arg in args]
    if name == "CONCATENATE":
        return "".join(_as_text(value) for value in values)
    if name == "TRIM":
        return re.sub(r" +", " ", _as_text(values[0])).strip()
    if name == "UPPER":
        return _as_text(values[0]).upper()
    if name == "LOWER":
        return _as_text(values[0]).lower()
    if name == "LEN":
        return len(_as_text(values[0]))
    if name == "LEFT":
        size = int(values[1]) if len(values) > 1 else 1
        return _as_text(values[0])[:size]
    if name == "RIGHT":
        size = int(values[1]) if len(values) > 1 else 1
        text = _as_text(values[0])
        return text[-size:] if size else ""
    if name == "MID":
        start = max(int(_num(values[1])) - 1, 0)
        size = int(_num(values[2]))
        return _as_text(values[0])[start:start + size]
    if name == "CHAR":
        return chr(int(_num(values[0])))
    if name == "VALUE":
        return _num(str(values[0]).replace(" ", "").replace(",", "."))
    if name in {"FIND", "SEARCH"}:
        haystack = _as_text(values[1])
        needle = _as_text(values[0])
        if name == "SEARCH":
            haystack = haystack.casefold()
            needle = needle.casefold()
        start = int(_num(values[2])) - 1 if len(values) > 2 else 0
        found = haystack.find(needle, max(start, 0))
        if found < 0:
            raise FormulaError("не найдено")
        return found + 1
    if name == "SUBSTITUTE":
        return _as_text(values[0]).replace(_as_text(values[1]), _as_text(values[2]))
    if name == "TODAY":
        return (date.today() - date(1899, 12, 30)).days
    if name == "DAY":
        return _as_date(values[0]).day
    if name == "MONTH":
        return _as_date(values[0]).month
    if name == "YEAR":
        return _as_date(values[0]).year
    if name == "TEXT":
        return _format(values[0], _as_text(values[1]))
    raise FormulaError(name)


def _cmp(op: str, left, right) -> bool:
    if op in {"=", "<>"}:
        equal = _equal(left, right)
        return equal if op == "=" else not equal
    pair = (_num(left), _num(right))
    results = {"<": pair[0] < pair[1], ">": pair[0] > pair[1], "<=": pair[0] <= pair[1], ">=": pair[0] >= pair[1]}
    return results[op]


def _equal(left, right) -> bool:
    if isinstance(left, bool) or isinstance(right, bool):
        return bool(left) == bool(right)
    left_number = _maybe_num(left)
    right_number = _maybe_num(right)
    if left_number is not None and right_number is not None:
        return left_number == right_number
    return _as_text(left).casefold() == _as_text(right).casefold()


def _truthy(value) -> bool:
    if value is False or value == 0:
        return False
    return True


def _maybe_num(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        text = value.strip().replace(" ", "").replace(",", ".")
        if not text:
            return None
        try:
            return float(text)
        except ValueError:
            return None
    return None


def _num(value) -> float:
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    if value in (None, ""):
        return 0.0
    number = _maybe_num(value)
    if number is None:
        raise FormulaError(f"не число: {value}")
    return number


def _clean(number: float):
    if isinstance(number, float) and number.is_integer():
        return int(number)
    return number


def _as_text(value) -> str:
    if value in (None, ""):
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, float):
        return format(value, "f").rstrip("0").rstrip(".")
    return str(value)


def _as_date(value) -> date:
    if isinstance(value, date):
        return value
    return date(1899, 12, 30) + timedelta(days=int(_num(value)))


def _format(value, fmt: str) -> str:
    if fmt in {"00", "0"}:
        return f"{int(round(_num(value))):0{len(fmt)}d}"
    stamp = _as_date(value)
    rendered = fmt.replace("ГГГГ", f"{stamp.year:04d}").replace("YYYY", f"{stamp.year:04d}")
    rendered = rendered.replace("ДД", f"{stamp.day:02d}").replace("DD", f"{stamp.day:02d}")
    rendered = rendered.replace("ММ", f"{stamp.month:02d}").replace("MM", f"{stamp.month:02d}")
    rendered = rendered.replace("ГГ", f"{stamp.year % 100:02d}").replace("YY", f"{stamp.year % 100:02d}")
    return rendered
