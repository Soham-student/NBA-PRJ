"""Store each formula's result in the saved .xlsx, so the tables are filled in even
in viewers that do not recalculate (Excel Protected View, previews, phone apps).

Covers only what excel_export.py writes: + - * /, comparisons, cell and range
references, SUM, ROUND, AVERAGE, COUNTIF, AVERAGEIF and IF.
"""
from __future__ import annotations

import operator
import re
import zipfile
from decimal import ROUND_HALF_UP, Decimal
from io import BytesIO
from xml.sax.saxutils import escape

from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.utils import range_boundaries

COMPARE = {"=": operator.eq, "<>": operator.ne, ">": operator.gt, "<": operator.lt,
           ">=": operator.ge, "<=": operator.le}
LEVELS = [set(COMPARE), {"+", "-"}, {"*", "/"}]  # loosest binding first
ARITHMETIC = {"+": operator.add, "-": operator.sub, "*": operator.mul, "/": operator.truediv}


def _is_number(x) -> bool:
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def _numbers(args) -> list:
    flat = [v for a in args for v in (a if isinstance(a, list) else [a])]
    return [v for v in flat if _is_number(v)]


def _round(x, places) -> float:
    step = Decimal(1).scaleb(-int(places))
    return float(Decimal(format(x or 0, ".15g")).quantize(step, rounding=ROUND_HALF_UP))


class Calculator:
    def __init__(self, workbook):
        self.wb = workbook
        self.done: dict = {}

    def value(self, sheet: str, row: int, column: int):
        key = (sheet, row, column)
        if key not in self.done:
            cell = self.wb[sheet]._cells.get((row, column))
            if cell is None or cell.data_type != "f":
                return None if cell is None else cell.value
            tokens = [t for t in Tokenizer(cell.value).items if t.type != "WHITE-SPACE"]
            result, end = self._parse(tokens, 0, sheet, 0)
            if end != len(tokens):
                raise ValueError(f"{sheet}!{cell.coordinate}: cannot calculate {cell.value}")
            self.done[key] = result() or 0
        return self.done[key]

    def _reference(self, text: str, sheet: str):
        if "!" in text:
            sheet, text = text.rsplit("!", 1)
            sheet = sheet.strip("'")
        c1, r1, c2, r2 = range_boundaries(text.replace("$", ""))
        if ":" not in text:
            return lambda: self.value(sheet, r1, c1)
        return lambda: [self.value(sheet, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    def _parse(self, tokens, i, sheet, level):
        """Returns (thunk, next token index). Thunks keep IF lazy."""
        if level == len(LEVELS):
            return self._atom(tokens, i, sheet)
        left, i = self._parse(tokens, i, sheet, level + 1)
        while i < len(tokens) and tokens[i].type == "OPERATOR-INFIX" and tokens[i].value in LEVELS[level]:
            op = tokens[i].value
            right, i = self._parse(tokens, i + 1, sheet, level + 1)
            if op in COMPARE:
                left = lambda a=left, b=right, f=COMPARE[op]: f(a() or 0, b() or 0)
            else:
                left = lambda a=left, b=right, f=ARITHMETIC[op]: f(a() or 0, b() or 0)
        return left, i

    def _atom(self, tokens, i, sheet):
        t = tokens[i]
        if t.type == "OPERAND":
            if t.subtype == "RANGE":
                return self._reference(t.value, sheet), i + 1
            constant = t.value[1:-1].replace('""', '"') if t.subtype == "TEXT" else float(t.value)
            return (lambda: constant), i + 1
        if t.type == "OPERATOR-PREFIX":
            inner, i = self._atom(tokens, i + 1, sheet)
            sign = -1 if t.value == "-" else 1
            return (lambda: sign * (inner() or 0)), i
        if t.type == "PAREN" and t.subtype == "OPEN":
            inner, i = self._parse(tokens, i + 1, sheet, 0)
            return inner, i + 1
        if t.type == "FUNC" and t.subtype == "OPEN":
            name, args, i = t.value[:-1], [], i + 1
            while tokens[i].subtype != "CLOSE" or tokens[i].type != "FUNC":
                arg, i = self._parse(tokens, i, sheet, 0)
                args.append(arg)
                if tokens[i].type == "SEP":
                    i += 1
            return self._function(name, args), i + 1
        raise ValueError(f"unsupported formula part: {t.value}")

    @staticmethod
    def _function(name, args):
        if name == "IF":
            return lambda: args[1]() if args[0]() else args[2]()
        if name == "SUM":
            return lambda: sum(_numbers(a() for a in args))
        if name == "ROUND":
            return lambda: _round(args[0](), args[1]())
        if name == "AVERAGE":
            def average():
                values = _numbers(a() for a in args)
                return sum(values) / len(values)
            return average
        if name in ("COUNTIF", "AVERAGEIF"):
            def conditional():
                if args[1]() != "<>0":
                    raise ValueError(f"{name}: only the '<>0' condition is supported")
                cells = args[0]()
                if name == "COUNTIF":
                    return sum(v != 0 for v in cells)
                values = [v for v in _numbers([cells]) if v != 0]
                return sum(values) / len(values) if values else 0
            return conditional
        raise ValueError(f"unsupported function: {name}")


FORMULA_CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*)><f>([^<]*)</f><v\s*/?>(?:</v>)?</c>')


def save_with_values(workbook) -> bytes:
    """Save the workbook, then write every formula's result next to the formula."""
    raw = BytesIO()
    workbook.save(raw)
    calc = Calculator(workbook)
    out = BytesIO()
    with zipfile.ZipFile(raw) as source, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            sheet = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
            if sheet:
                ws = workbook.worksheets[int(sheet.group(1)) - 1]

                def fill(m, ws=ws):
                    column, row, attrs, formula = m.groups()
                    cell = ws[column + row]
                    result = calc.value(ws.title, cell.row, cell.column)
                    attrs = re.sub(r' t="\w+"', "", attrs)
                    if isinstance(result, str):
                        attrs, text = attrs + ' t="str"', escape(result)
                    elif isinstance(result, bool):
                        attrs, text = attrs + ' t="b"', str(int(result))
                    else:
                        text = repr(float(result))
                    return f'<c r="{column}{row}"{attrs}><f>{formula}</f><v>{text}</v></c>'

                data, filled = FORMULA_CELL.subn(fill, data.decode("utf-8"))
                expected = sum(c.data_type == "f" for c in ws._cells.values())
                if filled != expected:
                    raise RuntimeError(f"{ws.title}: stored {filled} of {expected} formula results")
                data = data.encode("utf-8")
            target.writestr(item, data)
    return out.getvalue()
