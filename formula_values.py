"""Work out the workbook's own formulas in Python and store the results in the file.

openpyxl writes formulas without results, so previews and Excel's Protected View
show empty cells. This reads each formula as written, so a wrong formula gives a
wrong value here too. It supports only what this workbook uses:
SUM, IF, + - * /, comparisons, and references to other sheets.
"""

import re
import shutil
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils import range_boundaries


class Calculator:
    def __init__(self, path):
        self.wb = load_workbook(path)
        self.done = {}

    def cell(self, sheet, ref):
        ref = ref.replace("$", "")
        key = (sheet, ref)
        if key not in self.done:
            value = self.wb[sheet][ref].value
            if isinstance(value, str) and value.startswith("="):
                value = self._formula(sheet, value)
            self.done[key] = 0 if value is None else value
        return self.done[key]

    def _range(self, sheet, ref):
        left, top, right, bottom = range_boundaries(ref.replace("$", ""))
        cells = self.wb[sheet].iter_rows(top, bottom, left, right)
        return [self.cell(sheet, c.coordinate) for row in cells for c in row]

    def _formula(self, sheet, formula):
        code = []
        for token in Tokenizer(formula).items:
            text = token.value
            if token.type == "OPERAND" and token.subtype == "RANGE":
                name, _, ref = text.rpartition("!")
                name = name.strip("'") or sheet
                code.append(f"{'rng' if ':' in ref else 'cell'}({name!r},{ref!r})")
            elif token.type == "OPERAND" and token.subtype == "TEXT":
                code.append(repr(text[1:-1]))
            elif token.type == "OPERAND" and token.subtype == "NUMBER":
                code.append(text)
            elif token.type == "FUNC" and token.subtype == "OPEN":
                code.append({"SUM(": "add(", "IF(": "choose(lambda:"}[text])
            elif token.type == "SEP":
                code.append(",lambda:")
            elif token.type in ("FUNC", "PAREN"):
                code.append(text)
            elif token.type.startswith("OPERATOR") and text in "+-*/<=>=":
                code.append("==" if text == "=" else text)
            elif token.type != "WHITE-SPACE":
                raise ValueError(f"Unsupported {text!r} in {sheet}: {formula}")
        names = {"__builtins__": {}, "cell": self.cell, "rng": self._range, "add": sum,
                 "choose": lambda test, yes, no: yes() if test() else no()}
        return eval("".join(code), names)

    def formulas(self, sheet):
        return {c.coordinate: self.cell(sheet, c.coordinate)
                for row in self.wb[sheet].iter_rows() for c in row if c.data_type == "f"}


def store_values(path):
    """Write each formula's result beside it, as a spreadsheet program would on saving."""
    path = Path(path)
    calc = Calculator(path)
    temp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as old, zipfile.ZipFile(temp, "w", zipfile.ZIP_DEFLATED) as new:
        for item in old.infolist():
            data = old.read(item)
            match = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
            if match:  # openpyxl numbers the sheet files in tab order
                values = calc.formulas(calc.wb.sheetnames[int(match[1]) - 1])

                def fill_in(found):
                    value = values[found[1]]
                    kind = ' t="str"' if isinstance(value, str) else ""
                    return f'<c r="{found[1]}"{found[2]}{kind}>{found[3]}<v>{escape(str(value))}</v></c>'

                data, count = re.subn(r'<c r="([A-Z]+\d+)"( s="\d+")?>(<f>[^<]*</f>)<v ?/?>(?:</v>)?</c>',
                                      fill_in, data.decode("utf-8"))
                if count != len(values):
                    raise RuntimeError(f"{item.filename}: stored {count} of {len(values)} results")
                data = data.encode("utf-8")
            new.writestr(item, data)
    shutil.move(temp, path)
