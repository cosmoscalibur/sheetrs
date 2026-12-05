#!/usr/bin/env python3
"""Observes how LibreOffice rewrites a reference to several sheets when rows or columns are deleted
in one sheet of a workbook of four.

`observe_sheet_range_deletion.py <output>`: the sheets `S1` to `S3` hold numbers in `A1:E8` and the
formulas sit in column H of `S4` (outside the range of sheets) or of `S2` (inside it). Each line of
the output is `edit<TAB>place<TAB>formula before<TAB>formula after<TAB>result shown`, where `edit` is
`rows` or `cols`, the sheet and the first line and count deleted, from zero.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

import uno
from com.sun.star.table import CellRangeAddress

spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

FORMULAS = [
    "=SUM($S1.A1:$S3.A5)",
    "=SUM($S1.A3:$S3.A5)",
    "=SUM($S1.A1:$S3.A1)",
    "=SUM($S1.B2:$S3.B2)",
    "=SUM($S1.C1:$S3.D4)",
    "=SUM($S1.A6:$S3.A8)",
    "=SUM($S2.A1:$S3.A5)",
    "=SUM($S1.A2:$S2.A2)",
    "=SUM($S1.A3:$S3.A8)",
    "=SUM($S1.B3:$S3.C8)",
    "=SUM($S1.A:$S3.A)",
    "=SUM($S1.B:$S3.C)",
    "=SUM($S1.1:$S3.1)",
    "=SUM($S1.2:$S3.3)",
]
EDITS = [
    ("rows", "S1", 1, 1),
    ("rows", "S2", 1, 1),
    ("rows", "S3", 1, 1),
    ("rows", "S2", 0, 5),
    ("rows", "S2", 6, 1),
    ("rows", "S2", 1, 3),
    ("rows", "S2", 2, 2),
    ("rows", "S1", 0, 2),
    ("cols", "S2", 0, 1),
    ("cols", "S2", 1, 1),
    ("cols", "S1", 2, 1),
    ("cols", "S2", 5, 1),
    ("cols", "S2", 0, 2),
    ("cols", "S2", 2, 1),
]
NAMES = ["S1", "S2", "S3", "S4"]
FIRST_ROW = 10
COLUMN = 7


def observe(desktop, edit, place):
    """The formulas of `place` after `edit`, each with what it was and what it shows."""
    document = oracle.new_document(desktop)
    sheets = document.Sheets
    sheets.getByIndex(0).Name = NAMES[0]
    for position, name in enumerate(NAMES[1:], start=1):
        sheets.insertNewByName(name, position)
    for number, name in enumerate(NAMES[:3]):
        sheet = sheets.getByName(name)
        for row in range(8):
            for col in range(5):
                sheet.getCellByPosition(col, row).setValue(
                    (number + 1) * 100 + row * 10 + col
                )
    target = sheets.getByName(place)
    for offset, formula in enumerate(FORMULAS):
        target.getCellByPosition(COLUMN, FIRST_ROW + offset).setFormula(formula)
    document.calculateAll()
    kind, name, start, count = edit
    address = CellRangeAddress()
    address.Sheet = NAMES.index(name)
    if kind == "rows":
        address.StartColumn, address.EndColumn = 0, 16383
        address.StartRow, address.EndRow = start, start + count - 1
        mode = "ROWS"
    else:
        address.StartRow, address.EndRow = 0, 1048575
        address.StartColumn, address.EndColumn = start, start + count - 1
        mode = "COLUMNS"
    sheets.getByName(name).removeRange(
        address, uno.Enum("com.sun.star.sheet.CellDeleteMode", mode)
    )
    lines = []
    for offset, formula in enumerate(FORMULAS):
        row, col = FIRST_ROW + offset, COLUMN
        # The formulas move when the lines deleted are in their own sheet, before them.
        if place == name and kind == "rows" and start + count - 1 < row:
            row -= count
        if place == name and kind == "cols" and start < col:
            col -= count
        cell = target.getCellByPosition(col, row)
        lines.append((formula, cell.getFormula(), cell.getString()))
    document.close(True)
    return lines


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="sheet_ranges_"))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        with open(output, "w", encoding="utf-8") as out:
            for edit in EDITS:
                for place in ["S4", "S2"]:
                    label = " ".join(str(part) for part in edit)
                    for before, after, shown in observe(desktop, edit, place):
                        out.write(f"{label}\t{place}\t{before}\t{after}\t{shown}\n")
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
