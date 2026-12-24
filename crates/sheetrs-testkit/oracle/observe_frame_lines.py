#!/usr/bin/env python3
"""Writes where LibreOffice leaves a merged area, a validation and a conditional format after rows
or columns are inserted or deleted.

`observe_frame_lines.py <output>` builds a sheet with the merged area `B2:C4`, a validation on
`B5:D8` and a conditional format on `B12:C14`, and writes one line for each operation:
`label<TAB>operation<TAB>first<TAB>count<TAB>merged<TAB>validated<TAB>conditional`. The operation is
one of `insert_rows`, `insert_columns`, `delete_rows` and `delete_columns`, `first` counts from
zero, and each of the last three is the range that holds the object, empty when it is gone.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

import uno  # noqa: E402

ROWS, COLUMNS = 30, 8
CASES = [
    ("rows_before_all", "insert_rows", 0, 2),
    ("rows_inside_merge", "insert_rows", 2, 1),
    ("rows_at_validation", "insert_rows", 4, 1),
    ("rows_inside_validation", "insert_rows", 5, 2),
    ("rows_after_validation", "insert_rows", 8, 1),
    ("rows_at_conditional", "insert_rows", 11, 1),
    ("rows_after_conditional", "insert_rows", 14, 2),
    ("columns_inside_merge", "insert_columns", 2, 1),
    ("columns_after_conditional", "insert_columns", 3, 1),
    ("columns_after_validation", "insert_columns", 4, 1),
    ("delete_first_merge_row", "delete_rows", 1, 1),
    ("delete_middle_merge_row", "delete_rows", 2, 1),
    ("delete_last_merge_rows", "delete_rows", 2, 2),
    ("delete_rows_over_merge_start", "delete_rows", 0, 2),
    ("delete_merge_rows", "delete_rows", 1, 3),
    ("delete_first_validation_rows", "delete_rows", 4, 2),
    ("delete_validation_rows", "delete_rows", 4, 4),
    ("delete_first_conditional_row", "delete_rows", 11, 1),
    ("delete_first_merge_column", "delete_columns", 1, 1),
    ("delete_last_merge_column", "delete_columns", 2, 1),
]


def address(area):
    def cell(column, row):
        return f"{chr(ord('A') + column)}{row + 1}"

    return f"{cell(area[0], area[1])}:{cell(area[2], area[3])}"


def bounds(cells):
    if not cells:
        return ""
    columns, rows = zip(*cells)
    return address((min(columns), min(rows), max(columns), max(rows)))


def build(desktop):
    document = oracle.new_document(desktop)
    sheet = document.Sheets.getByIndex(0)
    sheet.getCellRangeByName("B2:C4").merge(True)
    area = sheet.getCellRangeByName("B5:D8")
    validation = area.Validation
    validation.Type = uno.Enum("com.sun.star.sheet.ValidationType", "LIST")
    validation.setFormula1('"a";"b"')
    area.Validation = validation
    ranges = document.createInstance("com.sun.star.sheet.SheetCellRanges")
    ranges.addRangeAddress(
        sheet.getCellRangeByName("B12:C14").getRangeAddress(), False
    )
    sheet.ConditionalFormats.createByRange(ranges)
    conditional = sheet.ConditionalFormats.getConditionalFormats()[0]
    conditional.createEntry(0, 0)
    entry = conditional.getByIndex(0)
    entry.setPropertyValue("Operator", 3)
    entry.setPropertyValue("Formula1", "50")
    entry.setPropertyValue("StyleName", "Good")
    return document


def observe(document):
    sheet = document.Sheets.getByIndex(0)
    merged, validated = [], []
    for row in range(ROWS):
        for column in range(COLUMNS):
            cell = sheet.getCellByPosition(column, row)
            if cell.getIsMerged():
                cursor = sheet.createCursorByRange(cell)
                cursor.collapseToMergedArea()
                at = cursor.getRangeAddress()
                merged += [(at.StartColumn, at.StartRow), (at.EndColumn, at.EndRow)]
            if cell.Validation.Type.value != "ANY":
                validated.append((column, row))
    conditional = []
    for found in sheet.ConditionalFormats.getConditionalFormats():
        for at in found.Range.getRangeAddresses():
            conditional += [(at.StartColumn, at.StartRow), (at.EndColumn, at.EndRow)]
    return bounds(merged), bounds(validated), bounds(conditional)


def main():
    target = Path(sys.argv[1])
    pipe = f"sheetrs_frame_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-frame-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            lines = []
            for label, operation, first, count in CASES:
                document = build(desktop)
                sheet = document.Sheets.getByIndex(0)
                action, axis = operation.split("_")
                axis = sheet.Rows if axis == "rows" else sheet.Columns
                change = axis.insertByIndex if action == "insert" else axis.removeByIndex
                change(first, count)
                fields = (label, operation, first, count, *observe(document))
                lines.append("\t".join(str(field) for field in fields))
                document.close(True)
            target.write_text("\n".join(lines) + "\n")
        finally:
            oracle.kill_office(office)


main()
