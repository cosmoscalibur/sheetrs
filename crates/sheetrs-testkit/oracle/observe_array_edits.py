#!/usr/bin/env python3
"""Observes what LibreOffice does when an operation reaches only part of an array formula.

`observe_array_edits.py <output>` writes one line per probe over the array formula `=ROW(1:3)`
filled in `A1:A3` of a sheet (and `=ROW(1:2)+COLUMN(A:B)` in `D1:E2` for the columns), with
`probe<TAB>outcome<TAB>cells`: the outcome is `ok` or the exception that the office raised, and
the cells are what `A1:A4` (or `D1:F2`) hold afterwards as `formula|value`, `;` between them.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "observe_config", Path(__file__).with_name("observe_config.py")
)
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

ARRAY = {"op": "set_array", "sheet": "S1", "range": "A1:A3", "formula": "=ROW(1:3)"}
WIDE = {
    "op": "set_array",
    "sheet": "S1",
    "range": "D1:E2",
    "formula": "=ROW(1:2)+COLUMN(A:B)",
}


PROBES = [
    ("delete_first_row", {"op": "delete_rows", "sheet": "S1", "rows": "1"}, "A1:A4"),
    (
        "delete_middle_row",
        {"op": "delete_rows", "sheet": "S1", "rows": "2"},
        "A1:A4",
    ),
    ("delete_last_row", {"op": "delete_rows", "sheet": "S1", "rows": "3"}, "A1:A4"),
    (
        "delete_two_rows_of_three",
        {"op": "delete_rows", "sheet": "S1", "rows": "1:2"},
        "A1:A4",
    ),
    ("delete_all_rows", {"op": "delete_rows", "sheet": "S1", "rows": "1:3"}, "A1:A4"),
    ("insert_inside", {"op": "add_rows", "sheet": "S1", "rows": "2"}, "A1:A5"),
    ("insert_before", {"op": "add_rows", "sheet": "S1", "rows": "1"}, "A1:A5"),
    ("insert_after", {"op": "add_rows", "sheet": "S1", "rows": "4"}, "A1:A5"),
    ("clear_middle_cell", {"op": "clear", "sheet": "S1", "range": "A2"}, "A1:A4"),
    ("clear_whole_array", {"op": "clear", "sheet": "S1", "range": "A1:A3"}, "A1:A4"),
    ("values_middle_cell", {"op": "to_values", "sheet": "S1", "range": "A2"}, "A1:A4"),
    (
        "values_whole_array",
        {"op": "to_values", "sheet": "S1", "range": "A1:A3"},
        "A1:A4",
    ),
]
WIDE_PROBES = [
    (
        "delete_first_column",
        {"op": "delete_columns", "sheet": "S1", "columns": "D"},
        "D1:F2",
    ),
    (
        "delete_both_columns",
        {"op": "delete_columns", "sheet": "S1", "columns": "D:E"},
        "D1:F2",
    ),
    (
        "insert_column_inside",
        {"op": "add_columns", "sheet": "S1", "columns": "E"},
        "D1:G2",
    ),
]


LOWER = {"op": "set_array", "sheet": "S1", "range": "A5:A7", "formula": "=ROW(1:3)"}
RIGHT = {"op": "set_array", "sheet": "S1", "range": "B1:B3", "formula": "=ROW(1:3)"}
OTHER = [
    ("lower_array_insert_above", LOWER, {"op": "add_rows", "sheet": "S1", "rows": "2"}, "A1:A9"),
    ("lower_array_delete_above", LOWER, {"op": "delete_rows", "sheet": "S1", "rows": "2:3"}, "A1:A9"),
    ("right_array_insert_column_left", RIGHT, {"op": "add_columns", "sheet": "S1", "columns": "A"}, "A1:C3"),
    ("right_array_delete_column_left", RIGHT, {"op": "delete_columns", "sheet": "S1", "columns": "A"}, "A1:C3"),
    ("right_array_insert_row_inside_rows", RIGHT, {"op": "add_rows", "sheet": "S1", "rows": "2"}, "A1:C5"),
    ("right_array_insert_column_right", RIGHT, {"op": "add_columns", "sheet": "S1", "columns": "C"}, "A1:D3"),
    ("right_array_delete_whole_column", RIGHT, {"op": "delete_columns", "sheet": "S1", "columns": "B"}, "A1:C3"),
    ("array_a2_insert_at_first_row", {"op": "set_array", "sheet": "S1", "range": "A2:A4", "formula": "=ROW(1:3)"}, {"op": "add_rows", "sheet": "S1", "rows": "2"}, "A1:A6"),
    ("array_a2_insert_above_first_row", {"op": "set_array", "sheet": "S1", "range": "A2:A4", "formula": "=ROW(1:3)"}, {"op": "add_rows", "sheet": "S1", "rows": "1"}, "A1:A6"),
    ("wide_insert_at_first_column", WIDE, {"op": "add_columns", "sheet": "S1", "columns": "D"}, "C1:G2"),
    ("wide_insert_before_first_column", WIDE, {"op": "add_columns", "sheet": "S1", "columns": "C"}, "C1:G2"),
]


def snapshot(document, area):
    sheet = document.Sheets.getByName("S1")
    cells = []
    range_ = sheet.getCellRangeByName(area)
    address = range_.RangeAddress
    for row in range(address.StartRow, address.EndRow + 1):
        for col in range(address.StartColumn, address.EndColumn + 1):
            cell = sheet.getCellByPosition(col, row)
            cells.append(f"{cell.getFormula()}|{cell.getValue():g}")
    return ";".join(cells)


def run(desktop, dispatcher, probes, setup, out):
    for entry in probes:
        name, op, area = entry[0], entry[-2], entry[-1]
        setup = entry[1] if len(entry) == 4 else setup
        document = oracle.new_document(desktop)
        document.Sheets.getByIndex(0).setName("S1")
        oracle.apply_op(desktop, document, dispatcher, setup)
        try:
            oracle.apply_op(desktop, document, dispatcher, op)
            outcome = "ok"
        except Exception as error:
            outcome = f"{type(error).__name__}: {str(error)[:70]}"
        out.write(f"{name}\t{outcome}\t{snapshot(document, area)}\n")
        document.close(True)


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="arrays_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        dispatcher = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.DispatchHelper", context
        )
        with open(output, "w", encoding="utf-8") as out:
            run(desktop, dispatcher, PROBES, ARRAY, out)
            run(desktop, dispatcher, WIDE_PROBES, WIDE, out)
            run(desktop, dispatcher, OTHER, ARRAY, out)
    finally:
        oracle.kill_office(office)


main()
