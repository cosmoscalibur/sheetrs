#!/usr/bin/env python3
"""Observes where the notes (comments) of the cells are after rows and columns are deleted or inserted.

`observe_notes.py <output>` writes one line per probe, `probe<TAB>notes`, where the notes are the cells
that hold one afterwards, `;` between them, in the order of the sheet: four notes are put in `A1`, `B2`, `C3`
and `D4` of a sheet, the operation runs and the cells with a note are read.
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

NOTES = [(0, 0), (1, 1), (2, 2), (3, 3)]  # (column, row) of A1, B2, C3 and D4

PROBES = [
    ("delete_row_before", {"op": "delete_rows", "sheet": "S1", "rows": "1"}),
    ("delete_row_of_a_note", {"op": "delete_rows", "sheet": "S1", "rows": "2"}),
    ("delete_rows_two_notes", {"op": "delete_rows", "sheet": "S1", "rows": "2:3"}),
    ("delete_row_without_notes", {"op": "delete_rows", "sheet": "S1", "rows": "5"}),
    ("delete_column_before", {"op": "delete_columns", "sheet": "S1", "columns": "A"}),
    (
        "delete_column_of_a_note",
        {"op": "delete_columns", "sheet": "S1", "columns": "B"},
    ),
    (
        "delete_columns_two_notes",
        {"op": "delete_columns", "sheet": "S1", "columns": "B:C"},
    ),
    ("insert_row_before_all", {"op": "add_rows", "sheet": "S1", "rows": "1"}),
    ("insert_row_between", {"op": "add_rows", "sheet": "S1", "rows": "3"}),
    ("insert_rows_two", {"op": "add_rows", "sheet": "S1", "rows": "2:3"}),
    ("insert_column_before_all", {"op": "add_columns", "sheet": "S1", "columns": "A"}),
    ("insert_column_between", {"op": "add_columns", "sheet": "S1", "columns": "C"}),
]


def column_name(index):
    name = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        name = chr(65 + rest) + name
    return name


def noted_cells(document):
    sheet = document.Sheets.getByName("S1")
    found = []
    annotations = sheet.Annotations
    for index in range(annotations.Count):
        position = annotations.getByIndex(index).Position
        found.append((position.Row, position.Column))
    return ";".join(f"{column_name(column)}{row + 1}" for row, column in sorted(found))


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="notes_", dir=config.WORK))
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
            for name, op in PROBES:
                document = oracle.new_document(desktop)
                document.Sheets.getByIndex(0).setName("S1")
                sheet = document.Sheets.getByName("S1")
                for column, row in NOTES:
                    address = sheet.getCellByPosition(column, row).CellAddress
                    sheet.Annotations.insertNew(
                        address, f"note {column_name(column)}{row + 1}"
                    )
                try:
                    oracle.apply_op(desktop, document, dispatcher, op)
                    outcome = "ok"
                except Exception as error:
                    outcome = f"{type(error).__name__}"
                out.write(f"{name}\t{outcome}\t{noted_cells(document)}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
