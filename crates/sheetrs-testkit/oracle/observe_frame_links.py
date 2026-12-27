#!/usr/bin/env python3
"""Writes a workbook before and after LibreOffice inserts or deletes rows or columns in it.

`observe_frame_links.py <directory>` builds a sheet with links on `B3`, `C5` and `G10` and an
automatic filter on `B2:D7`, and writes for each operation `<label>_before.xlsx`,
`<label>_after.xlsx` and a line of `cases.tsv`: `label<TAB>operation<TAB>first<TAB>count`. The
operation is one of `insert_rows`, `insert_columns`, `delete_rows` and `delete_columns`, and `first`
counts from zero.

`observe_frame_links.py <directory> <source.xlsx>` does the operations on the workbook `source`
instead, on the lines of a filter over `C2:I7`.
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

CASES = [
    ("rows_before_all", "insert_rows", 0, 2),
    ("rows_inside_filter", "insert_rows", 3, 1),
    ("rows_after_filter", "insert_rows", 6, 1),
    ("rows_past_filter", "insert_rows", 8, 1),
    ("columns_before_all", "insert_columns", 0, 1),
    ("columns_inside_filter", "insert_columns", 2, 1),
    ("columns_after_filter", "insert_columns", 4, 1),
    ("delete_link_row", "delete_rows", 2, 1),
    ("delete_header_row", "delete_rows", 1, 1),
    ("delete_filter_rows", "delete_rows", 1, 6),
    ("delete_link_column", "delete_columns", 2, 1),
]

SOURCE_CASES = [
    ("columns_before", "insert_columns", 0, 1),
    ("delete_column_before", "delete_columns", 0, 1),
    ("rows_before", "insert_rows", 0, 1),
    ("delete_row_before", "delete_rows", 0, 1),
    ("columns_at_start", "insert_columns", 2, 1),
    ("columns_inside", "insert_columns", 3, 1),
    ("columns_after", "insert_columns", 9, 1),
    ("delete_first_column", "delete_columns", 2, 1),
    ("delete_inner_column", "delete_columns", 7, 1),
    ("delete_last_column", "delete_columns", 8, 1),
    ("rows_after", "insert_rows", 7, 1),
    ("delete_last_row", "delete_rows", 6, 1),
    ("delete_header_row", "delete_rows", 1, 1),
]


def link_and_filter(desktop):
    document = oracle.new_document(desktop)
    sheet = document.Sheets.getByIndex(0)
    for row in range(1, 7):
        for column in range(1, 4):
            sheet.getCellByPosition(column, row).setValue(row * 10 + column)
    for name in ["B3", "C5", "G10"]:
        cell = sheet.getCellRangeByName(name)
        cell.setString("")
        field = document.createInstance("com.sun.star.text.TextField.URL")
        field.URL = f"http://example.com/{name}"
        field.Representation = name
        cell.insertTextContent(cell.createTextCursor(), field, False)
    ranges = document.getPropertyValue("UnnamedDatabaseRanges")
    area = sheet.getCellRangeByName("B2:D7").getRangeAddress()
    ranges.setByTable(area)
    ranges.getByTable(0).AutoFilter = True
    return document


def open_source(desktop, path):
    hidden = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    hidden.Name = "Hidden"
    hidden.Value = True
    url = uno.systemPathToFileUrl(str(path))
    return desktop.loadComponentFromURL(url, "_blank", 0, (hidden,))


def save(document, path):
    export = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    export.Name = "FilterName"
    export.Value = "Calc MS Excel 2007 XML"
    document.storeToURL(uno.systemPathToFileUrl(str(path)), (export,))


def main():
    target = Path(sys.argv[1]).resolve()
    target.mkdir(parents=True, exist_ok=True)
    source = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else None
    pipe = f"sheetrs_links_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-links-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            lines = []
            for label, operation, first, count in SOURCE_CASES if source else CASES:
                document = (
                    open_source(desktop, source)
                    if source
                    else link_and_filter(desktop)
                )
                save(document, target / f"{label}_before.xlsx")
                action, axis = operation.split("_")
                sheet = document.Sheets.getByIndex(0)
                axis = sheet.Rows if axis == "rows" else sheet.Columns
                change = axis.insertByIndex if action == "insert" else axis.removeByIndex
                change(first, count)
                save(document, target / f"{label}_after.xlsx")
                document.close(True)
                lines.append(f"{label}\t{operation}\t{first}\t{count}")
            (target / "cases.tsv").write_text("\n".join(lines) + "\n")
        finally:
            oracle.kill_office(office)


main()
