#!/usr/bin/env python3
"""Writes the value of every formula cell of a workbook as LibreOffice has it after opening it, or
after it calculates all of them with the third argument `all`.

`dump_values.py <workbook> <output> [all]` writes one line for each formula cell:
`sheet<TAB>row<TAB>column<TAB>kind<TAB>value`, with `kind` `n` for a number, `s` for a text and `e`
for an error, whose value is its text. A value escapes its backslash, tab, line feed and carriage
return with a backslash (`n`, `t` and `r` for the last three). The sheet is its place, and row and
column count from zero.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

import uno
from com.sun.star.sheet.CellFlags import FORMULA as FORMULA_CELLS
from com.sun.star.sheet.FormulaResult import ERROR as ERROR_RESULT

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)


def escaped(text):
    return text.replace("\\", "\\\\").replace("\t", "\\t").replace("\n", "\\n").replace("\r", "\\r")


def cells_of(ranges):
    for address in ranges.getRangeAddresses():
        yield address


def dump_sheet(index, sheet, out):
    errors = set()
    for address in cells_of(sheet.queryFormulaCells(ERROR_RESULT)):
        for row in range(address.StartRow, address.EndRow + 1):
            for column in range(address.StartColumn, address.EndColumn + 1):
                cell = sheet.getCellByPosition(column, row)
                errors.add((row, column))
                out.write(f"{index}\t{row}\t{column}\te\t{escaped(cell.getString())}\n")
    for address in cells_of(sheet.queryContentCells(FORMULA_CELLS)):
        area = sheet.getCellRangeByPosition(
            address.StartColumn, address.StartRow, address.EndColumn, address.EndRow
        )
        values = area.getDataArray()
        formulas = area.getFormulaArray()
        for r, line in enumerate(values):
            for c, value in enumerate(line):
                row, column = address.StartRow + r, address.StartColumn + c
                if (row, column) in errors or not formulas[r][c].startswith(("=", "{=")):
                    continue
                if isinstance(value, str):
                    out.write(f"{index}\t{row}\t{column}\ts\t{escaped(value)}\n")
                else:
                    out.write(f"{index}\t{row}\t{column}\tn\t{value!r}\n")


def main():
    source, target = Path(sys.argv[1]).resolve(), sys.argv[2]
    pipe = f"sheetrs_values_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-values-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            document = desktop.loadComponentFromURL(
                source.as_uri(),
                "_blank",
                0,
                (oracle.property_value("Hidden", True), oracle.property_value("ReadOnly", True)),
            )
            if len(sys.argv) > 3 and sys.argv[3] == "all":
                document.calculateAll()
            with open(target, "w", encoding="utf-8") as out:
                for index, sheet in enumerate(document.Sheets):
                    dump_sheet(index, sheet, out)
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
