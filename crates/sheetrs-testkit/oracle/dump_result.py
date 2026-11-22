#!/usr/bin/env python3
"""Describes a workbook as LibreOffice reads it, to compare the results of two flows.

`dump_result.py <workbook> <output.tsv>` writes, for each sheet, a `S` line with its position,
the number of formulas, the number of non-empty cells and the hidden rows as runs, and a `C`
line for each non-empty cell: `C<TAB>sheet<TAB>row<TAB>column<TAB>kind<TAB>formula<TAB>value`,
where `kind` is `n` (number), `s` (text) or `e` (error) and `formula` is `f` for a formula cell and
`-` for a constant. Row and column count from zero. The sheet names are not written, so the output
holds no names of the workbook beyond cell contents; keep it out of the repository.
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

CHUNK_ROWS = 2000


def escaped(text):
    return (
        text.replace("\\", "\\\\")
        .replace("\t", "\\t")
        .replace("\n", "\\n")
        .replace("\r", "\\r")
    )


def runs(rows):
    found = []
    for row in rows:
        if found and found[-1][0] + found[-1][1] == row:
            found[-1][1] += 1
        else:
            found.append([row, 1])
    return found


def dump_sheet(index, sheet, out):
    # Imported here: the `com` package exists once `oracle` has imported `uno`.
    from com.sun.star.sheet.FormulaResult import ERROR as ERROR_RESULT

    cursor = sheet.createCursor()
    cursor.gotoEndOfUsedArea(False)
    last_row, last_column = cursor.RangeAddress.EndRow, cursor.RangeAddress.EndColumn
    errors = {}
    for address in sheet.queryFormulaCells(ERROR_RESULT).getRangeAddresses():
        for row in range(address.StartRow, address.EndRow + 1):
            for column in range(address.StartColumn, address.EndColumn + 1):
                errors[(row, column)] = sheet.getCellByPosition(column, row).getString()
    formulas = cells = 0
    lines = []
    for start in range(0, last_row + 1, CHUNK_ROWS):
        end = min(start + CHUNK_ROWS - 1, last_row)
        area = sheet.getCellRangeByPosition(0, start, last_column, end)
        values = area.getDataArray()
        texts = area.getFormulaArray()
        for r, line in enumerate(values):
            for c, value in enumerate(line):
                formula = texts[r][c].startswith(("=", "{="))
                row = start + r
                if (row, c) in errors:
                    kind, shown = "e", errors[(row, c)]
                elif isinstance(value, str):
                    if value == "" and not formula:
                        continue
                    kind, shown = "s", value
                else:
                    kind, shown = "n", repr(value)
                cells += 1
                formulas += formula
                lines.append(
                    f"C\t{index}\t{row}\t{c}\t{kind}\t{'f' if formula else '-'}\t{escaped(shown)}\n"
                )
    hidden = runs(oracle.hidden_rows(sheet))
    out.write(f"S\t{index}\t{formulas}\t{cells}\t{hidden}\n")
    out.writelines(lines)


def main():
    source, target = Path(sys.argv[1]).resolve(), sys.argv[2]
    pipe = f"sheetrs_result_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-result-") as directory:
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
                (
                    oracle.property_value("Hidden", True),
                    oracle.property_value("ReadOnly", True),
                ),
            )
            with open(target, "w", encoding="utf-8") as out:
                for index, sheet in enumerate(document.Sheets):
                    dump_sheet(index, sheet, out)
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
