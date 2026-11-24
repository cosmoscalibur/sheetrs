#!/usr/bin/env python3
"""Describes a workbook as LibreOffice reads it, to compare the results of two flows.

`dump_result.py <workbook> <output.tsv>` writes, for each sheet, a `S` line with its position,
the number of formulas, the number of non-empty cells and the hidden rows as runs, and a `C`
line for each non-empty cell: `C<TAB>sheet<TAB>row<TAB>column<TAB>kind<TAB>formula<TAB>value`,
where `kind` is `n` (number), `s` (text) or `e` (error) and `formula` is `f` for a formula cell, `fv`
for a formula cell that is volatile or depends on one (the office calculates it again when it loads
the file, so its value is the time of the load) and `-` for a constant. Row and column count from zero. The sheet names are not written, so the output
holds no names of the workbook beyond cell contents; keep it out of the repository.
"""

import importlib.util
import sys
import tempfile
import time
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

CHUNK_ROWS = 2000
# `com.sun.star.sheet.CellFlags.FORMULA`, the cells that hold a formula.
FORMULA_CELLS = 16
# The functions that the office calculates again every time it loads a file.
VOLATILE = ("NOW(", "TODAY(", "RAND(", "RANDBETWEEN(")
# The seconds between the two calculations that tell what depends on the clock.
SETTLE_SECONDS = 1.5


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


def dump_sheet(index, sheet):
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
    # The cells that hold a formula are asked of the office: a text cell that starts with `=` is not one.
    holds_formula = set()
    for address in sheet.queryContentCells(FORMULA_CELLS).getRangeAddresses():
        for row in range(address.StartRow, address.EndRow + 1):
            for column in range(address.StartColumn, address.EndColumn + 1):
                holds_formula.add((row, column))
    formulas = cells = 0
    lines = []
    volatile = []
    for start in range(0, last_row + 1, CHUNK_ROWS):
        end = min(start + CHUNK_ROWS - 1, last_row)
        area = sheet.getCellRangeByPosition(0, start, last_column, end)
        values = area.getDataArray()
        texts = area.getFormulaArray()
        for r, line in enumerate(values):
            for c, value in enumerate(line):
                row = start + r
                formula = (row, c) in holds_formula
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
                if formula and any(name in texts[r][c].upper() for name in VOLATILE):
                    volatile.append((row, c))
                lines.append(
                    [
                        row,
                        c,
                        f"C\t{index}\t{row}\t{c}\t{kind}\t{'f' if formula else '-'}\t{escaped(shown)}\n",
                        value,
                    ]
                )
    hidden = runs(oracle.hidden_rows(sheet))
    return f"S\t{index}\t{formulas}\t{cells}\t{hidden}\n", lines, volatile


def mark_volatile(document, dumped):
    """Marks the formula cells that are volatile or depend on one, in every sheet.

    The office calculates a volatile cell again each time it is asked to calculate, and the cells that
    read it with it, in any sheet: what changes between two calculations a moment apart is what
    depends on the clock.
    """
    if not any(volatile for _, _, volatile in dumped):
        return
    time.sleep(SETTLE_SECONDS)
    document.calculate()
    for index, (_, lines, volatile) in enumerate(dumped):
        sheet = document.Sheets[index]
        cursor = sheet.createCursor()
        cursor.gotoEndOfUsedArea(False)
        last_row, last_column = cursor.RangeAddress.EndRow, cursor.RangeAddress.EndColumn
        now = {}
        for start in range(0, last_row + 1, CHUNK_ROWS):
            end = min(start + CHUNK_ROWS - 1, last_row)
            area = sheet.getCellRangeByPosition(0, start, last_column, end)
            for r, line in enumerate(area.getDataArray()):
                for c, value in enumerate(line):
                    now[(start + r, c)] = value
        direct = set(volatile)
        for line in lines:
            row, column = line[0], line[1]
            if "\tf\t" in line[2] and ((row, column) in direct or now.get((row, column)) != line[3]):
                line[2] = line[2].replace("\tf\t", "\tfv\t", 1)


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
            dumped = [dump_sheet(i, sheet) for i, sheet in enumerate(document.Sheets)]
            mark_volatile(document, dumped)
            with open(target, "w", encoding="utf-8") as out:
                for header, lines, _ in dumped:
                    out.write(header)
                    out.writelines(line[2] for line in lines)
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


if __name__ == "__main__":
    main()
