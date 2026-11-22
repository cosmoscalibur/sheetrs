#!/usr/bin/env python3
"""Observes what Paste Special does in LibreOffice (`.uno:InsertContents`).

`observe_paste_special.py <output>`: copies `A1:C3` of a sheet with numbers, a text, an empty
cell, formulas and a background colour, selects `A6` of the same sheet (that holds numbers and a
text of its own) and runs the command with the parameters of each case. The output has one line per
cell of `A6:F10`: `case<TAB>cell<TAB>observation<TAB>formula<TAB>background`, where the observation
is `empty`, `n:<number>`, `s:<text>` or `e:<text>`.
"""

import importlib.util
import os
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

from com.sun.star.table.CellContentType import EMPTY, FORMULA, TEXT

RED = 0xFF0000
SOURCE = {
    "A1": 1,
    "B1": 2,
    "C1": 3,
    "A2": 10,
    "B2": "t",
    "A3": "=A1+B1",
    "B3": "=SUM(A1:A2)",
    "C3": "=A1*2",
}
DESTINATION = {
    "A6": 100,
    "B6": 200,
    "C6": 300,
    "A7": 400,
    "B7": "dest",
    "C7": 600,
    "A8": 7,
    "D6": 55,
    "A9": 8,
}

# name -> parameters of the command
CASES = {
    "all": {"Flags": "A"},
    "values": {"Flags": "SVD"},
    "values_formulas": {"Flags": "SVDF"},
    "formulas": {"Flags": "F"},
    "text": {"Flags": "S"},
    "numbers": {"Flags": "V"},
    "dates": {"Flags": "D"},
    "formats": {"Flags": "T"},
    "values_formats": {"Flags": "SVDT"},
    "skip_empty": {"Flags": "A", "SkipEmptyCells": True},
    "transpose": {"Flags": "A", "Transpose": True},
    "transpose_values": {"Flags": "SVD", "Transpose": True},
    "add": {"Flags": "SVDF", "FormulaCommand": 1},
    "subtract": {"Flags": "SVDF", "FormulaCommand": 2},
    "multiply": {"Flags": "SVDF", "FormulaCommand": 3},
    "divide": {"Flags": "SVDF", "FormulaCommand": 4},
    "add_all": {"Flags": "A", "FormulaCommand": 1},
    "add_values": {"Flags": "V", "FormulaCommand": 1},
    "add_skip": {"Flags": "SVDF", "FormulaCommand": 1, "SkipEmptyCells": True},
    "add_transpose": {"Flags": "SVDF", "FormulaCommand": 1, "Transpose": True},
    "skip_values": {"Flags": "SVD", "SkipEmptyCells": True},
    "shift_down": {"Flags": "A", "MoveMode": 2},
    "shift_right": {"Flags": "A", "MoveMode": 1},
    # The target is a selection of its own; `plain` is the command `.uno:Paste`.
    "plain_exact_width": {"plain": True, "target": "A6:F8"},
    "plain_exact_height": {"plain": True, "target": "A6:C11"},
    "plain_not_multiple": {"plain": True, "target": "A6:E9"},
    "plain_smaller": {"plain": True, "target": "A6:B7"},
    "plain_one_row": {"plain": True, "target": "A6:C6"},
    "plain_one_cell": {"plain": True, "target": "A6"},
    "values_exact_width": {"Flags": "SVD", "target": "A6:F8"},
}


def observe(cell):
    kind = cell.Type
    if kind == EMPTY:
        return "empty"
    if kind == TEXT:
        return "s:" + cell.String
    if kind == FORMULA:
        if cell.getError():
            return f"e:{cell.getError()}:{cell.String}"
        return (
            ("s:" + cell.String)
            if cell.FormulaResultType2 == 2
            else f"n:{cell.Value!r}"
        )
    return f"n:{cell.Value!r}"


def fill(sheet, cells):
    for address, content in cells.items():
        cell = sheet.getCellRangeByName(address)
        if isinstance(content, str) and content.startswith("="):
            cell.Formula = content
        elif isinstance(content, str):
            cell.String = content
        else:
            cell.Value = content


def run_case(desktop, dispatcher, name, parameters):
    document = oracle.new_document(desktop)
    try:
        sheet = document.Sheets.getByIndex(0)
        fill(sheet, SOURCE)
        fill(sheet, DESTINATION)
        sheet.getCellRangeByName("A1").CellBackColor = RED
        controller = document.CurrentController
        controller.select(sheet.getCellRangeByName("A1:C3"))
        dispatcher.executeDispatch(controller.Frame, ".uno:Copy", "", 0, ())
        controller.select(sheet.getCellRangeByName("A6"))
        values = tuple(
            oracle.property_value(key, value) for key, value in parameters.items()
        )
        dispatcher.executeDispatch(
            controller.Frame, ".uno:InsertContents", "", 0, values
        )
        document.calculate()
        lines = []
        for row in range(5, 12):
            for col in range(6):
                cell = sheet.getCellByPosition(col, row)
                address = f"{'ABCDEF'[col]}{row + 1}"
                lines.append(
                    f"{name}\t{address}\t{observe(cell)}\t{cell.Formula if cell.Type == FORMULA else ''}\t{cell.CellBackColor}"
                )
        return lines
    finally:
        document.close(True)


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="paste_special_", dir=oracle_work()))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        oracle.allow_paste_over_data(context)
        services = context.ServiceManager
        desktop = services.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        dispatcher = services.createInstanceWithContext(
            "com.sun.star.frame.DispatchHelper", context
        )
        with open(output, "w", encoding="utf-8", buffering=1) as out:
            wanted = os.environ.get("CASES", "").split(",") if os.environ.get("CASES") else None
            for name, parameters in CASES.items():
                if wanted and name not in wanted:
                    continue
                try:
                    out.write(
                        "\n".join(run_case(desktop, dispatcher, name, parameters))
                        + "\n"
                    )
                except Exception as error:  # reported per case
                    out.write(f"{name}\terror\t{type(error).__name__}: {error}\t\t\n")
        desktop.terminate()
    finally:
        oracle.kill_office(office)


def oracle_work():
    import os

    return os.environ.get("SHEETRS_WORK", "/home/cosmoscalibur/.cache/sheetrs-work")


if __name__ == "__main__":
    main()
