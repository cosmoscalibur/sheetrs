#!/usr/bin/env python3
"""Observes what Paste Special does in LibreOffice (`.uno:InsertContents`).

`observe_paste_special.py <output>`: copies `A1:C3` of a sheet with numbers, a text, an empty
cell, formulas and a background colour, selects `A6` of the same sheet (that holds numbers and a
text of its own) and runs the command with the parameters of each case. The output has one line per
cell of the window from `A6` (5 rows by 6 columns unless the case says): `case<TAB>cell<TAB>observation<TAB>formula<TAB>background`, where the observation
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

from com.sun.star.lang import Locale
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

WIDE = {
    **DESTINATION,
    "E6": 71,
    "F7": 72,
    "D9": 73,
    "B12": 74,
    "A10": 75,
    "H7": 76,
    "K6": 81,
    "L8": 82,
}
# A source and a destination that have every kind of cell: numbers, texts, empty cells, formulas
# with a number, a text and an error, and the same in the destination.
KINDS = {
    "A1": 5,
    "B1": "x",
    "A2": "=A1*2",
    "B2": '=B1&"y"',
    "C2": 7,
    "A3": "=1/0",
    "C3": 2,
}
KINDS_DEST = {
    "A6": 10,
    "B6": 20,
    "C6": 30,
    "A7": "t",
    "B7": "u",
    "A8": "=A1+1",
    "B8": 4,
    "C8": "=1/0",
}
# Clip: empty, text, zero / formula, empty, text / text, zero, empty. Destination: empty, empty,
# formula / formula, formula, formula / number, number, text.
KINDS2 = {"B1": "x", "C1": 0, "A2": "=2*3", "C2": "q", "A3": "z", "B3": 0}
KINDS2_DEST = {
    "C6": "=2+3",
    "A7": "=2+3",
    "B7": "=2+3",
    "C7": "=2+3",
    "A8": 8,
    "B8": 9,
    "C8": "w",
}
# Clip: -2.5, 0.1, 1e21 / 1e-7, 0, formula; destination: formulas, then numbers -3.5, 0.1, 1e21 and
# empty cells against a zero and a formula.
KINDS3 = {"A1": -2.5, "B1": 0.1, "C1": 1e21, "A2": 1e-7, "B2": 0, "C2": "=2*3", "A3": 0, "B3": "=2*3"}
KINDS3_DEST = {
    "A6": "=2+3",
    "B6": "=2+3",
    "C6": "=2+3",
    "A7": "=2+3",
    "A8": -3.5,
    "B8": 0.1,
    "C8": 1e21,
    "C7": -3.5,
}
# Numbers whose sum or difference has a rounding error: 0.1 + 0.2, 0.30000000000000004 - 0.3, and
# a difference of 2.2e-16 from 1.
NEAR = {
    "A1": 0.2,
    "B1": 0.3,
    "C1": 0.30000000000000004,
    "A2": 3,
    "B2": 0.1,
    "C2": 3,
    "A3": 1,
    "B3": 1e-17,
    "C3": 0.3,
}
NEAR_DEST = {
    "A6": 0.1,
    "B6": 0.30000000000000004,
    "C6": 0.3,
    "A7": 0.1,
    "B7": 0.3,
    "C7": 0.9,
    "A8": 1.0000000000000002,
    "B8": 0.1,
    "C8": 0.3,
}
# References with one coordinate absolute, to cells inside and outside the block.
MIXED = {
    "A1": 1,
    "B1": 2,
    "C1": 3,
    "A2": "=$B1",
    "B2": "=B$1",
    "C2": "=$Z1",
    "A3": "=Z$9+0",
    "B3": "=A$1+$A1",
    "C3": "=$A$2",
    "Z1": 5,
    "Z9": 9,
}
# Formulas that read inside the block, with absolute and relative references, and outside it.
READS = {
    "A1": 1,
    "B1": 2,
    "C1": 3,
    "A2": "=$A$1+B1",
    "B2": "=SUM(A1:C1)",
    "C2": "=Z1*A1",
    "A3": "=Z$9+C1",
    "B3": "=B1",
    "Z1": 5,
    "Z9": 9,
}

# Numbers with and without a date or a time format, texts, formulas and empty cells, over every
# kind of content; `dated` names the cells that have a format of dates or times.
DATED = {"B1": "t", "C1": 5, "A2": 45000, "B2": "=1+1", "C2": "=43830+1", "A3": 0.5}
DATED_DEST = {
    "A6": 100, "B6": "d", "C6": 40000,
    "A7": "=7+1", "B7": 100, "C7": "d",
    "A8": 40000, "B8": "=7+1", "C8": 100,
}
DATED_CELLS = {"A2": "YYYY-MM-DD", "C2": "YYYY-MM-DD", "A3": "HH:MM", "C6": "YYYY-MM-DD", "A8": "YYYY-MM-DD"}

# name -> parameters of the command. `source` and `dest` replace the cells of the probe, `copy` is
# the range that is copied, `target` the selection that is pasted over and `window` how many rows
# and columns from A6 are recorded (5 by 6 unless it says).
# `MoveMode` is 0 to shift the cells down, 1 to shift them right: the dialog of the command, which
# is the only use of the parameter that the operations model; 2 to 6 insert whole rows or columns
# before or after, or shift nothing.
BIG = (11, 12)
CASES = {
    "all": {"Flags": "A"},
    "values": {"Flags": "SVD"},
    "values_formulas": {"Flags": "SVDF"},
    "formulas": {"Flags": "F"},
    "text": {"Flags": "S"},
    "numbers": {"Flags": "V"},
    "dates": {"Flags": "D"},
    "formats": {"Flags": "T"},
    # A cell without a style has the number format of the default style; B1 says its own.
    **{
        f"{kind}_of_default": {
            "Flags": flags,
            "source": {"A1": 5, "B1": 7},
            "dest": {},
            "copy": "A1:B1",
            "default_format": "YYYY-MM-DD",
            "formats": {"B1": "General"},
            "window": (1, 2),
        }
        for kind, flags in (("dates", "D"), ("numbers", "V"))
    },
    # The same in the destination: empty cells pasted over numbers, of which B6 says its format.
    **{
        f"{kind}_over_default": {
            "Flags": flags,
            "source": {"C1": "x"},
            "dest": {"A6": 100, "B6": 200},
            "copy": "A1:C1",
            "default_format": "YYYY-MM-DD",
            "formats": {"B6": "General"},
            "window": (1, 3),
        }
        for kind, flags in (("dates", "D"), ("numbers", "V"))
    },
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
    # Shifting the cells that the paste covers.
    "shift_down": {"Flags": "A", "MoveMode": 0, "dest": WIDE, "window": BIG},
    "shift_right": {"Flags": "A", "MoveMode": 1, "dest": WIDE, "window": BIG},
    "shift_down_values": {"Flags": "SVD", "MoveMode": 0, "dest": WIDE, "window": BIG},
    "shift_right_formulas": {"Flags": "F", "MoveMode": 1, "dest": WIDE, "window": BIG},
    "shift_down_skip": {"Flags": "A", "MoveMode": 0, "SkipEmptyCells": True, "dest": WIDE, "window": BIG},
    "shift_down_transpose": {"Flags": "A", "MoveMode": 0, "Transpose": True, "dest": WIDE, "window": BIG},
    "shift_down_copy": {"Flags": "A", "MoveMode": 0, "copy": "A1:C2", "dest": WIDE, "window": BIG},
    "shift_right_copy": {"Flags": "A", "MoveMode": 1, "copy": "A1:C2", "dest": WIDE, "window": BIG},
    "shift_down_copy_transpose": {"Flags": "A", "MoveMode": 0, "Transpose": True, "copy": "A1:C2", "dest": WIDE, "window": BIG},
    "shift_right_copy_transpose": {"Flags": "A", "MoveMode": 1, "Transpose": True, "copy": "A1:C2", "dest": WIDE, "window": BIG},
    "shift_down_mid": {"Flags": "A", "MoveMode": 0, "target": "C6", "dest": WIDE, "window": BIG},
    "shift_right_mid": {"Flags": "A", "MoveMode": 1, "target": "C6", "dest": WIDE, "window": BIG},
    **{
        f"dated_{name}": {"Flags": flags, "source": DATED, "dest": DATED_DEST, "formats": DATED_CELLS, "SkipEmptyCells": skip}
        for name, flags, skip in [
            ("numbers", "V", False),
            ("strings", "S", False),
            ("dates", "D", False),
            ("formulas", "F", False),
            ("values", "SVD", False),
            ("numbers_skip", "V", True),
        ]
    },
    "shift_down_add": {"Flags": "A", "MoveMode": 0, "FormulaCommand": 1, "dest": WIDE, "window": BIG},
    # An operation over every kind of cell.
    "kinds_add": {"Flags": "A", "FormulaCommand": 1, "source": KINDS, "dest": KINDS_DEST},
    "kinds_subtract": {"Flags": "A", "FormulaCommand": 2, "source": KINDS, "dest": KINDS_DEST},
    "kinds_multiply": {"Flags": "A", "FormulaCommand": 3, "source": KINDS, "dest": KINDS_DEST},
    "kinds_divide": {"Flags": "A", "FormulaCommand": 4, "source": KINDS, "dest": KINDS_DEST},
    "kinds_add_values": {"Flags": "V", "FormulaCommand": 1, "source": KINDS, "dest": KINDS_DEST},
    "kinds_add_text": {"Flags": "S", "FormulaCommand": 1, "source": KINDS, "dest": KINDS_DEST},
    "kinds_add_formulas": {"Flags": "F", "FormulaCommand": 1, "source": KINDS, "dest": KINDS_DEST},
    "kinds_add_skip": {"Flags": "A", "FormulaCommand": 1, "SkipEmptyCells": True, "source": KINDS, "dest": KINDS_DEST},
    "kinds2_add": {"Flags": "A", "FormulaCommand": 1, "source": KINDS2, "dest": KINDS2_DEST},
    "kinds2_subtract": {"Flags": "A", "FormulaCommand": 2, "source": KINDS2, "dest": KINDS2_DEST},
    "kinds2_multiply": {"Flags": "A", "FormulaCommand": 3, "source": KINDS2, "dest": KINDS2_DEST},
    "kinds2_divide": {"Flags": "A", "FormulaCommand": 4, "source": KINDS2, "dest": KINDS2_DEST},
    "kinds3_add": {"Flags": "A", "FormulaCommand": 1, "source": KINDS3, "dest": KINDS3_DEST},
    "kinds3_subtract": {"Flags": "A", "FormulaCommand": 2, "source": KINDS3, "dest": KINDS3_DEST},
    "kinds3_divide": {"Flags": "A", "FormulaCommand": 4, "source": KINDS3, "dest": KINDS3_DEST},
    # An operation over numbers that a sum or a difference leaves almost equal or almost zero.
    "near_add": {"Flags": "A", "FormulaCommand": 1, "source": NEAR, "dest": NEAR_DEST},
    "near_subtract": {"Flags": "A", "FormulaCommand": 2, "source": NEAR, "dest": NEAR_DEST},
    "near_multiply": {"Flags": "A", "FormulaCommand": 3, "source": NEAR, "dest": NEAR_DEST},
    "near_divide": {"Flags": "A", "FormulaCommand": 4, "source": NEAR, "dest": NEAR_DEST},
    # Transposing formulas.
    "reads_copy": {"Flags": "A", "source": READS, "dest": {}},
    "reads_transpose": {"Flags": "A", "Transpose": True, "source": READS, "dest": {}},
    "reads_transpose_values": {"Flags": "SVD", "Transpose": True, "source": READS, "dest": {}},
    "mixed_copy": {"Flags": "A", "source": MIXED, "dest": {}},
    "mixed_transpose": {"Flags": "A", "Transpose": True, "source": MIXED, "dest": {}},
    "wide_transpose": {"Flags": "A", "Transpose": True, "copy": "A1:C2", "dest": WIDE, "window": BIG},
    "wide_add_transpose": {"Flags": "A", "FormulaCommand": 1, "Transpose": True, "copy": "A1:C2", "dest": WIDE, "window": BIG},
    # The target is a selection of its own; `plain` is the command `.uno:Paste`. Not recorded: the
    # command waits for an answer to a question in a headless office.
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


def format_key(document, code):
    formats = document.NumberFormats
    locale = Locale("en", "US", "")
    key = formats.queryKey(code, locale, False)
    return formats.addNew(code, locale) if key == -1 else key


def run_case(desktop, dispatcher, name, parameters):
    document = oracle.new_document(desktop)
    try:
        sheet = document.Sheets.getByIndex(0)
        # Before the cells: a format that a cell gets is held against this one.
        if "default_format" in parameters:
            styles = document.StyleFamilies.getByName("CellStyles")
            styles.getByName("Default").NumberFormat = format_key(
                document, parameters["default_format"]
            )
        fill(sheet, parameters.get("source", SOURCE))
        fill(sheet, parameters.get("dest", DESTINATION))
        for address, code in parameters.get("formats", {}).items():
            sheet.getCellRangeByName(address).NumberFormat = format_key(document, code)
        sheet.getCellRangeByName("A1").CellBackColor = RED
        controller = document.CurrentController
        controller.select(sheet.getCellRangeByName(parameters.get("copy", "A1:C3")))
        dispatcher.executeDispatch(controller.Frame, ".uno:Copy", "", 0, ())
        controller.select(sheet.getCellRangeByName(parameters.get("target", "A6")))
        command = {
            key: value
            for key, value in parameters.items()
            if key not in ("source", "dest", "copy", "target", "plain", "window", "formats", "default_format")
        }
        values = tuple(oracle.property_value(key, value) for key, value in command.items())
        dispatcher.executeDispatch(
            controller.Frame,
            ".uno:Paste" if parameters.get("plain") else ".uno:InsertContents",
            "",
            0,
            () if parameters.get("plain") else values,
        )
        document.calculate()
        lines = []
        rows, cols = parameters.get("window", (5, 6))
        for row in range(5, 5 + rows):
            for col in range(cols):
                cell = sheet.getCellByPosition(col, row)
                address = f"{'ABCDEFGHIJKL'[col]}{row + 1}"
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
