#!/usr/bin/env python3
"""Observes what `CELL("width")` gives for a column of each width, shown and hidden.

`observe_cell_width.py <output>`: for each font of `FONTS`, a new document whose default cell style
has that font has columns of widths from 0 to 12000 hundredths of a millimeter; a formula reads
`CELL("width")` of each after a calculation of every formula, and again once the column is
hidden. Each line of the output is `font<TAB>size<TAB>width<TAB>shown<TAB>hidden`, the width in
hundredths of a millimeter as the office keeps it.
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

WIDTHS = list(range(0, 12001, 3)) + [2258]
FONTS = [("Liberation Sans", 10), ("Liberation Sans", 12)]


def observe(desktop, font, size):
    """Each width as the office keeps it, with `CELL("width")` shown and hidden."""
    document = oracle.new_document(desktop)
    default = document.StyleFamilies.getByName("CellStyles").getByName("Default")
    default.CharFontName = font
    default.CharHeight = size
    sheet = document.Sheets.getByIndex(0)
    columns = sheet.Columns
    for col, width in enumerate(WIDTHS):
        columns.getByIndex(col).Width = width
        sheet.getCellByPosition(col, 1).setFormula(
            f'=CELL("width";{column_name(col)}1)'
        )
    document.calculateAll()
    shown = [sheet.getCellByPosition(col, 1).getValue() for col in range(len(WIDTHS))]
    kept = [columns.getByIndex(col).Width for col in range(len(WIDTHS))]
    for col in range(len(WIDTHS)):
        columns.getByIndex(col).IsVisible = False
    document.calculateAll()
    hidden = [sheet.getCellByPosition(col, 1).getValue() for col in range(len(WIDTHS))]
    document.close(True)
    return zip(kept, shown, hidden)


def column_name(col):
    """The letters of the column at `col`, from zero."""
    name = ""
    col += 1
    while col:
        col, rest = divmod(col - 1, 26)
        name = chr(ord("A") + rest) + name
    return name


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="cell_width_"))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        with open(output, "w", encoding="utf-8") as out:
            for font, size in FONTS:
                for width, shown, hidden in observe(desktop, font, size):
                    out.write(f"{font}\t{size}\t{width}\t{shown:g}\t{hidden:g}\n")
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
