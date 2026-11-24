#!/usr/bin/env python3
"""Writes the number format and the text of cells of a workbook, whether they hold anything or not.

`dump_cells.py <workbook> <output> <cell>...` writes `cell<TAB>format<TAB>type<TAB>text` for each
cell, written as `A1` and read in the first sheet: the code of its number format as the office
shows it, its type (as in `dump_formats.py`) and the text it shows.
"""

import importlib.util
import re
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)


def position(address):
    letters, digits = re.fullmatch(r"([A-Z]+)(\d+)", address).groups()
    column = 0
    for letter in letters:
        column = column * 26 + ord(letter) - 64
    return column - 1, int(digits) - 1


def main():
    source, target = Path(sys.argv[1]).resolve(), sys.argv[2]
    addresses = sys.argv[3:]
    pipe = f"sheetrs_cells_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-cells-") as directory:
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
            sheet = document.Sheets.getByIndex(0)
            formats = document.NumberFormats
            with open(target, "w", encoding="utf-8") as out:
                for address in addresses:
                    column, row = position(address)
                    cell = sheet.getCellByPosition(column, row)
                    found = formats.getByKey(cell.NumberFormat)
                    text = cell.String.replace("\t", " ").replace("\n", " ")
                    out.write(f"{address}\t{found.FormatString}\t{found.Type}\t{text}\n")
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
