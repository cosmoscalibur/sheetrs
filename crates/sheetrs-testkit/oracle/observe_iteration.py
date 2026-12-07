#!/usr/bin/env python3
"""Observes how circular formulas calculate on load with iteration on, in LibreOffice.

`observe_iteration.py <cases> <output>`: `cases` has one case per line, `name<TAB>count<TAB>epsilon`
and then the formulas of the cells `H1`, `H2` and so on, one for each tab-separated field, in the
grammar of XLSX; `A1` holds the number 1. The workbook says `calcPr iterate` with the count and the
epsilon of the case. The output has `name<TAB>row<TAB>observation` for the load and `name@hard<TAB>row<TAB>observation`
after a calculation of everything that follows it.
"""

import importlib.util
import os
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle


def main():
    cases, output = sys.argv[1:3]
    work = Path(tempfile.mkdtemp(prefix="iteration_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for line in config.read_lines(cases):
                name, count, epsilon, *formulas = line.split("\t")
                calc = f'<calcPr iterate="1" iterateCount="{count}" iterateDelta="{epsilon}"/>'
                book = work / f"{name}.xlsx"
                config.package(book, ["A1\tn:1"], formulas, calc)
                document = desktop.loadComponentFromURL(
                    book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
                )
                sheet = document.Sheets.getByIndex(0)
                for row in range(len(formulas)):
                    cell = sheet.getCellRangeByName(f"{config.FORMULA_COLUMN}{row + 1}")
                    out.write(f"{name}\t{row}\t{config.observation(cell)}\n")
                document.calculateAll()
                for row in range(len(formulas)):
                    cell = sheet.getCellRangeByName(f"{config.FORMULA_COLUMN}{row + 1}")
                    out.write(f"{name}@hard\t{row}\t{config.observation(cell)}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
