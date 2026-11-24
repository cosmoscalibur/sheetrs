#!/usr/bin/env python3
"""Observes what LibreOffice does with the cached results of an XLSX file when it opens it, for formulas that read
each other in a loop, that read an error and that are read by a formula that has no cached result.

`observe_xlsx_open.py <output>` writes `cell<TAB>formula<TAB>cached<TAB>value` for each cell, as the office holds it
after the load.
"""

import importlib.util
import shutil
import sys
import zipfile
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_datatable", Path(__file__).with_name("observe_datatable.py"))
# observe_datatable runs `main()` when imported as a script, so only its package builder is taken from the source.
source = Path(__file__).with_name("observe_datatable.py").read_text(encoding="utf-8")
namespace = {"__name__": "observe_datatable_lib", "__file__": str(Path(__file__).with_name("observe_datatable.py"))}
exec(compile(source.replace("\nmain()\n", "\n"), "observe_datatable.py", "exec"), namespace)
package = namespace["package"]
config = namespace["config"]
oracle = config.oracle

# (formula, cached number or None for a cell without a cached result)
CELLS = [
    ("A2+1", "7"),
    ("A1+1", "8"),
    ("A1+0", None),
    ("A5+1", "4"),
    ("NA()", None),
    ("A6", "5"),
    ("A1+0", "9"),
    ("1+1", "999"),
    ("A8+1", None),
    ("A8+1", "5"),
    # A loop that a branch leaves, and what reads it.
    ("IF(1,7,A12)", "-1"),
    ("A11+1", "-1"),
    ("A12+1", "-1"),
    # A formula that reads itself and what reads it.
    ("A14", "5"),
    ("A14+1", "-1"),
    # A loop of two formulas that really read each other, and what reads it.
    ("A17+1", "3"),
    ("A16+1", "4"),
    ("A17+1", "-1"),
    # Cells without a cached result that read the loops.
    ("A13+1", None),
    ("A12+1", None),
    ("A16+1", None),
    ("A14+1", None),
    ("NOW()*0+A13", "-1"),
    # A loop through a range, and what reads it from a range.
    ("SUM(A26:A27)", "5"),
    ("A25+1", "6"),
    ("5", None),
    ("SUM(A25:A27)", "-1"),
    ("SUM(A25:A26)+1", "-1"),
]


def rows():
    out = {}
    for index, (formula, cached) in enumerate(CELLS, start=1):
        value = f"<v>{cached}</v>" if cached is not None else ""
        out[index] = f'<c r="A{index}"><f>{formula}</f>{value}</c>'
    return out


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="xlsx_open_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for variant in ("plain", "iterate"):
                path = work / f"cache_{variant}.xlsx"
                package(path, rows())
                if variant == "iterate":
                    # The workbook asks for iteration, as the workbooks that have loops on purpose do.
                    rewritten = work / "rewritten.xlsx"
                    with zipfile.ZipFile(path) as source, zipfile.ZipFile(rewritten, "w") as target:
                        for item in source.infolist():
                            data = source.read(item.filename)
                            if item.filename == "xl/workbook.xml":
                                data = data.replace(b"</workbook>", b'<calcPr iterate="1" iterateCount="100" iterateDelta="0.001"/></workbook>')
                            target.writestr(item, data)
                    shutil.move(rewritten, path)
                document = None
                for _ in range(3):
                    document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                    if document is not None:
                        break
                sheet = document.Sheets.getByIndex(0)
                for row, (formula, cached) in enumerate(CELLS):
                    cell = sheet.getCellByPosition(0, row)
                    shown = cell.getString() if cell.getError() == 0 else f"error {cell.getError()}"
                    out.write(f"{variant}\tA{row + 1}\t{formula}\t{cached}\t{shown}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
