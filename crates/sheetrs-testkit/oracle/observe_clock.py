#!/usr/bin/env python3
"""Observes how LibreOffice reads the clock in NOW and TODAY: whether the calls inside one cell and the cells of
one calculation give the same instant, and at which resolution the instant is read. A new document holds each
formula in column E; it is calculated as it is, saved as XLSX and as ODS with -999 as the cached result of every
formula and loaded (a result other than -999 was calculated at the load), and then `calculateAll()` runs.

`observe_clock.py <output>` writes `step<TAB>formula<TAB>value` with the value as the office holds it, in full
precision. The values of the formulas that give the instant (`NOW()`) differ in each run, so the observations are
the differences and the equalities of the other rows.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_cell_recalc", Path(__file__).with_name("observe_cell_recalc.py"))
source = Path(__file__).with_name("observe_cell_recalc.py").read_text(encoding="utf-8")
namespace = {"__name__": "observe_cell_recalc_lib", "__file__": str(Path(__file__).with_name("observe_cell_recalc.py"))}
exec(compile(source.replace("\nmain()\n", "\n"), "observe_cell_recalc.py", "exec"), namespace)
config = namespace["config"]
oracle = config.oracle
stale_xlsx = namespace["stale_xlsx"]
stale_ods = namespace["stale_ods"]

SLOW = "SUMPRODUCT(ROW($F$1:$F$300000)^2)*0"
FORMULAS = [
    "NOW()-NOW()",
    "NOW()=NOW()",
    "TODAY()=TODAY()",
    "TODAY()-TODAY()",
    f"NOW()-({SLOW}+NOW())",
    f"({SLOW}+NOW())-NOW()",
    "NOW()",
    "NOW()",
    "TODAY()",
    "MOD(NOW()*86400;1)",
    "MOD(NOW()*86400000;1)",
    "MOD(NOW()*86400000000;1)",
    "ROUND(NOW()*86400;0)-NOW()*86400",
    "E7-E8",
    "NOW()-E7",
]


def main():
    out = Path(sys.argv[1])
    work = Path(tempfile.mkdtemp(prefix="clockprobe_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    lines = []

    def read(sheet, step):
        for row, formula in enumerate(FORMULAS):
            cell = sheet.getCellByPosition(4, row)
            shown = repr(cell.getValue()) if cell.getError() == 0 else f"error {cell.getError()}"
            lines.append(f"{step}\tE{row + 1}\t{formula}\t{shown}")

    try:
        ctx = oracle.connect(office, pipe, work / "soffice.log")
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        doc = oracle.new_document(desktop)
        sheet = doc.Sheets.getByIndex(0)
        for row, formula in enumerate(FORMULAS):
            sheet.getCellByPosition(4, row).setFormula("=" + formula)
        read(sheet, "fresh")
        for fmt, filt in (("xlsx", "Calc MS Excel 2007 XML"), ("ods", "calc8")):
            base = work / f"base.{fmt}"
            doc.storeToURL(base.as_uri(), (oracle.property_value("FilterName", filt),))
            stale = work / f"stale.{fmt}"
            (stale_xlsx if fmt == "xlsx" else stale_ods)(base, stale)
            loaded = desktop.loadComponentFromURL(stale.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
            s = loaded.Sheets.getByIndex(0)
            read(s, f"{fmt}_load")
            loaded.calculateAll()
            read(s, f"{fmt}_calculateall")
            loaded.close(True)
        out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    finally:
        oracle.kill_office(office)


main()
