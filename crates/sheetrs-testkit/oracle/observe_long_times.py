#!/usr/bin/env python3
"""Observes how LibreOffice adds to a text that is a time of more than 24 hours, under the setting that converts only
what is not ambiguous.

`observe_long_times.py <output>` writes `text<TAB>formula<TAB>result` (`n:` and the 16 hexadecimal digits of the
number or what the cell shows of its error).
"""

import importlib.util
import os
import struct
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_conversion", Path(__file__).with_name("observe_conversion.py"))
source = Path(__file__).with_name("observe_conversion.py").read_text(encoding="utf-8")
namespace = {"__name__": "observe_conversion_lib", "__file__": str(Path(__file__).with_name("observe_conversion.py"))}
exec(compile(source.replace("\nmain()\n", "\n"), "observe_conversion.py", "exec"), namespace)
oracle, configure, shown, WORK = namespace["oracle"], namespace["configure"], namespace["shown"], namespace["WORK"]

TEXTS = ["25:00", "26:00", "27:30", "49:30", "100:00", "24:00", "23:59", "50:00:30", "30:15:10", "25:00:00", "1000:00", "10:30"]
FORMULAS = [
    "A1+1", "1+A1", "A1+0", "A1*1", "A1*1+1", "A1+2", "A1+A1", "SUM(A1;1)", "A1-(-1)", "A1/1+1", "A1+1+0", "(A1*1)+1",
    "A1+0.5", "A1+10", "0+A1", "-A1", "A1*2",
]


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="long_times_", dir=WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        configure(context, 2, False)
        document = oracle.new_document(desktop)
        sheet = document.Sheets.getByIndex(0)
        for row, text in enumerate(TEXTS):
            sheet.getCellByPosition(0, row).setFormula('="%s"' % text)
            for column, formula in enumerate(FORMULAS, start=1):
                sheet.getCellByPosition(column, row).setFormula("=" + formula.replace("A1", "A%d" % (row + 1)))
        document.calculateAll()
        with open(output, "w", encoding="utf-8") as out:
            for row, text in enumerate(TEXTS):
                for column, formula in enumerate(FORMULAS, start=1):
                    out.write("%s\t%s\t%s\n" % (text, formula, shown(sheet.getCellByPosition(column, row))))
        document.close(True)
    finally:
        oracle.kill_office(office)


main()
