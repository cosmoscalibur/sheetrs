#!/usr/bin/env python3
"""Observes how LibreOffice reads a text as a number under each setting of the conversion from text
to number of the configuration of the application.

`observe_conversion.py <output>` writes `mode<TAB>empty_as_zero<TAB>text<TAB>formula<TAB>result` for
each setting (`Syntax/StringConversion` 0 to 3 and `Syntax/EmptyStringAsZero`), each text in a
formula cell (`="text"`) and each formula that reads that cell; the result is `n:` and the 16 hex
digits of the number, `s:` and the text, or `e:` and what the cell shows of its error. The texts and
the formulas are in `texts()` and `FORMULAS`.
"""

import importlib.util
import os
import struct
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)
WORK = Path(os.environ.get("SHEETRS_WORK", "/home/cosmoscalibur/.cache/sheetrs-work"))
SYNTAX = "/org.openoffice.Office.Calc/Formula/Syntax"

# The formulas of the operators and of a condition, in the grammar of the API, that read A1.
FORMULAS = ["A1+1", "-A1", "A1*1", "IF(A1;1;2)", "NOT(A1)", "A1&\"x\""]


def texts():
    return [
        "", " ", "abc", "5", "-5", "+5", "005", "5 ", " 5", "\t5", "5\t", "5.", "5.0", ".5", "1e3", "1E3",
        "1e+3", "1e-3", "1.5e3", "1e", "0x10", "1 000", "1,000", "1,5", "TRUE", "false", "5%", "5-",
        "(5)", "$5", "1/2/2020", "2020-01-05", "2020-1-5", "2020-001-05", "2020-13-01", "2020-02-30",
        "1900-02-29", "0001-01-01", "1582-10-10", "20-01-05", "20200-01-01", "2020-01-05T10:30:00",
        "2020-01-05 10:30", "2020-01-05t10:30", "2020-01-05T24:00:00", "2020-01-05T10:30:00Z",
        "10:30", "10:30:15", "10:30:15.5", "10:30.5", "10:60", "10:30:60", "25:00", "100:00",
        "1:5", "0:0", "-10:30", "12:00:00 AM", "20200105", "1e309", "1e-400", "5e+3", "007", "-0",
        "NaN", "inf", "+", ".",
    ]


def shown(cell):
    if cell.getError() != 0:
        return "e:" + cell.getString()
    from com.sun.star.table.CellContentType import FORMULA, TEXT
    if cell.getType() == TEXT or (cell.getType() == FORMULA and cell.FormulaResultType2 == 2):
        return "s:" + cell.getString()
    return "n:" + struct.pack(">d", cell.getValue()).hex()


def escaped(text):
    return text.replace("\\", "\\\\").replace("\t", "\\t")


def configure(context, mode, empty_as_zero):
    provider = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.configuration.ConfigurationProvider", context
    )
    node = provider.createInstanceWithArguments(
        "com.sun.star.configuration.ConfigurationUpdateAccess",
        (oracle.property_value("nodepath", SYNTAX),),
    )
    node.setPropertyValue("StringConversion", mode)
    node.setPropertyValue("EmptyStringAsZero", empty_as_zero)
    node.commitChanges()


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="conversion_", dir=WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for mode in range(4):
                for empty_as_zero in (False, True):
                    configure(context, mode, empty_as_zero)
                    document = oracle.new_document(desktop)
                    sheet = document.Sheets.getByIndex(0)
                    for row, text in enumerate(texts()):
                        sheet.getCellByPosition(0, row).setFormula('="%s"' % text.replace('"', '""'))
                        for column, formula in enumerate(FORMULAS, start=1):
                            sheet.getCellByPosition(column, row).setFormula(
                                "=" + formula.replace("A1", "A%d" % (row + 1))
                            )
                    document.calculateAll()
                    for row, text in enumerate(texts()):
                        for column, formula in enumerate(FORMULAS, start=1):
                            out.write(
                                "%d\t%d\t%s\t%s\t%s\n"
                                % (mode, empty_as_zero, escaped(text), formula, escaped(shown(sheet.getCellByPosition(column, row))))
                            )
                    document.close(True)
    finally:
        oracle.kill_office(office)


main()
