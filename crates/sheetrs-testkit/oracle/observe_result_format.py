#!/usr/bin/env python3
"""Observes the number format that the office gives formulas in cells of the `General` format over
cells of each kind of format.

`observe_result_format.py <formulas> <output>`: `formulas` has one formula per line, as the API
writes it, without the `=`. Column `A` holds a cell of each format of `INPUTS`, the formulas go in
column `B`, and the package is saved as XLSX. Each line of the output is `the formula as XLSX writes
it<TAB>the code in en_US<TAB>the code in es_CO`.
"""

import html
import importlib.util
import os
import re
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)
import uno
from com.sun.star.lang import Locale

INPUTS = (
    ("0.00", 2.5),
    ("YYYY-MM-DD", 45000),
    ("HH:MM:SS", 0.5),
    ("0%", 0.25),
    ("[$€-407] #,##0.00", 3),
    ("# ?/?", 0.5),
    ("0.00E+00", 100),
    ("BOOLEAN", 1),
    ("General", 7),
    ("YYYY-MM-DD HH:MM", 45000.5),
)


def codes_of(path):
    package = zipfile.ZipFile(path)
    styles = package.read("xl/styles.xml").decode()
    custom = {int(i): html.unescape(c) for i, c in re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles)}
    xfs = styles.split("<cellXfs")[1].split("</cellXfs>")[0]
    ids = [int(re.search(r'numFmtId="(\d+)"', xf).group(1)) for xf in re.findall(r"<xf [^>]*>", xfs)]
    sheet = package.read("xl/worksheets/sheet1.xml").decode()
    found = []
    for attributes, formula in re.findall(r'<c r="B\d+"([^>]*)><f[^>]*>([^<]*)</f>', sheet):
        style = re.search(r' s="(\d+)"', attributes)
        number = ids[int(style.group(1))] if style else 0
        code = custom.get(number, "General" if number == 0 else f"#{number}")
        found.append((html.unescape(formula), code.replace("\\", "").replace("[$-409]", "")))
    return found


def observe(formulas, locale):
    os.environ["SHEETRS_ORACLE_LOCALE"] = locale
    with tempfile.TemporaryDirectory() as work:
        work = Path(work)
        pipe = f"format{uuid.uuid4().hex}"
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "log")
            desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
            document = oracle.new_document(desktop)
            sheet = document.Sheets.getByIndex(0)
            english = Locale("en", "US", "")
            numbers = document.NumberFormats
            for row, (code, value) in enumerate(INPUTS):
                cell = sheet.getCellByPosition(0, row)
                cell.Value = value
                key = numbers.queryKey(code, english, False)
                cell.NumberFormat = key if key >= 0 else numbers.addNew(code, english)
            for row, formula in enumerate(formulas):
                sheet.getCellByPosition(1, row).Formula = "=" + formula
            document.calculateAll()
            saved = work / "observed.xlsx"
            document.storeToURL(
                uno.systemPathToFileUrl(str(saved)),
                (oracle.property_value("FilterName", "Calc MS Excel 2007 XML"),),
            )
            return codes_of(saved)
        finally:
            oracle.kill_office(office)


def main():
    source, output = sys.argv[1:3]
    formulas = [line for line in Path(source).read_text().splitlines() if line]
    english = observe(formulas, "en-US")
    spanish = observe(formulas, "es-CO")
    assert len(english) == len(spanish) == len(formulas)
    lines = [f"{formula}\t{code}\t{other}\n" for (formula, code), (_, other) in zip(english, spanish)]
    Path(output).write_text("".join(lines))


if __name__ == "__main__":
    main()
