#!/usr/bin/env python3
"""Observes where a dynamic array spills, and where its spill is blocked, in LibreOffice.

`observe_spill.py <output>`: each case of `CASES` is a sheet of an XLSX file whose cells are constants, formulas and
dynamic array formulas (`cm="1"`, an array formula of one cell that the file marks as dynamic). The office loads the
file and calculates every formula; each line of the output is `case<TAB>cell<TAB>value<TAB>formula` for the cells that
the case reads, the value as the office shows it (an error as its text) and its formula as the office holds it.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# (case, cells, cells to read); a cell is (address, "n:1" | "f:A1+1" | "d:SEQUENCE(3)")
CASES = [
    ("free_column", [("A1", "d:_xlfn.SEQUENCE(3)")], ["A1", "A2", "A3", "A4"]),
    ("free_row", [("A1", "d:_xlfn.SEQUENCE(1,3)")], ["A1", "B1", "C1", "D1"]),
    ("free_block", [("B2", "d:_xlfn.SEQUENCE(2,2)")], ["B2", "C2", "B3", "C3", "D3", "B4"]),
    ("reader_below", [("A1", "d:_xlfn.SEQUENCE(3)"), ("B1", "f:SUM(A1:A3)"), ("B2", "f:A2*10"), ("B5", "f:A3")], ["B1", "B2", "B5"]),
    ("reader_above_anchor", [("A3", "d:_xlfn.SEQUENCE(3)"), ("B1", "f:A4+0"), ("B2", "f:SUM(A3:A5)")], ["A3", "A4", "A5", "B1", "B2"]),
    ("last_row_fits", [("A1048574", "d:_xlfn.SEQUENCE(3)")], ["A1048574", "A1048575", "A1048576"]),
    ("last_row_passes", [("A1048575", "d:_xlfn.SEQUENCE(3)")], ["A1048575", "A1048576"]),
    ("last_row_single", [("A1048576", "d:_xlfn.SEQUENCE(2)")], ["A1048576"]),
    ("last_column_fits", [("XFB1", "d:_xlfn.SEQUENCE(1,3)")], ["XFB1", "XFC1", "XFD1"]),
    ("last_column_passes", [("XFC1", "d:_xlfn.SEQUENCE(1,3)")], ["XFC1", "XFD1"]),
    ("last_column_single", [("XFD1", "d:_xlfn.SEQUENCE(1,2)")], ["XFD1"]),
    ("overlap_second_dynamic", [("A1", "d:_xlfn.SEQUENCE(3)"), ("A2", "d:_xlfn.SEQUENCE(2)")], ["A1", "A2", "A3"]),
    ("overlap_first_below", [("A2", "d:_xlfn.SEQUENCE(2)"), ("A1", "d:_xlfn.SEQUENCE(3)")], ["A1", "A2", "A3"]),
    ("overlap_side_by_side", [("A1", "d:_xlfn.SEQUENCE(2,2)"), ("B2", "d:_xlfn.SEQUENCE(2)")], ["A1", "B1", "A2", "B2", "B3"]),
    ("overlap_inside_spill", [("A1", "d:_xlfn.SEQUENCE(3)"), ("A3", "d:_xlfn.SEQUENCE(1)")], ["A1", "A3"]),
    ("constant_below", [("A1", "d:_xlfn.SEQUENCE(3)"), ("A2", "n:5")], ["A1", "A2", "A3"]),
    ("formula_below", [("A1", "d:_xlfn.SEQUENCE(3)"), ("A3", "f:1+1")], ["A1", "A3"]),
    ("single_item", [("A1", "d:_xlfn.SEQUENCE(1)"), ("A2", "n:5")], ["A1", "A2"]),
    ("reads_own_spill", [("A1", "d:_xlfn.SEQUENCE(COUNTA(A1:A4)+2)")], ["A1", "A2", "A3"]),
    ("reads_below_spill", [("A1", "d:_xlfn.SEQUENCE(2)"), ("A5", "n:7"), ("B1", "d:A5:A6*2")], ["B1", "B2"]),
]


def column_number(letters):
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


def sheet_xml(cells):
    rows = {}
    for address, spec_text in cells:
        letters = "".join(c for c in address if c.isalpha())
        row = int(address[len(letters):])
        kind, content = spec_text.split(":", 1)
        if kind == "n":
            xml = f'<c r="{address}"><v>{content}</v></c>'
        elif kind == "f":
            xml = f'<c r="{address}"><f>{escape(content)}</f><v>0</v></c>'
        else:
            xml = f'<c r="{address}" cm="1"><f t="array" ref="{address}">{escape(content)}</f><v>0</v></c>'
        rows.setdefault(row, []).append((column_number(letters), xml))
    body = "".join(
        f'<row r="{row}">{"".join(xml for _, xml in sorted(cells))}</row>' for row, cells in sorted(rows.items())
    )
    return f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{body}</sheetData></worksheet>'


def package(path):
    count = len(CASES)
    names = "".join(f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"/>' for i, (name, _, _) in enumerate(CASES, start=1))
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, count + 1)
    )
    rels = "".join(
        f'<Relationship Id="rId{i}" Type="{RELS}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, count + 1)
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            f"{overrides}</Types>",
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>',
        )
        z.writestr("xl/workbook.xml", f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets>{names}</sheets></workbook>')
        for i, (_, cells, _) in enumerate(CASES, start=1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml(cells))


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="spill_", dir=config.WORK))
    book = work / "book.xlsx"
    package(book)
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = desktop.loadComponentFromURL(book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        document.calculateAll()
        with open(output, "w", encoding="utf-8") as out:
            for name, _, reads in CASES:
                sheet = document.Sheets.getByName(name)
                for address in reads:
                    cell = sheet.getCellRangeByName(address)
                    out.write(f"{name}\t{address}\t{cell.getString()}\t{cell.getFormula()}\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


main()
