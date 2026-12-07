#!/usr/bin/env python3
"""Observes what `CELL("format")`, `CELL("color")` and `CELL("parentheses")` give for a cell of each
number format of an XLSX file.

`observe_cell_format.py <codes> <output>`: `codes` has one number format per line, a code as XLSX
writes it or `#<id>` for a built-in format of XLSX. A package of XLSX holds a cell with a number for
each, with its code in `styles.xml`, and the office loads it and calculates the three calls over
each cell. Each line of the output is `code<TAB>the code the office shows for the cell<TAB>its type
(the bits of `NumberFormat`)<TAB>format<TAB>color<TAB>parentheses`.
"""

import importlib.util
import os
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
from com.sun.star.sheet.FormulaResult import STRING

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
KINDS = ("format", "color", "parentheses")


def package(path, codes):
    custom = [code for code in codes if not code.startswith("#")]
    ids = {code: 164 + at for at, code in enumerate(custom)}
    formats = "".join(f'<numFmt numFmtId="{ids[code]}" formatCode="{escape(code, {chr(34): "&quot;"})}"/>' for code in custom)
    xfs = "".join(
        f'<xf numFmtId="{code[1:] if code.startswith("#") else ids[code]}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        for code in codes
    )
    styles = (
        f'<?xml version="1.0"?><styleSheet xmlns="{MAIN}"><numFmts count="{len(custom)}">{formats}</numFmts>'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f'<cellXfs count="{len(codes)}">{xfs}</cellXfs></styleSheet>'
    )
    rows = []
    for at in range(len(codes)):
        cells = f'<c r="A{at + 1}" s="{at}"><v>45000.5</v></c>'
        for column, kind in zip("BCD", KINDS):
            cells += f'<c r="{column}{at + 1}"><f>CELL("{kind}",A{at + 1})</f></c>'
        rows.append(f'<row r="{at + 1}">{cells}</row>')
    sheet = f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{"".join(rows)}</sheetData></worksheet>'
    workbook = f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/></Relationships>',
        )
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/worksheets/sheet1.xml", sheet)


def observation(cell):
    if cell.getError():
        return f"e{cell.getError()}"
    if cell.FormulaResultType2 == STRING:
        return cell.getString()
    return f"{cell.getValue():g}"


def main():
    codes_path, output = sys.argv[1:3]
    codes = [line.rstrip("\n") for line in Path(codes_path).read_text(encoding="utf-8").split("\n") if line != ""]
    work = Path(tempfile.mkdtemp(prefix="cell_format_", dir=config.WORK))
    book = work / "book.xlsx"
    package(book, codes)
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = desktop.loadComponentFromURL(book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        document.calculateAll()
        sheet = document.Sheets.getByIndex(0)
        with open(output, "w", encoding="utf-8") as out:
            for row, code in enumerate(codes):
                key = sheet.getCellByPosition(0, row).NumberFormat
                entry = document.NumberFormats.getByKey(key)
                values = [observation(sheet.getCellByPosition(1 + col, row)) for col in range(3)]
                out.write(f"{code}\t{entry.FormatString}\t{entry.Type}\t" + "\t".join(values) + "\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
