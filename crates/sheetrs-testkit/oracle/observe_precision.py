#!/usr/bin/env python3
"""Observes what precision as shown (`CalcAsShown`) rounds in LibreOffice.

`observe_precision.py <cases> <output>`: each line of `cases` is `number format<TAB>number`, a code as XLSX writes it
(`General` for none) and a number as text. A package of XLSX holds one row for each case: `A` is the number as a
constant in a cell of the format, `B` is `A*1` in a cell of the format, `C` is `A*3`, `D` is `SUM(A:B)`, `E` is
`SUBTOTAL(9,A:B)` and `F` is `_xlfn.AGGREGATE(9,6,A:B)`, all of the general format. The office loads it as three variants: `off`, with `fullPrecision` in the file, `file`, where the
file says `fullPrecision="0"`, and `property`, where the property `CalcAsShown` is set after the load; it calculates
every formula and each line of the output is `variant<TAB>row<TAB>A<TAB>B<TAB>C<TAB>D<TAB>E<TAB>F` with the values as numbers.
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


def package(path, cases, calc):
    codes = sorted({code for code, _ in cases if code != "General"})
    ids = {code: 164 + at for at, code in enumerate(codes)}
    formats = "".join(f'<numFmt numFmtId="{ids[code]}" formatCode="{escape(code, {chr(34): "&quot;"})}"/>' for code in codes)
    xfs = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' + "".join(
        f'<xf numFmtId="{ids[code]}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' for code in codes
    )
    style = {code: at + 1 for at, code in enumerate(codes)}
    style["General"] = 0
    styles = (
        f'<?xml version="1.0"?><styleSheet xmlns="{MAIN}"><numFmts count="{len(codes)}">{formats}</numFmts>'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f'<cellXfs count="{len(codes) + 1}">{xfs}</cellXfs></styleSheet>'
    )
    rows = []
    for at, (code, number) in enumerate(cases):
        row, s = at + 1, style[code]
        rows.append(
            f'<row r="{row}"><c r="A{row}" s="{s}"><v>{number}</v></c>'
            f'<c r="B{row}" s="{s}"><f>A{row}*1</f></c><c r="C{row}"><f>A{row}*3</f></c>'
            f'<c r="D{row}"><f>SUM(A{row}:B{row})</f></c>'
            f'<c r="E{row}"><f>SUBTOTAL(9,A{row}:B{row})</f></c><c r="F{row}"><f>_xlfn.AGGREGATE(9,6,A{row}:B{row})</f></c></row>'
        )
    sheet = f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{"".join(rows)}</sheetData></worksheet>'
    workbook = f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>{calc}</workbook>'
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


def main():
    cases_path, output = sys.argv[1:3]
    cases = [tuple(line.split("\t", 1)) for line in config.read_lines(cases_path)]
    work = Path(tempfile.mkdtemp(prefix="precision_", dir=config.WORK))
    off, file = work / "off.xlsx", work / "file.xlsx"
    package(off, cases, "")
    package(file, cases, '<calcPr fullPrecision="0"/>')
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for variant, path in (("off", off), ("file", file), ("property", off)):
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                if variant == "property":
                    document.setPropertyValue("CalcAsShown", True)
                document.calculateAll()
                sheet = document.Sheets.getByIndex(0)
                for row in range(len(cases)):
                    values = [repr(sheet.getCellRangeByName(f"{column}{row + 1}").getValue()) for column in "ABCDEF"]
                    out.write(f"{variant}\t{row}\t" + "\t".join(values) + "\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
