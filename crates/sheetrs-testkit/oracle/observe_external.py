#!/usr/bin/env python3
"""Observes how references to the cells of another document are calculated in LibreOffice from the cache that the file holds.

`observe_external.py <output>`: a package of XLSX holds an external link (`[1]`) to a document that does not exist, with the
cache of the sheet `Data` (`A1` is 5, `A2` is 7, `A3` is the text `x`, `B1` is `TRUE`, `A4` is the error `#N/A`), and in column `D`
one formula for each of `FORMULAS`. The office loads it and calculates every formula; each line of the output is
`formula<TAB>value<TAB>formula as the office holds it`.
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
FORMULAS = [
    "[1]Data!A1",
    "[1]Data!A1+[1]Data!A2",
    "SUM([1]Data!A1:A2)",
    "[1]Data!A3",
    "[1]Data!B1",
    "[1]Data!A4",
    "[1]Data!A9",
    "[1]Missing!A1",
    "[2]Data!A1",
    "SUM([1]Data!A1:A3)",
    "COUNT([1]Data!A1:A4)",
    "ISERROR([1]Data!A4)",
    "ROWS([1]Data!A1:A4)",
    "SUM([1]Missing!A1:A2)",
    "SUM([1]Data!A3)",
    "SUM([1]Data!A9)",
    "COUNT([1]Data!A3)",
    "COUNT([1]Data!A9)",
    "COUNTA([1]Data!A9)",
    "ISBLANK([1]Data!A9)",
    "[1]Data!A9&\"x\"",
    "SUM([1]Data!A2:A1)",
    "AVERAGE([1]Data!A1,[1]Data!A3)",
    "TYPE([1]Data!A3)",
    "TYPE([1]Data!A9)",
    "COUNTIF([1]Data!A1:A9,\"x\")",
    "TYPE([2]Data!A1)",
    "TYPE(([1]Data!A3))",
    "[1]!total",
    "SUM([1]!both)",
    "[1]!missing",
    "[1]Data!total",
]


def package(path):
    rows = {i + 1: f'<c r="D{i + 1}"><f>{escape(formula)}</f></c>' for i, formula in enumerate(FORMULAS)}
    body = "".join(f'<row r="{row}">{cells}</row>' for row, cells in sorted(rows.items()))
    sheet = f'<worksheet xmlns="{MAIN}"><sheetData>{body}</sheetData></worksheet>'
    link = (
        f'<externalLink xmlns="{MAIN}"><externalBook xmlns:r="{RELS}" r:id="rId1"><sheetNames><sheetName val="Data"/></sheetNames>'
        '<sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>5</v></cell><cell r="B1" t="b"><v>1</v></cell></row>'
        '<row r="2"><cell r="A2"><v>7</v></cell></row><row r="3"><cell r="A3" t="str"><v>x</v></cell></row>'
        '<row r="4"><cell r="A4" t="e"><v>#N/A</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>'
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>',
        )
        z.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>'
            '<externalReferences><externalReference r:id="rId2"/></externalReferences></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{RELS}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>',
        )
        z.writestr("xl/worksheets/sheet1.xml", sheet)
        z.writestr("xl/externalLinks/externalLink1.xml", link)
        z.writestr(
            "xl/externalLinks/_rels/externalLink1.xml.rels",
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/externalLinkPath" Target="file:///nowhere/other.xlsx" TargetMode="External"/></Relationships>',
        )


def main():
    work = Path(tempfile.mkdtemp(prefix="external_", dir=config.WORK))
    book = work / "book.xlsx"
    package(book)
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = desktop.loadComponentFromURL(book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        document.calculateAll()
        sheet = document.Sheets.getByIndex(0)
        with open(sys.argv[1], "w", encoding="utf-8") as out:
            for row, formula in enumerate(FORMULAS, 1):
                cell = sheet.getCellRangeByName(f"D{row}")
                out.write(f"{formula}\t{cell.getString()}\t{cell.getFormula()}\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


main()
