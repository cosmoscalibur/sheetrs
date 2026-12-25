#!/usr/bin/env python3
"""Observes what LibreOffice makes of the formulas of validations when lines are deleted or inserted.

`observe_rule_formulas.py <output>`: a package of XLSX holds two custom validations, over `A2:A10` with `A2>0` and over
`C2:C10` with `B1+$E$2+B$2+$E3>0`, for the changes of lines, and two others, over `A2:A5` with `B2+$E$2+A3>0` and over `D2:D5`
with `D2>1`, for copies and cuts, those to another, empty sheet `S2` read from it. The books of the changes within a sheet hold one sheet:
with a second one the office does not always adjust the formulas. The office loads each, applies each change and saves it as XLSX; each line of the output is
`change<TAB>areas<TAB>formula`, and then, after saving the same change as ODS, `base_change<TAB>cell`
for each cell that a validation counts its relative references from.
"""

import html
import importlib.util
import re
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
work = Path(tempfile.mkdtemp(prefix="rules_", dir=config.WORK))
book = work / "book.xlsx"
pasted = work / "pasted.xlsx"
across_book = work / "across.xlsx"
sheet = f'<worksheet xmlns="{MAIN}"><sheetData/><dataValidations count="2"><dataValidation type="custom" sqref="A2:A10"><formula1>A2&gt;0</formula1></dataValidation><dataValidation type="custom" sqref="C2:C10"><formula1>B1+$E$2+B$2+$E3&gt;0</formula1></dataValidation></dataValidations></worksheet>'
sheet_pasted = f'<worksheet xmlns="{MAIN}"><sheetData/><dataValidations count="2"><dataValidation type="custom" sqref="A2:A5"><formula1>B2+$E$2+A3&gt;0</formula1></dataValidation><dataValidation type="custom" sqref="D2:D5"><formula1>D2&gt;1</formula1></dataValidation></dataValidations></worksheet>'

# Two areas whose first by column and row is not the first one.
several_book = work / "several.xlsx"
sheet_several = f'<worksheet xmlns="{MAIN}"><sheetData/><dataValidations count="2"><dataValidation type="custom" sqref="D3:D5 A5:A10"><formula1>A3&gt;0</formula1></dataValidation><dataValidation type="custom" sqref="F3:F5 E5:E10"><formula1>A1&gt;1</formula1></dataValidation></dataValidations></worksheet>'


def package(path, sheet, empty=False):
    second_sheet = '<sheet name="S2" sheetId="2" r:id="rId2"/>' if empty else ""
    second_link = f'<Relationship Id="rId2" Type="{RELS}/worksheet" Target="worksheets/sheet2.xml"/>' if empty else ""
    second_type = '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' if empty else ""
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>{second_type}</Types>')
        z.writestr("_rels/.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/>{second_sheet}</sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/>{second_link}</Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", sheet)
        if empty:
            z.writestr("xl/worksheets/sheet2.xml", f'<worksheet xmlns="{MAIN}"><sheetData/></worksheet>')


package(book, sheet)
package(several_book, sheet_several)
package(pasted, sheet_pasted)
package(across_book, sheet_pasted, empty=True)
pipe = "p" + uuid.uuid4().hex[:8]
office = oracle.start_office(work, pipe)
try:
    context = oracle.connect(office, pipe, work / "soffice.log")
    desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
    lines = []

    def run(label, change, source=book, part=1):
        document = desktop.loadComponentFromURL(source.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        change(document.Sheets.getByIndex(0), document.Sheets)
        out = work / f"{label}.xlsx"
        document.storeToURL(out.as_uri(), (oracle.property_value("FilterName", "Calc Office Open XML"),))
        ods = work / f"{label}.ods"
        document.storeToURL(ods.as_uri(), (oracle.property_value("FilterName", "calc8"),))
        document.close(True)
        written = zipfile.ZipFile(out).read(f"xl/worksheets/sheet{part}.xml").decode()
        for element in re.findall(r"<dataValidation .*?</dataValidation>", written):
            area = re.search(r'sqref="([^"]+)"', element).group(1)
            formula = html.unescape(re.search(r"<formula1>([^<]*)</formula1>", element).group(1))
            lines.append(f"{label}\t{area}\t{formula}\n")
        content = zipfile.ZipFile(ods).read("content.xml").decode()
        bases = re.findall(r'table:base-cell-address="[^"]*\.([A-Z]+[0-9]+)"', content)
        lines.extend(f"base_{label}\t{cell}\n" for cell in sorted(set(bases)))

    run("load", lambda s, _: None)
    run("several", lambda s, _: None, several_book)
    run("several_insert4", lambda s, _: s.Rows.insertByIndex(3, 1), several_book)
    run("row1", lambda s, _: s.Rows.removeByIndex(0, 1))
    run("row2", lambda s, _: s.Rows.removeByIndex(1, 1))
    run("rows23", lambda s, _: s.Rows.removeByIndex(1, 2))
    run("colA", lambda s, _: s.Columns.removeByIndex(0, 1))
    run("insert2", lambda s, _: s.Rows.insertByIndex(1, 1))
    run("insert5", lambda s, _: s.Rows.insertByIndex(4, 1))
    from com.sun.star.table import CellAddress

    def address(column, row, sheet=0):
        cell = CellAddress()
        cell.Sheet, cell.Column, cell.Row = sheet, column, row
        return cell

    def copy(source, column, row):
        return lambda s, _: s.copyRange(address(column, row), s.getCellRangeByName(source).getRangeAddress())

    def move(source, column, row):
        return lambda s, _: s.moveRange(address(column, row), s.getCellRangeByName(source).getRangeAddress())

    for label, change in [
        ("copy_free", copy("A2:A5", 6, 9)),
        ("copy_part", copy("A3:A4", 6, 0)),
        ("copy_above", copy("A2:A5", 0, 0)),
        ("copy_over_rule", copy("A2:A3", 3, 2)),
        ("copy_blank_over_rule", copy("H2:H3", 3, 2)),
        ("cut_free", move("A2:A5", 6, 9)),
        ("cut_part", move("A2:A3", 6, 9)),
        ("cut_referenced", move("E2:E2", 7, 7)),
    ]:
        run(label, change, pasted)

    def across(source, column, row):
        return lambda s, sheets: sheets.getByIndex(1).copyRange(address(column, row, 1), s.getCellRangeByName(source).getRangeAddress())

    run("sheet_free", across("A3:A4", 6, 0), across_book, 2)
    run("sheet_top", across("A2:A3", 0, 0), across_book, 2)

    def cut_across(source, column, row):
        return lambda s, sheets: s.moveRange(address(column, row, 1), s.getCellRangeByName(source).getRangeAddress())

    run("cut_sheet", cut_across("A2:A3", 6, 9), across_book, 2)
    Path(sys.argv[1]).write_text("".join(lines), encoding="utf-8")
finally:
    oracle.kill_office(office)
