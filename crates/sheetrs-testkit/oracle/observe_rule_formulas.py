#!/usr/bin/env python3
"""Observes what LibreOffice makes of the formulas of validations when lines are deleted or inserted.

`observe_rule_formulas.py <output>`: a package of XLSX holds two custom validations, over `A2:A10` with `A2>0` and over
`C2:C10` with `B1+$E$2+B$2+$E3>0`. The office loads it, applies each change and saves it as XLSX; each line of the output is
`change<TAB>first cell of the area<TAB>formula`.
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
sheet = f'<worksheet xmlns="{MAIN}"><sheetData/><dataValidations count="2"><dataValidation type="custom" sqref="A2:A10"><formula1>A2&gt;0</formula1></dataValidation><dataValidation type="custom" sqref="C2:C10"><formula1>B1+$E$2+B$2+$E3&gt;0</formula1></dataValidation></dataValidations></worksheet>'
with zipfile.ZipFile(book, "w") as z:
    z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    z.writestr("_rels/.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
    z.writestr("xl/workbook.xml", f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>')
    z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
    z.writestr("xl/worksheets/sheet1.xml", sheet)
pipe = "p" + uuid.uuid4().hex[:8]
office = oracle.start_office(work, pipe)
try:
    context = oracle.connect(office, pipe, work / "soffice.log")
    desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
    lines = []

    def run(label, change):
        document = desktop.loadComponentFromURL(book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        change(document.Sheets.getByIndex(0))
        out = work / f"{label}.xlsx"
        document.storeToURL(out.as_uri(), (oracle.property_value("FilterName", "Calc Office Open XML"),))
        document.close(True)
        written = zipfile.ZipFile(out).read("xl/worksheets/sheet1.xml").decode()
        for element in re.findall(r"<dataValidation .*?</dataValidation>", written):
            area = re.search(r'sqref="([A-Z0-9]+)', element).group(1)
            formula = html.unescape(re.search(r"<formula1>([^<]*)</formula1>", element).group(1))
            lines.append(f"{label}\t{area}\t{formula}\n")

    run("load", lambda s: None)
    run("row1", lambda s: s.Rows.removeByIndex(0, 1))
    run("row2", lambda s: s.Rows.removeByIndex(1, 1))
    run("rows23", lambda s: s.Rows.removeByIndex(1, 2))
    run("colA", lambda s: s.Columns.removeByIndex(0, 1))
    run("insert2", lambda s: s.Rows.insertByIndex(1, 1))
    run("insert5", lambda s: s.Rows.insertByIndex(4, 1))
    Path(sys.argv[1]).write_text("".join(lines), encoding="utf-8")
finally:
    oracle.kill_office(office)
