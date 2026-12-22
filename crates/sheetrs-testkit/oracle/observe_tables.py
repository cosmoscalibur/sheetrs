#!/usr/bin/env python3
"""Observes how structured references of a table part are calculated in LibreOffice.

`observe_tables.py <output>`: a package of XLSX holds the table `Table1` over `A1:B4` (the headers `Col` and `Col2`, three rows
of numbers) and, in column `D`, one formula for each reference of `FORMULAS`. The office loads it and calculates every
formula; each line of the output is `formula<TAB>value<TAB>formula as the office holds it`, and the last line
`database ranges<TAB>` and the names the office made of the table parts.
"""

import importlib.util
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
work = Path(tempfile.mkdtemp(prefix="probe_", dir=config.WORK))
book = work / "b.xlsx"
FORMULAS = ["SUM(Table1[Col])","Table1[[#This Row],[Col2]]*2","Table1[@Col2]","Table1[[#Headers],[Col]]","SUM(Table1[#All])","ROWS(Table1)","SUM(Table1[[Col]:[Col2]])","Table1[Col]","COUNTA(Table1[#Headers])","SUM(Table1[[#Data],[Col2]])","INDEX(Table1[Col],2)","SUM(Table1[[#Totals],[Col]])","sum(table1[col])","SUM(Table1[Nope])","SUM(Table1[[#Data],[#Totals],[Col]])","SUM(Table1[[#Headers],[#Data],[Col2]])","SUM(Table1[])","SUM(Table1[[Col2]])","Table1[#This Row]","SUM(Nada[Col])","Nada[Col]","Table1[[#This Row],[Col2]]*2"]
rows = {1:[("A","s","Col"),("B","s","Col2")],2:[("A","n","1"),("B","n","10")],3:[("A","n","2"),("B","n","20")],4:[("A","n","3"),("B","n","30")]}
for i,f in enumerate(FORMULAS):
    rows.setdefault(i+1,[]).append(("D","f",f))
body=""
for r in sorted(rows):
    cs=""
    for col,k,v in rows[r]:
        ref=f"{col}{r}"
        if k=="s": cs+=f'<c r="{ref}" t="inlineStr"><is><t>{v}</t></is></c>'
        elif k=="n": cs+=f'<c r="{ref}"><v>{v}</v></c>'
        else: cs+=f'<c r="{ref}"><f>{v}</f></c>'
    body+=f'<row r="{r}">{cs}</row>'
sheet=f'<worksheet xmlns="{MAIN}" xmlns:r="{RELS}"><sheetData>{body}</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>'
table=f'<table xmlns="{MAIN}" id="1" name="Table1" displayName="Table1" ref="A1:B4" totalsRowShown="0"><autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="Col"/><tableColumn id="2" name="Col2"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>'
with zipfile.ZipFile(book,"w") as z:
    z.writestr("[Content_Types].xml",'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>')
    z.writestr("_rels/.rels",f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
    z.writestr("xl/workbook.xml",f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>')
    z.writestr("xl/_rels/workbook.xml.rels",f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
    z.writestr("xl/worksheets/sheet1.xml",sheet)
    z.writestr("xl/worksheets/_rels/sheet1.xml.rels",f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/table" Target="../tables/table1.xml"/></Relationships>')
    z.writestr("xl/tables/table1.xml",table)
pipe = "p" + uuid.uuid4().hex[:8]
office = oracle.start_office(work, pipe)
try:
    context = oracle.connect(office, pipe, work / "soffice.log")
    desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
    document = desktop.loadComponentFromURL(book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
    sheet = document.Sheets.getByIndex(0)
    document.calculateAll()
    with open(sys.argv[1], "w", encoding="utf-8") as out:
        for r, f in enumerate(FORMULAS, 1):
            c = sheet.getCellRangeByName(f"D{r}")
            out.write(f"{f}\t{c.getString()}\t{c.getFormula()}\n")
        out.write("database ranges\t" + ",".join(document.DatabaseRanges.ElementNames) + "\n")
    document.close(True)

    # What the formulas of the first two columns give after an edit, each on a document of its own.
    with open(sys.argv[1], "a", encoding="utf-8") as out:
        for edit in ("header renamed", "data rows deleted", "column inserted"):
            document = desktop.loadComponentFromURL(book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
            sheet = document.Sheets.getByIndex(0)
            asked = ["SUM(Table1[Col])", "ROWS(Table1)", "SUM(Table1[#All])"]
            if edit == "header renamed":
                asked.append("SUM(Table1[Nuevo])")
                sheet.getCellRangeByName("A1").setString("Nuevo")
            elif edit == "data rows deleted":
                sheet.Rows.removeByIndex(1, 3)
            else:
                asked.append("SUM(Table1[Column2])")
                sheet.Columns.insertByIndex(1, 1)
            for row, formula in enumerate(asked, 1):
                cell = sheet.getCellRangeByName(f"H{row}")
                cell.setFormula(f"={formula}")
                document.calculateAll()
                out.write(f"after:{edit}\t{formula}\t{cell.getString()}\n")
            document.close(True)
finally:
    oracle.kill_office(office)
