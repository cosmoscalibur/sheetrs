#!/usr/bin/env python3
"""Observes what LibreOffice makes of the cell of type `e` of an XLSX worksheet for each text it holds.

`observe_errors.py <cases> <output>`: `cases` has one text per line (written as it goes in `<v>`,
with XML escapes, `<empty>` for no text); the output has `text<TAB>formula<TAB>shown<TAB>error_code`
with the formula of the cell in the grammar of the API (empty when it has none), the text it shows and
the number of its error.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle


def xlsx(path, texts):
    rows = "".join(
        f'<row r="{i + 1}"><c r="A{i + 1}" t="e"><v>{"" if t == "<empty>" else t}</v></c></row>'
        for i, t in enumerate(texts)
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/workbook.xml",
            f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        )
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>',
        )


def main():
    cases, output = sys.argv[1:3]
    texts = [line for line in Path(cases).read_text(encoding="utf-8").split("\n") if line != ""]
    work = Path(tempfile.mkdtemp(prefix="errors_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        path = work / "errors.xlsx"
        xlsx(path, texts)
        document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        sheet = document.Sheets.getByIndex(0)
        with open(output, "w", encoding="utf-8") as out:
            for i, text in enumerate(texts):
                cell = sheet.getCellByPosition(0, i)
                formula = cell.getFormula()
                formula = formula if formula.startswith("=") else ""
                out.write(f"{text}\t{formula}\t{cell.getString()}\t{cell.getError()}\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


main()
