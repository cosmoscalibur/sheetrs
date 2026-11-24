#!/usr/bin/env python3
"""Observes how LibreOffice names the parts of the sheets when it saves an XLSX package that it
loaded with sheets in parts that are not numbered in order.

`observe_parts.py <output>` writes `entry` lines: the entries of the saved package, then
`rel<TAB>Id<TAB>Target` for the sheet relationships of the workbook part, in the order of the tabs.
"""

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
PARTS = ["xl/worksheets/sheet7.xml", "xl/worksheets/sheet2.xml", "xl/data/foo.xml"]


def package(path):
    sheets = "".join(
        f'<sheet name="T{i + 1}" sheetId="{10 - i}" r:id="rId{i + 1}"/>' for i in range(len(PARTS))
    )
    rels = "".join(
        f'<Relationship Id="rId{i + 1}" Type="{RELS}/worksheet" Target="{part[3:]}"/>'
        for i, part in enumerate(PARTS)
    )
    overrides = "".join(
        f'<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for part in PARTS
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
            "xl/workbook.xml",
            f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets>{sheets}</sheets></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>',
        )
        for i, part in enumerate(PARTS):
            z.writestr(
                part,
                f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>{i + 1}</v></c></row></sheetData></worksheet>',
            )


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="parts_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        path = work / "in.xlsx"
        package(path)
        document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        # Added and deleted sheets, as the operations of the model do.
        document.Sheets.removeByName("T2")
        document.Sheets.insertNewByName("New", 2)
        saved = work / "out.xlsx"
        document.storeToURL(saved.as_uri(), (oracle.property_value("FilterName", oracle.SAVE_FILTERS["xlsx"]),))
        document.close(True)
        archive = zipfile.ZipFile(saved)
        with open(output, "w", encoding="utf-8") as out:
            for name in archive.namelist():
                out.write(f"entry\t{name}\n")
            workbook = archive.read("xl/workbook.xml").decode()
            out.write("sheets\t" + " ".join(re.findall(r'<sheet [^>]*>', workbook)) + "\n")
            for rel in re.findall(r"<Relationship [^>]*>", archive.read("xl/_rels/workbook.xml.rels").decode()):
                out.write("rel\t" + rel + "\n")
    finally:
        oracle.kill_office(office)


main()
