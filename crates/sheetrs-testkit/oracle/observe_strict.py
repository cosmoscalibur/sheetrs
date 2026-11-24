#!/usr/bin/env python3
"""Observes whether LibreOffice reads a package of Strict Open XML (the namespaces
`http://purl.oclc.org/ooxml/...`), or parts of it, and what it reads.

`observe_strict.py <output>` writes `case<TAB>loaded<TAB>sheet names<TAB>A1 of each sheet<TAB>B1`.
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

T_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
T_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
S_MAIN = "http://purl.oclc.org/ooxml/spreadsheetml/main"
S_RELS = "http://purl.oclc.org/ooxml/officeDocument/relationships"
# (workbook namespace, workbook relationships namespace, sheet namespace, relationship type namespace)
CASES = {
    "transitional": (T_MAIN, T_RELS, T_MAIN, T_RELS),
    "strict_all": (S_MAIN, S_RELS, S_MAIN, S_RELS),
    "strict_sheet_only": (T_MAIN, T_RELS, S_MAIN, T_RELS),
    "strict_workbook_only": (S_MAIN, S_RELS, T_MAIN, S_RELS),
    "strict_types_transitional_parts": (T_MAIN, T_RELS, T_MAIN, S_RELS),
}


def package(path, workbook_ns, workbook_rels, sheet_ns, type_ns):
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
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{type_ns}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/workbook.xml",
            f'<?xml version="1.0"?><workbook xmlns="{workbook_ns}" xmlns:r="{workbook_rels}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{type_ns}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        )
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<?xml version="1.0"?><worksheet xmlns="{sheet_ns}"><sheetData><row r="1"><c r="A1"><v>7</v></c><c r="B1" t="str"><f>A1+1</f><v>x</v></c></row></sheetData></worksheet>',
        )


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="strict_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for name, parts in CASES.items():
                path = work / f"{name}.xlsx"
                package(path, *parts)
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                if document is None:
                    out.write(f"{name}\tno\t\t\t\n")
                    continue
                sheets = document.Sheets
                names = list(sheets.ElementNames)
                a1 = [sheets.getByIndex(i).getCellByPosition(0, 0).getString() for i in range(len(names))]
                b1 = [sheets.getByIndex(i).getCellByPosition(1, 0).getFormula() for i in range(len(names))]
                out.write(f"{name}\tyes\t{'|'.join(names)}\t{'|'.join(a1)}\t{'|'.join(b1)}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
