#!/usr/bin/env python3
"""Observes the width, visibility and optimal-width state that LibreOffice gives the first columns
of an XLSX sheet whose `<cols>` are odd, and the height of a row whose `ht` has no `customHeight`.

`observe_columns.py <output>`: `case<TAB>column 1..6 as width_1/100mm:hidden:optimal<TAB>row 1 height:optimal`.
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
ROW = '<sheetData><row r="1" ht="30"><c r="A1"><v>1</v></c></row><row r="2" ht="30" customHeight="1"><c r="A2"><v>1</v></c></row></sheetData>'
CASES = {
    "plain": '<cols><col min="1" max="2" width="20" customWidth="1"/></cols>',
    "no_min_max": '<cols><col width="20" customWidth="1"/></cols>',
    "min_only": '<cols><col min="2" width="20" customWidth="1"/></cols>',
    "max_only": '<cols><col max="2" width="20" customWidth="1"/></cols>',
    "min_zero": '<cols><col min="0" max="2" width="20" customWidth="1"/></cols>',
    "min_after_max": '<cols><col min="3" max="1" width="20" customWidth="1"/></cols>',
    "max_past_sheet": '<cols><col min="5" max="99999" width="20" customWidth="1"/></cols>',
    "two_cols": '<cols><col min="1" max="1" width="20" customWidth="1"/></cols><cols><col min="2" max="2" width="30" customWidth="1"/></cols>',
    "overlap_first_custom": '<cols><col min="1" max="3" width="20" customWidth="1"/><col min="2" max="4" width="40" customWidth="1"/></cols>',
    "overlap_first_plain": '<cols><col min="1" max="3" width="20"/><col min="2" max="4" width="40" customWidth="1"/></cols>',
    "hidden_no_width": '<cols><col min="1" max="2" hidden="1"/></cols>',
    "width_no_custom": '<cols><col min="1" max="2" width="20"/></cols>',
}


def package(path, cols):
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
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        )
        z.writestr("xl/worksheets/sheet1.xml", f'<?xml version="1.0"?><worksheet xmlns="{MAIN}">{cols}{ROW}</worksheet>')


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="columns_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for name, cols in CASES.items():
                path = work / f"{name}.xlsx"
                package(path, cols)
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                sheet = document.Sheets.getByIndex(0)
                columns = []
                for index in range(6):
                    column = sheet.Columns.getByIndex(index)
                    columns.append(f"{column.Width}:{int(not column.IsVisible)}:{int(column.OptimalWidth)}")
                rows = []
                for index in range(2):
                    row = sheet.Rows.getByIndex(index)
                    rows.append(f"{row.Height}:{int(row.OptimalHeight)}")
                out.write(f"{name}\t{' '.join(columns)}\t{' '.join(rows)}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
