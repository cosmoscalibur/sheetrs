#!/usr/bin/env python3
"""Observes the serial number that LibreOffice gives the cell of type `d` of an XLSX worksheet for
dates before year 1.

`observe_dates.py <output>` writes `date<TAB>serial`, one line for each date of the grid: the first
and last day of the years -5000 to 5 in steps, and the days around the end of February.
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


def dates():
    out = []
    years = list(range(-40, 6)) + list(range(-5000, -40, 37)) + [-32768, -32767, -4712, -4713, -2020, -400, -401, -399, -100, -101, -99]
    for year in sorted(set(years)):
        if year == 0:
            continue
        for mmdd in ("01-01", "02-28", "02-29", "03-01", "12-31"):
            out.append(f"{year:05d}-{mmdd}" if year > 0 else f"-{-year:04d}-{mmdd}")
    return out


def main():
    output = sys.argv[1]
    texts = dates()
    rows = "".join(
        f'<row r="{i + 1}"><c r="A{i + 1}" t="d"><v>{t}</v></c></row>' for i, t in enumerate(texts)
    )
    work = Path(tempfile.mkdtemp(prefix="dates_", dir=config.WORK))
    path = work / "d.xlsx"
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
        z.writestr("xl/worksheets/sheet1.xml", f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>')
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        sheet = document.Sheets.getByIndex(0)
        with open(output, "w", encoding="utf-8") as out:
            for i, t in enumerate(texts):
                out.write(f"{t}\t{sheet.getCellByPosition(0, i).getValue()!r}\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


main()
