#!/usr/bin/env python3
"""Observes what LibreOffice makes of the cells of a data table (`<f t="dataTable">`) of an XLSX part.

`observe_datatable.py <output>` writes `variant<TAB>cell<TAB>type<TAB>formula<TAB>value` for each cell of the
area the table fills, as the office holds it after the load.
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


def n(address, value):
    return f'<c r="{address}"><v>{value}</v></c>'


def f(address, text, value):
    return f'<c r="{address}"><f>{text}</f><v>{value}</v></c>'


def table(address, attributes, value=0):
    return f'<c r="{address}"><f t="dataTable" {attributes}/><v>{value}</v></c>'


# name: (rows, area)
VARIANTS = {
    # Values down column A, formula above the results, one input cell.
    "column": (
        {
            1: n("A1", 10),
            2: f("B2", "A1*2", 20),
            3: n("A3", 1) + table("B3", 'ref="B3:B5" dt2D="0" dtr="0" r1="A1"', 2),
            4: n("A4", 2) + n("B4", 4),
            5: n("A5", 3) + n("B5", 6),
        },
        "B3:B5",
    ),
    "row": (
        {
            1: n("A1", 10),
            2: n("C2", 1) + n("D2", 2) + n("E2", 3),
            3: f("B3", "A1*2", 20) + table("C3", 'ref="C3:E3" dt2D="0" dtr="1" r1="A1"', 2) + n("D3", 4) + n("E3", 6),
        },
        "C3:E3",
    ),
    "two_dimensions": (
        {
            1: n("A1", 1) + n("A2", 1),
            4: f("B4", "A1+A2", 2) + n("C4", 1) + n("D4", 2),
            5: n("B5", 10) + table("C5", 'ref="C5:D6" dt2D="1" dtr="1" r1="A1" r2="A2"', 11) + n("D5", 12),
            6: n("B6", 20) + n("C6", 21) + n("D6", 22),
        },
        "C5:D6",
    ),
    "no_inputs": (
        {1: n("A1", 10), 2: table("B2", 'ref="B2:B3"', 7) + "", 3: n("B3", 8)},
        "B2:B3",
    ),
    "bad_input": (
        {1: n("A1", 10), 2: table("B2", 'ref="B2:B3" r1="ZZZZ99999"', 7), 3: n("B3", 8)},
        "B2:B3",
    ),
    "deleted_input": (
        {1: n("A1", 10), 2: table("B2", 'ref="B2:B3" dt2D="0" dtr="0" r1="A1" del1="1"', 7), 3: n("B3", 8)},
        "B2:B3",
    ),
}


def package(path, rows):
    body = "".join(f'<row r="{r}">{cells}</row>' for r, cells in sorted(rows.items()))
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
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{body}</sheetData></worksheet>',
        )


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="datatable_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for name, (rows, area) in VARIANTS.items():
                path = work / f"{name}.xlsx"
                package(path, rows)
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                if document is None:
                    out.write(f"{name}\t-\tno document\t\t\n")
                    continue
                sheet = document.Sheets.getByIndex(0)
                cells = sheet.getCellRangeByName(area)
                address = cells.RangeAddress
                for row in range(address.StartRow, address.EndRow + 1):
                    for col in range(address.StartColumn, address.EndColumn + 1):
                        cell = sheet.getCellByPosition(col, row)
                        label = cell.AbsoluteName.split(".")[-1].replace("$", "")
                        out.write(f"{name}\t{label}\t{cell.getType().value}\t{cell.getFormula()}\t{cell.getValue()}\n")
                # The text the office writes for those cells in each format.
                for key, filter_name in (("xlsx", oracle.SAVE_FILTERS["xlsx"]), ("ods", oracle.SAVE_FILTERS["ods"])):
                    saved = work / f"{name}_saved.{key}"
                    document.storeToURL(saved.as_uri(), (oracle.property_value("FilterName", filter_name),))
                    archive = zipfile.ZipFile(saved)
                    part = "xl/worksheets/sheet1.xml" if key == "xlsx" else "content.xml"
                    marker = "<f" if key == "xlsx" else "table:formula="
                    found = [piece for piece in re.findall(r"<f[^>]*>[^<]*</f>|table:formula=\"[^\"]*\"", archive.read(part).decode())]
                    out.write(f"{name}\t-\t{key}\t{' '.join(found)}\t\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
