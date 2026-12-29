#!/usr/bin/env python3
"""Observes what `LibreOffice` leaves around the cells of an XLSX sheet when lines are deleted or
inserted.

`observe_frame_parts.py <output>` puts `data/frame_lines_sheet.xml` in a package of one sheet (with
more sheets the office does not always adjust the formulas of validations), applies each change and
saves as XLSX. Each line of the output is `change<TAB>item`, the items sorted: the areas of merged
cells, filters, hyperlinks, conditional formats and validations, their formulas and the page breaks.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.etree import ElementTree

here = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("oracle", here / "oracle.py")
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "application/vnd.openxmlformats-officedocument.spreadsheetml"
CASES = [
    ("delete_rows", 0, 1),
    ("delete_rows", 3, 4),
    ("delete_rows", 9, 3),
    ("delete_rows", 14, 8),
    ("delete_columns", 0, 1),
    ("delete_columns", 1, 7),
    ("insert_rows", 0, 1),
    ("insert_rows", 10, 2),
    ("insert_columns", 0, 1),
    ("insert_columns", 6, 1),
]


def package(path, sheet):
    parts = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'<Override PartName="/xl/workbook.xml" ContentType="{TYPES}.sheet.main+xml"/>'
        f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{TYPES}.worksheet+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{PACKAGE}"><Relationship Id="rId1" '
        f'Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets>'
        '<sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{PACKAGE}"><Relationship Id="rId1" '
        f'Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        "xl/worksheets/sheet1.xml": sheet,
        "xl/worksheets/_rels/sheet1.xml.rels": f'<Relationships xmlns="{PACKAGE}"><Relationship Id="rId1" '
        f'Type="{RELS}/hyperlink" Target="https://example.com/a" TargetMode="External"/></Relationships>',
    }
    with zipfile.ZipFile(path, "w") as archive:
        for name, text in parts.items():
            archive.writestr(name, text)


def items(path):
    root = ElementTree.fromstring(zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml"))
    found = []
    for element in root.iter():
        name = element.tag.rsplit("}", 1)[-1]
        formulas = " ".join(
            child.text or ""
            for child in element.iter()
            if child.tag.rsplit("}", 1)[-1] in ("formula", "formula1")
        )
        if name in ("mergeCell", "autoFilter"):
            found.append(f"{name} {element.get('ref')}")
        elif name == "hyperlink":
            found.append(f"{name} {element.get('ref')}")
        elif name in ("conditionalFormatting", "dataValidation"):
            found.append(f"{name} {element.get('sqref')} {formulas}")
        elif name in ("rowBreaks", "colBreaks"):
            found += [f"{name} {break_.get('id')}" for break_ in element]
    return sorted(found)


def main():
    target = Path(sys.argv[1])
    pipe = f"sheetrs_parts_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-parts-") as directory:
        work = Path(directory)
        source = work / "source.xlsx"
        package(source, (here.parent / "data" / "frame_lines_sheet.xml").read_text())
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            lines = []
            for change, first, count in CASES:
                document = desktop.loadComponentFromURL(
                    source.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
                )
                sheet = document.Sheets.getByIndex(0)
                action, axis = change.split("_")
                axis = sheet.Rows if axis == "rows" else sheet.Columns
                (axis.insertByIndex if action == "insert" else axis.removeByIndex)(first, count)
                saved = work / "saved.xlsx"
                document.storeToURL(
                    saved.as_uri(),
                    (oracle.property_value("FilterName", "Calc Office Open XML"),),
                )
                document.close(True)
                lines += [f"{change} {first} {count}\t{item}" for item in items(saved)]
            target.write_text("\n".join(lines) + "\n", encoding="utf-8")
        finally:
            oracle.kill_office(office)


main()
