#!/usr/bin/env python3
"""Observes where a dynamic array spills, and where its spill is blocked, in LibreOffice.

`observe_spill.py <output>`: each case of `CASES` is a sheet whose cells are constants, formulas and dynamic arrays
(arrays of one cell). It is written as an XLSX, where `cm="1"` marks the array and the office reads it as an array of one
cell that gives its first item, and as an ODS, where the office takes an array formula of one cell cached as `#SPILL!`
for a dynamic array and spills it. The office loads each file and calculates every formula; each line of the output is
`format<TAB>case<TAB>cell<TAB>value<TAB>formula` for the cells that the case reads, with the value as the office shows it
and its formula as the office holds it. The last cases edit a cell next to an array and read the array again.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# (case, cells, cells to read); a cell is (address, "n:1" | "f:A1+1" | "d:SEQUENCE(3)")
CASES = [
    ("free_column", [("A1", "d:_xlfn.SEQUENCE(3)")], ["A1", "A2", "A3", "A4"]),
    ("free_row", [("A1", "d:_xlfn.SEQUENCE(1,3)")], ["A1", "B1", "C1", "D1"]),
    ("free_block", [("B2", "d:_xlfn.SEQUENCE(2,2)")], ["B2", "C2", "B3", "C3", "D3", "B4"]),
    ("reader_below", [("A1", "d:_xlfn.SEQUENCE(3)"), ("B1", "f:SUM(A1:A3)"), ("B2", "f:A2*10"), ("B5", "f:A3")], ["B1", "B2", "B5"]),
    ("reader_above_anchor", [("A3", "d:_xlfn.SEQUENCE(3)"), ("B1", "f:A4+0"), ("B2", "f:SUM(A3:A5)")], ["A3", "A4", "A5", "B1", "B2"]),
    ("last_row_fits", [("A1048574", "d:_xlfn.SEQUENCE(3)")], ["A1048574", "A1048575", "A1048576"]),
    ("last_row_passes", [("A1048575", "d:_xlfn.SEQUENCE(3)")], ["A1048575", "A1048576"]),
    ("last_row_single", [("A1048576", "d:_xlfn.SEQUENCE(2)")], ["A1048576"]),
    ("last_column_fits", [("XFB1", "d:_xlfn.SEQUENCE(1,3)")], ["XFB1", "XFC1", "XFD1"]),
    ("last_column_passes", [("XFC1", "d:_xlfn.SEQUENCE(1,3)")], ["XFC1", "XFD1"]),
    ("last_column_single", [("XFD1", "d:_xlfn.SEQUENCE(1,2)")], ["XFD1"]),
    ("overlap_second_dynamic", [("A1", "d:_xlfn.SEQUENCE(3)"), ("A2", "d:_xlfn.SEQUENCE(2)")], ["A1", "A2", "A3"]),
    ("overlap_first_below", [("A2", "d:_xlfn.SEQUENCE(2)"), ("A1", "d:_xlfn.SEQUENCE(3)")], ["A1", "A2", "A3"]),
    ("overlap_side_by_side", [("A1", "d:_xlfn.SEQUENCE(2,2)"), ("B2", "d:_xlfn.SEQUENCE(2)")], ["A1", "B1", "A2", "B2", "B3"]),
    ("overlap_inside_spill", [("A1", "d:_xlfn.SEQUENCE(3)"), ("A3", "d:_xlfn.SEQUENCE(1)")], ["A1", "A3"]),
    ("crossing", [("B2", "d:_xlfn.SEQUENCE(1,3)"), ("C1", "d:_xlfn.SEQUENCE(3)")], ["B2", "C2", "D2", "C1", "C3"]),
    ("crossing_other_order", [("C1", "d:_xlfn.SEQUENCE(3)"), ("B2", "d:_xlfn.SEQUENCE(1,3)")], ["B2", "C2", "D2", "C1", "C3"]),
    ("spill_in_spill", [("A1", "d:_xlfn.SEQUENCE(4)"), ("B1", "d:_xlfn.SEQUENCE(2)")], ["A1", "A4", "B1", "B2"]),
    ("constant_below", [("A1", "d:_xlfn.SEQUENCE(3)"), ("A2", "n:5")], ["A1", "A2", "A3"]),
    ("formula_below", [("A1", "d:_xlfn.SEQUENCE(3)"), ("A3", "f:1+1")], ["A1", "A3"]),
    ("single_item", [("A1", "d:_xlfn.SEQUENCE(1)"), ("A2", "n:5")], ["A1", "A2"]),
    ("reads_own_spill", [("A1", "d:_xlfn.SEQUENCE(COUNTA(A1:A4)+2)")], ["A1", "A2", "A3"]),
    ("reads_below_spill", [("A1", "d:_xlfn.SEQUENCE(2)"), ("A5", "n:7"), ("B1", "d:A5:A6*2")], ["B1", "B2"]),
]


def column_number(letters):
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


def sheet_xml(cells):
    rows = {}
    for address, spec_text in cells:
        letters = "".join(c for c in address if c.isalpha())
        row = int(address[len(letters):])
        kind, content = spec_text.split(":", 1)
        if kind == "n":
            xml = f'<c r="{address}"><v>{content}</v></c>'
        elif kind == "f":
            xml = f'<c r="{address}"><f>{escape(content)}</f><v>0</v></c>'
        else:
            xml = f'<c r="{address}" cm="1"><f t="array" ref="{address}">{escape(content)}</f><v>0</v></c>'
        rows.setdefault(row, []).append((column_number(letters), xml))
    body = "".join(
        f'<row r="{row}">{"".join(xml for _, xml in sorted(cells))}</row>' for row, cells in sorted(rows.items())
    )
    return f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{body}</sheetData></worksheet>'


# The part that marks a cell with `cm="1"` as one of a dynamic array.
METADATA = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<metadata xmlns="{MAIN}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
    '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" '
    'pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" '
    'coerce="1" cellMeta="1"/></metadataTypes>'
    '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
    '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
    '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'
)


def package(path):
    count = len(CASES)
    names = "".join(f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"/>' for i, (name, _, _) in enumerate(CASES, start=1))
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, count + 1)
    )
    rels = "".join(
        f'<Relationship Id="rId{i}" Type="{RELS}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, count + 1)
    ) + f'<Relationship Id="rId{count + 1}" Type="{RELS}/sheetMetadata" Target="metadata.xml"/>'
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>'
            f"{overrides}</Types>",
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>',
        )
        z.writestr("xl/metadata.xml", METADATA)
        z.writestr("xl/workbook.xml", f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets>{names}</sheets></workbook>')
        for i, (_, cells, _) in enumerate(CASES, start=1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml(cells))


def column_letters(number):
    letters = ""
    while number:
        number, rest = divmod(number - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def ods_formula(text):
    """The formula of XLSX `text` as an ODS holds it: `_xlfn.` names are the `COM.MICROSOFT.` ones and the references
    are those of ODS."""
    import re

    text = text.replace("_xlfn.", "COM.MICROSOFT.")
    text = re.sub(r"\b([A-Z]{1,3}[0-9]+):([A-Z]{1,3}[0-9]+)\b", r"[.\1:.\2]", text)
    text = re.sub(r"(?<![\[.A-Z])\b([A-Z]{1,3}[0-9]+)\b(?![\]\(])", r"[.\1]", text)
    return text.replace(",", ";")


def ods_package(path):
    """The cases as a document of ODS, where the dynamic arrays are array formulas of one cell whose cached result
    is the error `#SPILL!`, which is how the office saves one that it could not spill."""
    table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    text_ns = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    calcext = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"
    sheets = ""
    for name, cells, _ in CASES:
        placed = {}
        for address, spec_text in cells:
            letters = "".join(c for c in address if c.isalpha())
            row = int(address[len(letters):])
            kind, content = spec_text.split(":", 1)
            column = column_number(letters)
            if kind == "n":
                xml = f'<table:table-cell office:value-type="float" office:value="{content}"/>'
            elif kind == "f":
                xml = f'<table:table-cell table:formula="of:={escape(ods_formula(content), {chr(34): "&quot;"})}" office:value-type="float" office:value="0"/>'
            else:
                xml = (
                    f'<table:table-cell table:formula="of:={escape(ods_formula(content), {chr(34): "&quot;"})}" '
                    'table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="1" '
                    'office:value-type="string" calcext:value-type="error"><text:p>#SPILL!</text:p></table:table-cell>'
                )
            placed[(row, column)] = xml
        rows = ""
        previous_row = 0
        for row in sorted({row for row, _ in placed}):
            if row - previous_row > 1:
                rows += f'<table:table-row table:number-rows-repeated="{row - previous_row - 1}"><table:table-cell/></table:table-row>'
            columns = sorted(column for r, column in placed if r == row)
            cells_xml = ""
            previous_column = 0
            for column in columns:
                if column - previous_column > 1:
                    cells_xml += f'<table:table-cell table:number-columns-repeated="{column - previous_column - 1}"/>'
                cells_xml += placed[(row, column)]
                previous_column = column
            rows += f"<table:table-row>{cells_xml}</table:table-row>"
            previous_row = row
        sheets += f'<table:table table:name="{name}">{rows}</table:table>'
    content = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="{office}" xmlns:table="{table}" '
        f'xmlns:text="{text_ns}" xmlns:calcext="{calcext}" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" '
        f'office:version="1.3"><office:body><office:spreadsheet>{sheets}'
        "</office:spreadsheet></office:body></office:document-content>"
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr(
            "META-INF/manifest.xml",
            '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
            '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
            '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>',
        )
        z.writestr("content.xml", content)


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="spill_", dir=config.WORK))
    book = work / "book.xlsx"
    package(book)
    book_ods = work / "book.ods"
    ods_package(book_ods)
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for kind, path in (("xlsx", book), ("ods", book_ods)):
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                document.calculateAll()
                for name, _, reads in CASES:
                    sheet = document.Sheets.getByName(name)
                    for address in reads:
                        cell = sheet.getCellRangeByName(address)
                        out.write(f"{kind}\t{name}\t{address}\t{cell.getString()}\t{cell.getFormula()}\n")
                # A cell next to the array is edited, and the array is read with no calculation of everything.
                sheet = document.Sheets.getByName("free_column")
                for step in ("edit_next_cell", "clear_next_cell"):
                    if step == "edit_next_cell":
                        sheet.getCellRangeByName("A2").setValue(5)
                    else:
                        sheet.getCellRangeByName("A2").clearContents(1 | 2 | 4 | 16)
                    for address in ("A1", "A2", "A3"):
                        cell = sheet.getCellRangeByName(address)
                        out.write(f"{kind}\t{step}\t{address}\t{cell.getString()}\t{cell.getFormula()}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
