#!/usr/bin/env python3
"""Observes what LibreOffice makes of the text of a formula that does not read, in an XLSX and in an ODS file: the
text it holds after the load, the error it calculates to, the text after the first row of its sheet is deleted and
the text after the first row of a second sheet, `S2`, is deleted next.

`observe_unreadable.py <output>` writes
`format<TAB>cell<TAB>written<TAB>loaded<TAB>error<TAB>shown<TAB>after_delete<TAB>after_other_delete<TAB>saved_xlsx<TAB>saved_ods`
for each cell, as the office holds it; the last two are the text of the formula in the XLSX file and in the ODS
file that the office saves from the document it loaded.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.etree import ElementTree
from xml.sax.saxutils import escape

spec = importlib.util.spec_from_file_location(
    "observe_config", Path(__file__).with_name("observe_config.py")
)
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# The texts, without `=`, as an XLSX file writes them; the ODS file writes each with `of:=` and the references in
# the grammar of OpenFormula where the case has one.
CASES = [
    ("SUM(A20:A22", "SUM([.A20:.A22]"),
    ("(A20+A21", "([.A20]+[.A21]"),
    ("SUM(A20,(A21+A22", "SUM([.A20];([.A21]+[.A22]"),
    ('IF(A20>0,"a(",A21', 'IF([.A20]>0;"a(";[.A21]'),
    ("A20+", "[.A20]+"),
    ("A20:", "[.A20]:"),
    ("SUM(A20:A22)+", "SUM([.A20:.A22])+"),
    ("(A20+)", "([.A20]+)"),
    ("*A20", "*[.A20]"),
    ("A20+*2", "[.A20]+*2"),
    ("A20))", "[.A20]))"),
    ("SUM(A20:A22))", "SUM([.A20:.A22]))"),
    ("Table1[Col]", None),
    ("SUM(Table1[Col])", None),
    ("Table1[[#This Row],[Col]]", None),
    ("[1]Ext!A20", None),
    ("Nowhere!A20", "[$Nowhere.A20]"),
    ("A20 A21", "[.A20] [.A21]"),
    ("SUM(A20:A22 A21:A23)", "SUM([.A20:.A22] [.A21:.A23])"),
    ("A20,", "[.A20];"),
    ("A20&", "[.A20]&"),
    ("SUM(A20;A21)", None),
    ("SUM(A20:A22,", "SUM([.A20:.A22];"),
    ("SUM(A20:A22,)", "SUM([.A20:.A22];)"),
    ("ROUND(A20+", "ROUND([.A20]+"),
    ("1+", "1+"),
    ("A20+A21)", "[.A20]+[.A21])"),
    ("(", "("),
    (")", ")"),
    ("SUM(", "SUM("),
    ("NOSUCHFUNC(A20", "NOSUCHFUNC([.A20]"),
    ("A20^", "[.A20]^"),
    ("-", "-"),
    ("A20 +", "[.A20] +"),
    ("IF(1,1,Nowhere!A20)", "IF(1;1;[$Nowhere.A20])"),
    ("IF(1,1,[1]Ext!A20)", None),
    ("ISERROR(Nowhere!A20)", "ISERROR([$Nowhere.A20])"),
    ("A20:B", "[.A20]:B"),
    ("A20:SUM(", "[.A20]:SUM("),
    ("SUM(A20:B", "SUM([.A20]:B"),
    ("A20:B+", "[.A20]:B+"),
    ("A20:1+", "[.A20]:1+"),
    ("B:A20+", "B:[.A20]+"),
    ("S2!A20", "[$S2.A20]"),
]


def sheet_rows():
    """The cells of each row: the numbers that the formulas read in column A and the formulas in column B."""
    cells = {}
    for index in range(20, 24):
        cells.setdefault(index, {})["A"] = ("value", str(index))
    for index, texts in enumerate(CASES, start=2):
        cells.setdefault(index, {})["B"] = ("formula", texts)
    return cells


def xlsx(path):
    body = ""
    for row, cells in sorted(sheet_rows().items()):
        parts = ""
        for column, (kind, content) in sorted(cells.items()):
            if kind == "value":
                parts += f'<c r="{column}{row}"><v>{content}</v></c>'
            else:
                parts += f'<c r="{column}{row}"><f>{escape(content[0])}</f><v>0</v></c>'
        body += f'<row r="{row}">{parts}</row>'
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/workbook.xml",
            f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{RELS}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
        )
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{body}</sheetData></worksheet>',
        )
        z.writestr(
            "xl/worksheets/sheet2.xml",
            f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData/></worksheet>',
        )


def ods(path):
    table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    text_ns = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    of_ns = "urn:oasis:names:tc:opendocument:xmlns:of:1.2"
    cells = sheet_rows()
    rows = ""
    for row in range(1, max(cells) + 1):
        parts = ""
        for column in ("A", "B"):
            kind, content = cells.get(row, {}).get(column, (None, None))
            if kind == "value":
                parts += f'<table:table-cell office:value-type="float" office:value="{content}"/>'
            elif kind == "formula" and content[1] is not None:
                formula = escape("of:=" + content[1], {'"': "&quot;"})
                parts += f'<table:table-cell table:formula="{formula}" office:value-type="float" office:value="0"/>'
            else:
                parts += "<table:table-cell/>"
        rows += f"<table:table-row>{parts}</table:table-row>"
    content = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="{office}" xmlns:table="{table}" '
        f'xmlns:text="{text_ns}" xmlns:of="{of_ns}" office:version="1.3"><office:body><office:spreadsheet>'
        f'<table:table table:name="S1"><table:table-column table:number-columns-repeated="2"/>{rows}</table:table>'
        '<table:table table:name="S2"><table:table-column/><table:table-row><table:table-cell/></table:table-row></table:table>'
        "</office:spreadsheet></office:body></office:document-content>"
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            zipfile.ZipInfo("mimetype"),
            "application/vnd.oasis.opendocument.spreadsheet",
        )
        z.writestr(
            "META-INF/manifest.xml",
            '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
            '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
            '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>',
        )
        z.writestr("content.xml", content)


TABLE_NS = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
MAIN_NS = "{" + MAIN + "}"


def saved_formulas(document, work, name, kind):
    """The text of the formula of each cell of column B of the first sheet in the `kind` file that the office saves from
    `document`, by row number (from one); a cell with no formula is not in it."""
    path = work / f"{name}.{kind}"
    filter_name = "Calc MS Excel 2007 XML" if kind == "xlsx" else "calc8"
    document.storeToURL(path.as_uri(), (oracle.property_value("FilterName", filter_name),))
    found = {}
    with zipfile.ZipFile(path) as z:
        if kind == "xlsx":
            root = ElementTree.fromstring(z.read("xl/worksheets/sheet1.xml"))
            for cell in root.iter(MAIN_NS + "c"):
                formula = cell.find(MAIN_NS + "f")
                if cell.get("r", "").startswith("B") and formula is not None:
                    found[int(cell.get("r")[1:])] = formula.text or ""
        else:
            root = ElementTree.fromstring(z.read("content.xml"))
            table = next(root.iter(TABLE_NS + "table"))
            row = 0
            for element in table.iter(TABLE_NS + "table-row"):
                repeated = int(element.get(TABLE_NS + "number-rows-repeated", "1"))
                cells = list(element.findall(TABLE_NS + "table-cell"))
                if repeated == 1 and len(cells) > 1 and cells[1].get(TABLE_NS + "formula") is not None:
                    found[row + 1] = cells[1].get(TABLE_NS + "formula")
                row += repeated
    return found


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="unreadable_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        with open(output, "w", encoding="utf-8") as out:
            for kind, build in (("xlsx", xlsx), ("ods", ods)):
                path = work / f"unreadable.{kind}"
                build(path)
                document = None
                for _ in range(3):
                    document = desktop.loadComponentFromURL(
                        path.as_uri(),
                        "_blank",
                        0,
                        (oracle.property_value("Hidden", True),),
                    )
                    if document is not None:
                        break
                sheet = document.Sheets.getByIndex(0)
                document.calculateAll()
                loaded = []
                for row, (xlsx_text, ods_text) in enumerate(CASES, start=1):
                    cell = sheet.getCellByPosition(1, row)
                    written = xlsx_text if kind == "xlsx" else ods_text
                    loaded.append(
                        (written, cell.getFormula(), cell.getError(), cell.getString())
                    )
                saved = {
                    other: saved_formulas(document, work, f"saved_{kind}", other) for other in ("xlsx", "ods")
                }
                sheet.Rows.removeByIndex(0, 1)
                after = [
                    sheet.getCellByPosition(1, row).getFormula()
                    for row in range(len(loaded))
                ]
                document.Sheets.getByIndex(1).Rows.removeByIndex(0, 1)
                for row, (written, formula, error, shown) in enumerate(loaded):
                    if written is None:
                        continue
                    other = sheet.getCellByPosition(1, row).getFormula()
                    texts = "\t".join(saved[other].get(row + 2, "") for other in ("xlsx", "ods"))
                    out.write(
                        f"{kind}\tB{row + 2}\t{written}\t{formula}\t{error}\t{shown}\t{after[row]}\t{other}\t{texts}\n"
                    )
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
