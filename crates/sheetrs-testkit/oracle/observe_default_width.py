#!/usr/bin/env python3
"""Observes the width that LibreOffice gives a column without a width of its own, and what `CELL("width")` says of
it, for XLSX sheets with each `<sheetFormatPr>` and styles part, for a column D of an element `<col>` with and without
`width`, for ODS files with each default column style, and for
a new document.

`observe_default_width.py <output>` writes `case<TAB>width<TAB>loaded<TAB>calculated` for each case: the width of
column D in hundredths of a millimeter, `CELL("width";D1)` as the load calculated it (the formula has no cached
result) and again after a calculation of every formula.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "observe_config", Path(__file__).with_name("observe_config.py")
)
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
FORMULA = 'CELL("width",D1)'

# The `<sheetFormatPr>` of each XLSX case, or `None` for a sheet without one.
FORMATS = {
    "none": None,
    "row_height": '<sheetFormatPr defaultRowHeight="15"/>',
    **{
        f"base_{base}": f'<sheetFormatPr baseColWidth="{base}" defaultRowHeight="15"/>'
        for base in (0, 1, 4, 8, 10, 12, 20, 50)
    },
    **{
        f"default_{width}": f'<sheetFormatPr defaultColWidth="{width}" defaultRowHeight="15"/>'
        for width in ("0", "1", "5", "8.43", "9.140625", "10", "15", "20.5", "60")
    },
    "base_10_default_15": '<sheetFormatPr baseColWidth="10" defaultColWidth="15" defaultRowHeight="15"/>',
}

# The default font of the styles part of each XLSX case and whether the part names its first style `Normal`, or
# `None` for a package without one.
FONTS = {
    "": None,
    "_calibri11": ("Calibri", 11, False),
    "_arial10": ("Arial", 10, False),
    "_liberation12": ("Liberation Sans", 12, False),
    "_liberation12_normal": ("Liberation Sans", 12, True),
}

# The `<cols>` of column D of each XLSX case of `COLS_CASES`: an element without `width`, and one of 10 digits.
COLS = {
    "_col_bare": '<cols><col min="4" max="4"/></cols>',
    "_col_10": '<cols><col min="4" max="4" width="10" customWidth="1"/></cols>',
}

# The `<sheetFormatPr>` and fonts that the cases of `COLS` are measured with.
COLS_CASES = [(name, suffix) for name in ("none", "default_15") for suffix in ("", "_calibri11")]

# The styles of an ODS file: the properties of the default style of the columns, of the style of every column, or
# none.
ODS_CASES = {
    "ods_plain": ("", None),
    "ods_default_style_3cm": (
        '<style:default-style style:family="table-column"><style:table-column-properties '
        'style:column-width="3cm"/></style:default-style>',
        None,
    ),
    "ods_column_style_3cm": ("", "3cm"),
}


def styles_xml(font):
    name, size, normal = font
    styles = (
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        if normal
        else ""
    )
    return (
        f'<?xml version="1.0"?><styleSheet xmlns="{MAIN}"><fonts count="1"><font><sz val="{size}"/>'
        f'<name val="{name}"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" '
        'borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" '
        f'xfId="0"/></cellXfs>{styles}</styleSheet>'
    )


def xlsx(path, sheet_format, font, cols=""):
    styles_type = (
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.'
        'spreadsheetml.styles+xml"/>'
        if font
        else ""
    )
    styles_relation = (
        f'<Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/>'
        if font
        else ""
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>{styles_type}</Types>',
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
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/>{styles_relation}</Relationships>',
        )
        if font:
            z.writestr("xl/styles.xml", styles_xml(font))
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<?xml version="1.0"?><worksheet xmlns="{MAIN}">{sheet_format or ""}{cols}<sheetData><row r="1">'
            f'<c r="A1"><f>{FORMULA.replace(chr(34), "&quot;")}</f></c></row></sheetData></worksheet>',
        )


def ods(path, default_style, column_width):
    office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    style = "urn:oasis:names:tc:opendocument:xmlns:style:1.0"
    fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
    of_ns = "urn:oasis:names:tc:opendocument:xmlns:of:1.2"
    automatic = ""
    column = '<table:table-column table:number-columns-repeated="4"/>'
    if column_width:
        automatic = (
            f'<office:automatic-styles><style:style style:name="co1" style:family="table-column">'
            f'<style:table-column-properties style:column-width="{column_width}"/></style:style></office:automatic-styles>'
        )
        column = '<table:table-column table:style-name="co1" table:number-columns-repeated="4"/>'
    namespaces = (
        f'xmlns:office="{office}" xmlns:table="{table}" xmlns:style="{style}" xmlns:fo="{fo}" xmlns:of="{of_ns}" '
        'office:version="1.3"'
    )
    content = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content {namespaces}>{automatic}<office:body>'
        f'<office:spreadsheet><table:table table:name="S1">{column}<table:table-row>'
        '<table:table-cell table:formula="of:=CELL(&quot;width&quot;;[.D1])"/></table:table-row></table:table>'
        "</office:spreadsheet></office:body></office:document-content>"
    )
    styles = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-styles {namespaces}><office:styles>{default_style}'
        "</office:styles></office:document-styles>"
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
            '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
            '<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>',
        )
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles)


def measure(document):
    sheet = document.Sheets.getByIndex(0)
    cell = sheet.getCellByPosition(0, 0)
    loaded = cell.getValue()
    document.calculateAll()
    return sheet.Columns.getByIndex(3).Width, loaded, cell.getValue()


def load(desktop, path):
    for _ in range(3):
        document = desktop.loadComponentFromURL(
            path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
        )
        if document is not None:
            return document
    raise RuntimeError(f"{path} did not load")


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="default_width_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        with open(output, "w", encoding="utf-8") as out:
            for suffix, font in FONTS.items():
                for name, sheet_format in FORMATS.items():
                    path = work / f"{name}{suffix}.xlsx"
                    xlsx(path, sheet_format, font)
                    document = load(desktop, path)
                    width, loaded, calculated = measure(document)
                    document.close(True)
                    out.write(f"{name}{suffix}\t{width}\t{loaded:g}\t{calculated:g}\n")
            for name, suffix in COLS_CASES:
                for cols_suffix, cols in COLS.items():
                    case = f"{name}{suffix}{cols_suffix}"
                    path = work / f"{case}.xlsx"
                    xlsx(path, FORMATS[name], FONTS[suffix], cols)
                    document = load(desktop, path)
                    width, loaded, calculated = measure(document)
                    document.close(True)
                    out.write(f"{case}\t{width}\t{loaded:g}\t{calculated:g}\n")
            for name, (default_style, column_width) in ODS_CASES.items():
                path = work / f"{name}.ods"
                ods(path, default_style, column_width)
                document = load(desktop, path)
                width, loaded, calculated = measure(document)
                document.close(True)
                out.write(f"{name}\t{width}\t{loaded:g}\t{calculated:g}\n")
            document = oracle.new_document(desktop)
            document.Sheets.getByIndex(0).getCellByPosition(0, 0).setFormula(
                '=CELL("width";D1)'
            )
            width, loaded, calculated = measure(document)
            document.close(True)
            out.write(f"new\t{width}\t{loaded:g}\t{calculated:g}\n")
    finally:
        oracle.kill_office(office)


main()
