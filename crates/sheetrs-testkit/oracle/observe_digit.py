#!/usr/bin/env python3
"""Observes the width that LibreOffice gives a column of 100 characters of an XLSX package, and the
width it writes for a column of an ODS document, for each default font.

`observe_digit.py <cases> <output>`: `cases` has one font per line, `name<TAB>size`, with the size in
points as `sz` of the first font of `styles.xml` states it (`-` leaves the size out). The output has
`name<TAB>size<TAB>xlsx_hundredths_mm<TAB>ods_written_width`: the width in hundredths of a millimeter
of a column read from XLSX with `width="100"`, and the `width` that the XLSX saved from an ODS whose
default cell style has that font gives to a column of 5 cm.
"""

import importlib.util
import re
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


def xlsx(path, name, size):
    sz = "" if size == "-" else f'<sz val="{size}"/>'
    styles = (
        f'<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="{MAIN}"><fonts count="1"><font>{sz}'
        f'<name val="{name}"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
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
            f'<Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/></Relationships>',
        )
        z.writestr("xl/styles.xml", styles)
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><cols><col min="1" max="1" width="100" customWidth="1"/></cols>'
            '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>',
        )


def ods(path, name, size):
    fo = "" if size == "-" else f' fo:font-size="{size}pt"'
    # `famattr:` gives the family in `fo:font-family` of the style, with no `style:font-name`.
    attribute = f'style:font-name="{name}"'
    if name.startswith("famattr:"):
        name = name[len("famattr:") :]
        attribute = f'fo:font-family="{name}"'
    ns = (
        'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
        'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
        'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
        'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
        'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"'
    )
    styles = (
        f'<?xml version="1.0"?><office:document-styles {ns} office:version="1.4"><office:font-face-decls>'
        f'<style:font-face style:name="{name}" svg:font-family="{name}"/></office:font-face-decls><office:styles>'
        f'<style:default-style style:family="table-cell"><style:text-properties {attribute}{fo}/>'
        "</style:default-style></office:styles></office:document-styles>"
    )
    content = (
        f'<?xml version="1.0"?><office:document-content {ns} office:version="1.4"><office:automatic-styles>'
        '<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="5cm"/></style:style>'
        '</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S1">'
        '<table:table-column table:style-name="co1"/><table:table-row><table:table-cell office:value-type="float" office:value="1"/>'
        "</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "mimetype",
            "application/vnd.oasis.opendocument.spreadsheet",
            zipfile.ZIP_STORED,
        )
        z.writestr(
            "META-INF/manifest.xml",
            '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.4">'
            '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
            '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
            '<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>',
        )
        z.writestr("content.xml", content)
        z.writestr("styles.xml", styles)


def main():
    cases, output = sys.argv[1:3]
    work = Path(tempfile.mkdtemp(prefix="digit_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        hidden = (oracle.property_value("Hidden", True),)
        with open(output, "w", encoding="utf-8") as out:
            for index, line in enumerate(config.read_lines(cases)):
                name, size = line.split("\t")
                path = work / f"c{index}.xlsx"
                xlsx(path, name, size)
                document = desktop.loadComponentFromURL(
                    path.as_uri(), "_blank", 0, hidden
                )
                read = document.Sheets.getByIndex(0).Columns.getByIndex(0).Width
                document.close(True)
                path = work / f"c{index}.ods"
                ods(path, name, size)
                document = desktop.loadComponentFromURL(
                    path.as_uri(), "_blank", 0, hidden
                )
                saved = work / f"c{index}_saved.xlsx"
                document.storeToURL(
                    saved.as_uri(),
                    (oracle.property_value("FilterName", oracle.SAVE_FILTERS["xlsx"]),),
                )
                document.close(True)
                sheet = zipfile.ZipFile(saved).read("xl/worksheets/sheet1.xml").decode()
                match = re.search(r'<col [^>]*width="([^"]*)"', sheet)
                out.write(
                    f"{name}\t{size}\t{read}\t{match.group(1) if match else ''}\n"
                )
    finally:
        oracle.kill_office(office)


main()
