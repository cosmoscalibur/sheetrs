#!/usr/bin/env python3
"""Observes the language identifiers of a format (`[$-LCID]`) that stand for a language alone, in both directions.

`observe_lcid_language.py <queries> <languages> <primary>`: with the system locale `en-US`,

- a data style of an ODS that names a language and no country is loaded and stored as an XLSX for each language of
  `queries` (one per line, `lcid_language_queries.txt`), and `languages` has `language<TAB>X` (hexadecimal) for each
  of them whose format the office writes with `[$-X]`; the others are the languages for which it writes none;
- an XLSX with a currency format `[$X-ID]0.00` for every identifier ID of a language alone (1 to 3FF) and for those
  that `languages` has above 3FF is loaded and stored as an ODS, and `primary` has `ID<TAB>language<TAB>country` for
  each identifier whose currency symbol the office writes with a language other than the default `en-US` (the
  country is empty when it writes none).
"""

import importlib.util
import re
import sys
import tempfile
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "observe_locale", Path(__file__).with_name("observe_locale.py")
)
locale_probe = importlib.util.module_from_spec(spec)
spec.loader.exec_module(locale_probe)
oracle = locale_probe.oracle
config = locale_probe.config

CONTENT_TYPES = """<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"""
ROOT_RELS = """<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"""
WORKBOOK = """<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S1" sheetId="1" r:id="r1"/></sheets></workbook>"""
WORKBOOK_RELS = """<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"""
NAMESPACES = (
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
    'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
    'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"'
)
MANIFEST = """<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"""


def xlsx_of(path, ids):
    """A workbook with one cell for each identifier, formatted as a currency with `[$X-ID]`."""
    formats = "".join(
        f'<numFmt numFmtId="{164 + at}" formatCode="[$X-{x:X}]0.00"/>' for at, x in enumerate(ids)
    )
    xfs = '<xf numFmtId="0"/>' + "".join(
        f'<xf numFmtId="{164 + at}" applyNumberFormat="1"/>' for at in range(len(ids))
    )
    rows = "".join(
        f'<row r="{at + 1}"><c r="A{at + 1}" s="{at + 1}"><v>1234.5</v></c></row>'
        for at in range(len(ids))
    )
    styles = (
        '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<numFmts count="{len(ids)}">{formats}</numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills>'
        '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>'
        f'<cellXfs count="{len(ids) + 1}">{xfs}</cellXfs></styleSheet>'
    )
    sheet = (
        '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<sheetData>{rows}</sheetData></worksheet>"
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("xl/workbook.xml", WORKBOOK)
        z.writestr("xl/_rels/workbook.xml.rels", WORKBOOK_RELS)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/worksheets/sheet1.xml", sheet)


def ods_of(path, languages):
    """A spreadsheet with one cell for each language, formatted by a data style that names it and no country."""
    styles = "".join(
        f'<number:date-style style:name="D{at}" number:language="{language}"><number:day-of-week number:style="long"/>'
        f'</number:date-style><style:style style:name="c{at}" style:family="table-cell" style:data-style-name="D{at}"/>'
        for at, language in enumerate(languages)
    )
    cells = "".join(
        f'<table:table-row><table:table-cell table:style-name="c{at}" office:value-type="float" office:value="45356"/></table:table-row>'
        for at in range(len(languages))
    )
    content = (
        f'<?xml version="1.0"?><office:document-content {NAMESPACES} office:version="1.3">'
        f"<office:automatic-styles>{styles}</office:automatic-styles><office:body><office:spreadsheet>"
        f'<table:table table:name="S1">{cells}</table:table></office:spreadsheet></office:body></office:document-content>'
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet", compress_type=zipfile.ZIP_STORED)
        z.writestr("META-INF/manifest.xml", MANIFEST)
        z.writestr("content.xml", content)


def convert(desktop, source, target, filter_name):
    document = desktop.loadComponentFromURL(
        source.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
    )
    document.storeToURL(target.as_uri(), (oracle.property_value("FilterName", filter_name),))
    document.close(True)


def xlsx_codes(path):
    """The code of the format of each row of the first sheet of an XLSX."""
    with zipfile.ZipFile(path) as z:
        styles = z.read("xl/styles.xml").decode()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    codes = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))
    cell_xfs = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", styles, re.S).group(1)
    ids = re.findall(r'<xf [^>]*?numFmtId="(\d+)"', cell_xfs)
    return {
        int(row): codes.get(ids[int(style)], "")
        for row, style in re.findall(r'<c r="[A-Z]+(\d+)" s="(\d+)"', sheet)
    }


def ods_languages(path):
    """The language and the country of the data style of each row of the first sheet of an ODS."""
    with zipfile.ZipFile(path) as z:
        content = z.read("content.xml").decode() + z.read("styles.xml").decode()
    styles = {}
    for name, symbol in re.findall(
        r'<number:currency-style style:name="([^"]*)"[^>]*>.*?(<number:currency-symbol[^>]*>)', content, re.S
    ):
        language = re.search(r'number:language="([^"]*)"', symbol)
        country = re.search(r'number:country="([^"]*)"', symbol)
        styles[name] = (language and language.group(1), country and country.group(1) or "")
    cell_styles = {}
    for tag in re.findall(r"<style:style [^>]*>", content):
        name = re.search(r'style:name="([^"]*)"', tag).group(1)
        data = re.search(r'style:data-style-name="([^"]*)"', tag)
        if data:
            cell_styles[name] = data.group(1)
    found = []
    for attributes, row in re.findall(r"<table:table-row([^>]*)>(.*?)</table:table-row>", content, re.S):
        repeated = re.search(r'table:number-rows-repeated="(\d+)"', attributes)
        style = re.search(r'table:style-name="([^"]*)"', row)
        found += [styles.get(cell_styles.get(style and style.group(1), ""), (None, ""))] * int(
            repeated.group(1) if repeated else 1
        )
    return found


def main():
    queries, languages_output, primary_output = sys.argv[1:]
    languages = Path(queries).read_text(encoding="utf-8").split()
    work = Path(tempfile.mkdtemp(prefix="lcid_language_", dir=config.WORK))
    office, pipe = locale_probe.start(work, "en-US")
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        ods_of(work / "languages.ods", languages)
        convert(desktop, work / "languages.ods", work / "languages.xlsx", "Calc MS Excel 2007 XML")
        codes = xlsx_codes(work / "languages.xlsx")
        written = []
        with open(languages_output, "w", encoding="utf-8") as out:
            for at, language in enumerate(languages):
                found = re.match(r"\[\$-([0-9A-F]+)\]", codes.get(at + 1, ""))
                if found:
                    out.write(f"{language}\t{found.group(1)}\n")
                    written.append(int(found.group(1), 16))
        ids = list(range(1, 0x400)) + sorted(x for x in set(written) if x >= 0x400)
        xlsx_of(work / "primary.xlsx", ids)
        convert(desktop, work / "primary.xlsx", work / "primary.ods", "calc8")
        with open(primary_output, "w", encoding="utf-8") as out:
            for x, (language, country) in zip(ids, ods_languages(work / "primary.ods")):
                if (language, country) not in ((None, ""), ("en", "US")):
                    out.write(f"{x:X}\t{language}\t{country}\n")
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
