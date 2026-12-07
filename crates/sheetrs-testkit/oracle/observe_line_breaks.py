#!/usr/bin/env python3
"""Observes what a formula reads from a text with line breaks, in an XLSX and in an ODS file.

`observe_line_breaks.py <output>`: each case (an ODS is written twice, without a `styles.xml` part and with an empty one) of `CASES` is a cell A1 of its own sheet whose text holds
a line break in one of the shapes that a file can write it (a character in a shared string, an inline
string, the cached text of a formula, a constant in the text of a formula, one paragraph with a
`text:line-break`, a line feed in a paragraph, two paragraphs), and B1 to D1 read it with `LEN(A1)`,
`CODE(MID(A1,2,1))` and `A1&""`. The office loads the file, and each result is read as the file
cached it and after `calculateAll`. Each line of the output is
`format<TAB>case<TAB>the string of A1 as loaded<TAB>cached B1<TAB>cached B2<TAB>calculated B1<TAB>calculated B2<TAB>calculated B3`
with a line feed written `\\n`.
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
FORMULAS = ('LEN(A1)', 'CODE(MID(A1,2,1))', 'A1&""')
ODS_FORMULAS = ('LEN([.A1])', 'CODE(MID([.A1];2;1))', '[.A1]&""')
# (name, kind of the cell A1, content)
XLSX_CASES = [
    ("shared", "s", "a\nb"),
    ("shared_cr_lf", "s", "a\r\nb"),
    ("inline", "inlineStr", "a\nb"),
    ("inline_trailing", "inlineStr", "a\n"),
    ("inline_leading", "inlineStr", "\na"),
    ("inline_two_breaks", "inlineStr", "a\n\nb"),
    ("inline_carriage_return", "inlineStr", "a&#13;b"),
    ("inline_tab", "inlineStr", "a\tb"),
    ("inline_three_lines", "inlineStr", "a\nb\nc"),
    ("inline_only_break", "inlineStr", "\n"),
    ("inline_space_break", "inlineStr", "a \n b"),
    ("rich", "rich", "a\nb"),
    ("cached_formula", "str", "a\nb"),
    ("formula_constant", "formula", '"a\nb"'),
    ("formula_concat_char", "formula", '"a"&CHAR(10)&"b"'),
    ("formula_constant_ref", "formula", '"a\nb"&B2'),
]
ODS_CASES = [
    ("line_break", "<text:p>a<text:line-break/>b</text:p>"),
    ("two_paragraphs", "<text:p>a</text:p><text:p>b</text:p>"),
    ("line_feed", "<text:p>a\nb</text:p>"),
    ("line_feed_entity", "<text:p>a&#10;b</text:p>"),
    ("string_value_line_feed", "ATTR:a&#10;b"),
    ("formula_constant", "FORMULA:\"a&#10;b\""),
    ("formula_cached_line_break", "CACHED:<text:p>a<text:line-break/>b</text:p>"),
    ("formula_cached_two_paragraphs", "CACHED:<text:p>a</text:p><text:p>b</text:p>"),
    ("calcext_two_paragraphs", "CALCEXT:<text:p>a</text:p><text:p>b</text:p>"),
    ("calcext_line_break", "CALCEXT:<text:p>a<text:line-break/>b</text:p>"),
    ("calcext_line_feed", "CALCEXT:<text:p>a\nb</text:p>"),
    ("two_paragraphs_third_empty", "<text:p>a</text:p><text:p/><text:p>b</text:p>"),
]


def xlsx_package(path):
    sheets = []
    for index, (name, kind, content) in enumerate(XLSX_CASES, start=1):
        if kind == "s":
            a1 = '<c r="A1" t="s"><v>0</v></c>'
        elif kind == "inlineStr":
            a1 = f'<c r="A1" t="inlineStr"><is><t xml:space="preserve">{content if "&#" in content else escape(content)}</t></is></c>'
        elif kind == "rich":
            a1 = '<c r="A1" t="inlineStr"><is><r><t xml:space="preserve">a\n</t></r><r><rPr><b/></rPr><t>b</t></r></is></c>'
        elif kind == "str":
            a1 = f'<c r="A1" t="str"><f>CONCATENATE("a",CHAR(10),"b")</f><v>{escape(content)}</v></c>'
        else:
            a1 = f'<c r="A1" t="str"><f>{escape(content)}</f><v>x</v></c>'
        reads = "".join(f'<c r="{column}1"><f>{escape(f)}</f><v>-1</v></c>' for column, f in zip("BCD", FORMULAS))
        sheets.append(
            f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData><row r="1">{a1}{reads}</row></sheetData></worksheet>'
        )
        names = "".join(f'<sheet name="{n}" sheetId="{i}" r:id="rId{i}"/>' for i, (n, _, _) in enumerate(XLSX_CASES, start=1))
    with zipfile.ZipFile(path, "w") as z:
        overrides = "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
            f"{overrides}</Types>",
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        rels = "".join(
            f'<Relationship Id="rId{i}" Type="{RELS}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(sheets) + 1)
        )
        rels += f'<Relationship Id="rId{len(sheets) + 1}" Type="{RELS}/sharedStrings" Target="sharedStrings.xml"/>'
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>',
        )
        z.writestr("xl/workbook.xml", f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets>{names}</sheets></workbook>')
        z.writestr(
            "xl/sharedStrings.xml",
            f'<?xml version="1.0"?><sst xmlns="{MAIN}" count="1" uniqueCount="1"><si><t xml:space="preserve">a\nb</t></si></sst>',
        )
        for i, sheet in enumerate(sheets, start=1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", sheet)


STYLES = (
    '<?xml version="1.0" encoding="UTF-8"?><office:document-styles '
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"><office:styles/></office:document-styles>'
)


def ods_package(path, styles=False):
    table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    text_ns = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    of_ns = "urn:oasis:names:tc:opendocument:xmlns:of:1.2"
    tables = ""
    for name, content in ODS_CASES:
        if content.startswith("ATTR:"):
            a1 = f'<table:table-cell office:value-type="string" office:string-value="{content[5:]}"/>'
        elif content.startswith("FORMULA:"):
            a1 = f'<table:table-cell table:formula="of:={content[8:].replace(chr(34), "&quot;")}" office:value-type="string" office:string-value="x"/>'
        elif content.startswith("CALCEXT:"):
            a1 = f'<table:table-cell office:value-type="string" calcext:value-type="string">{content[8:]}</table:table-cell>'
        elif content.startswith("CACHED:"):
            a1 = f'<table:table-cell table:formula="of:=CONCATENATE(&quot;a&quot;;CHAR(10);&quot;b&quot;)" office:value-type="string" office:string-value="a&#10;b">{content[7:]}</table:table-cell>'
        else:
            a1 = f'<table:table-cell office:value-type="string">{content}</table:table-cell>'
        reads = "".join(
            f'<table:table-cell table:formula="of:={escape(f, {chr(34): "&quot;"})}" office:value-type="float" office:value="-1"/>'
            for f in ODS_FORMULAS
        )
        tables += f'<table:table table:name="{name}"><table:table-row>{a1}{reads}</table:table-row></table:table>'
    content = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="{office}" xmlns:table="{table}" '
        f'xmlns:text="{text_ns}" xmlns:of="{of_ns}" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" office:version="1.3"><office:body><office:spreadsheet>{tables}'
        "</office:spreadsheet></office:body></office:document-content>"
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr(
            "META-INF/manifest.xml",
            '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
            '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
            '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
            + ('<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>' if styles else "")
            + "</manifest:manifest>",
        )
        z.writestr("content.xml", content)
        if styles:
            z.writestr("styles.xml", STYLES)


def shown(text):
    return text.replace("\r", "\\r").replace("\n", "\\n")


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="line_breaks_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for kind, build, names in (
                ("xlsx", xlsx_package, [case[0] for case in XLSX_CASES]),
                ("ods", ods_package, [case[0] for case in ODS_CASES]),
                ("ods+styles", lambda path: ods_package(path, styles=True), [case[0] for case in ODS_CASES]),
            ):
                path = work / f"book.{kind.split('+')[0]}"
                build(path)
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                cached = {}
                for name in names:
                    sheet = document.Sheets.getByName(name)
                    cached[name] = [sheet.getCellByPosition(1, 0).getString(), sheet.getCellByPosition(2, 0).getString()]
                document.calculateAll()
                for name in names:
                    sheet = document.Sheets.getByName(name)
                    values = [sheet.getCellByPosition(col, 0).getString() for col in (0, 1, 2, 3)]
                    out.write(
                        f"{kind}\t{name}\t{shown(values[0])}\t{cached[name][0]}\t{cached[name][1]}\t{values[1]}\t{values[2]}\t{shown(values[3])}\n"
                    )
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
