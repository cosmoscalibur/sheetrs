#!/usr/bin/env python3
"""Observes which locale LibreOffice uses for each format and setting: the file or the office.

`observe_l10n_office.py <output-dir>` writes these tables of `profile<TAB>source<TAB>item<TAB>value`:

- `l10n_office_observations.tsv`: the formulas of `FORMULAS` calculated in each source (`col` A has the
  default style of cells; B a cell locale: `[$-407]General` in XLSX, a cell style with `fo:language` `de`
  in ODS; C `[$-240A]General` in XLSX, a data style with `number:language` `de` in ODS), the strings
  that cells with a number format show (`DISPLAYS`), the type of text cells after the load (`TEXTS`),
  what `setFormula` and `setString` make of an entry (`ENTRIES`), the cells of a delimited text, and for each
  document its locales, its standard formats and the separators of each formula language.
- `l10n_office_saved.tsv`: the attributes of language that a source saved again as XLSX and as ODS holds.
- `l10n_office_config.tsv`: the locale settings that the configuration of the office reads, and what the
  profile holds when the office ends (`profile-after`, or `office-still-running` when it did not end).

Each profile of `PROFILES` starts an office with a profile of its own (the keys of `registrymodifications.xcu`)
and the environment it names. `L10N_PROFILES`, a list of names separated by commas, runs only those profiles
and writes the tables with them alone.
"""

import os
import re
import subprocess
import sys
import tempfile
import time
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

import importlib.util

spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

from com.sun.star.container import NoSuchElementException
from com.sun.star.lang import DisposedException, Locale
from com.sun.star.sheet.FormulaResult import STRING
from com.sun.star.table.CellContentType import EMPTY, FORMULA, TEXT

SETUP = "/org.openoffice.Setup/L10N"
LINGUISTIC = "/org.openoffice.Office.Linguistic/General"
SYNTAX = "/org.openoffice.Office.Calc/Formula/Syntax"
C_ENV = {"LC_ALL": "C.UTF-8", "LANG": "C.UTF-8", "LANGUAGE": ""}
DE_ENV = {"LC_ALL": "de_DE.UTF-8", "LANG": "de_DE.UTF-8", "LANGUAGE": ""}
PROFILES = [
    ("sys-en-US", [(SETUP, "ooSetupSystemLocale", "en-US")], C_ENV),
    ("sys-es-CO", [(SETUP, "ooSetupSystemLocale", "es-CO")], C_ENV),
    ("sys-de-DE", [(SETUP, "ooSetupSystemLocale", "de-DE")], C_ENV),
    ("env-C", [], C_ENV),
    ("env-de-DE", [], DE_ENV),
    (
        "sys-en-US+doclang-de-DE",
        [
            (SETUP, "ooSetupSystemLocale", "en-US"),
            (LINGUISTIC, "DefaultLocale", "de-DE"),
        ],
        C_ENV,
    ),
    (
        "sys-en-US+ui-de",
        [(SETUP, "ooSetupSystemLocale", "en-US"), (SETUP, "ooLocale", "de")],
        C_ENV,
    ),
]
CONFIG_KEYS = [
    (SETUP, "ooLocale"),
    (SETUP, "ooSetupSystemLocale"),
    (SETUP, "ooSetupCurrency"),
    (SETUP, "DecimalSeparatorAsLocale"),
    (SETUP, "DateAcceptancePatterns"),
    (LINGUISTIC, "DefaultLocale"),
    (SYNTAX, "Grammar"),
    (SYNTAX, "EnglishFunctionName"),
    (SYNTAX, "SeparatorArg"),
    (SYNTAX, "SeparatorArrayRow"),
    (SYNTAX, "SeparatorArrayCol"),
]

# Formulas in the grammar of XLSX; the ODS gets them with `;` between arguments.
FORMULAS = [
    ("text_dddd", 'TEXT(DATE(2024,3,5),"dddd")'),
    ("text_mmmm", 'TEXT(DATE(2024,3,5),"mmmm")'),
    ("text_dd/mm/yyyy", 'TEXT(DATE(2024,3,5),"dd/mm/yyyy")'),
    ("text_[$-409]dddd", 'TEXT(DATE(2024,3,5),"[$-409]dddd")'),
    ("text_[$-407]dddd", 'TEXT(DATE(2024,3,5),"[$-407]dddd")'),
    ("text_#,##0.00", 'TEXT(1234.5,"#,##0.00")'),
    ("text_#.##0,00", 'TEXT(1234.5,"#.##0,00")'),
    ("text_0.0", 'TEXT(1.5,"0.0")'),
    ("text_hh:mm_AM/PM", 'TEXT(0.5625,"hh:mm AM/PM")'),
    ("value_1,5", 'VALUE("1,5")'),
    ("value_1.5", 'VALUE("1.5")'),
    ("value_5/3/2024", 'VALUE("5/3/2024")'),
    ("value_1.234,5", 'VALUE("1.234,5")'),
    ("numbervalue_1,5", 'NUMBERVALUE("1,5")'),
    ("numbervalue_1.5", 'NUMBERVALUE("1.5")'),
    ("fixed", "FIXED(1234.5,2)"),
    ("dollar", "DOLLAR(1234.5,2)"),
    ("number&text", '1.5&""'),
    ("date&text", 'DATE(2024,3,5)&""'),
    ("bool&text", 'TRUE()&""'),
    ("a<B", '"a"<"B"'),
    ("ñ<o", '"ñ"<"o"'),
    ("ä<b", '"ä"<"b"'),
    ("z<ä", '"z"<"ä"'),
    ("ch<d", '"ch"<"d"'),
    ("text5/3/2024+0", '"5/3/2024"+0'),
    ("text1,5+0", '"1,5"+0'),
    ("datevalue_5-Mar-2024", 'DATEVALUE("5-Mar-2024")'),
    ("datevalue_5-Mär-2024", 'DATEVALUE("5-Mär-2024")'),
]
DATE = 45356  # 2024-03-05
# (item, value, xf of XLSX, data style of ODS)
DISPLAYS = [
    ("short_date", DATE, 2, "N_auto_date"),
    ("dddd", DATE, 3, "N_dddd"),
    ("[$-407]dddd", DATE, 4, "N_dddd_de"),
    ("[$-409]dddd", DATE, 8, "N_dddd_en"),
    ("#,##0.00", 1234.5, 5, "N_num"),
    ("[$-407]#,##0.00", 1234.5, 6, "N_num_de"),
    ("builtin4", 1234.5, 7, "N_num"),
    ("general_1.5", 1.5, 0, None),
]
TEXTS = [("text_5/3/2024", "5/3/2024"), ("text_1,5", "1,5"), ("text_1.5", "1.5")]
ENTRIES = [
    ("formula", "5/3"),
    ("formula", "5/3/2024"),
    ("formula", "1,5"),
    ("formula", "1.5"),
    ("formula", "1.234,5"),
    ("formula", "1,234.5"),
    ("formula", "TRUE"),
    ("formula", "VERDADERO"),
    ("formula", "WAHR"),
    ("formula", "=SUM(1;2)"),
    ("formula", "=SUM(1,2)"),
    ("formula", "=SUM(1.5;2)"),
    ("formula", "=SUMME(1;2)"),
    ("formula", "=SUMA(1;2)"),
    ("string", "1,5"),
    ("string", "5/3/2024"),
]
CSV_LINES = [
    "1,5",
    "1.5",
    "5/3/2024",
    "1.234,5",
    "1,234.5",
    "TRUE",
    "VERDADERO",
    "WAHR",
    "5-Mär-2024",
]
# `FilterOptions` of the text import: tab, double quote, UTF-8, first line 1, no column formats, and the
# language as the sixth field when the item names one.
CSV_OPTIONS = [
    ("csv-nolang", "9,34,76,1,,"),
    ("csv-1033", "9,34,76,1,,1033"),
    ("csv-9226", "9,34,76,1,,9226"),
]

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NUM_FMTS = [
    (164, "[$-407]General"),
    (165, "dddd"),
    (166, "[$-407]dddd"),
    (167, "#,##0.00"),
    (168, "[$-407]#,##0.00"),
    (169, "[$-409]dddd"),
    (170, "[$-240A]General"),
]
XFS = [0, 164, 14, 165, 166, 167, 168, 4, 169, 170]
XLSX_COLUMN_XF = {"A": 0, "B": 1, "C": 9}


def xlsx(path, document_language=None):
    """An XLSX package; `document_language` is the `dc:language` of `docProps/core.xml` when given."""
    rows = []
    for index, (_, formula) in enumerate(FORMULAS):
        r = index + 1
        rows.append(
            f'<row r="{r}">'
            + "".join(
                f'<c r="{c}{r}" s="{xf}"><f>{escape(formula.replace("NUMBERVALUE(", "_xlfn.NUMBERVALUE("))}</f></c>'
                for c, xf in XLSX_COLUMN_XF.items()
            )
            + "</row>"
        )
    base = len(FORMULAS) + 1
    for index, (_, value, xf, _) in enumerate(DISPLAYS):
        r = base + index
        rows.append(f'<row r="{r}"><c r="A{r}" s="{xf}"><v>{value}</v></c></row>')
    base += len(DISPLAYS)
    for index, (_, text) in enumerate(TEXTS):
        r = base + index
        rows.append(
            f'<row r="{r}"><c r="A{r}" t="inlineStr"><is><t>{escape(text)}</t></is></c></row>'
        )
    fmts = "".join(
        f'<numFmt numFmtId="{i}" formatCode={quoteattr(code)}/>' for i, code in NUM_FMTS
    )
    xfs = "".join(
        f'<xf numFmtId="{n}" fontId="0" fillId="0" borderId="0" xfId="0"'
        f"{' applyNumberFormat="1"' if n else ''}/>"
        for n in XFS
    )
    styles = (
        f'<styleSheet xmlns="{MAIN}"><numFmts count="{len(NUM_FMTS)}">{fmts}</numFmts>'
        '<fonts count="1"><font><sz val="10"/><name val="Arial"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f'<cellXfs count="{len(XFS)}">{xfs}</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>',
        )
        z.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>',
        )
        language = (
            f"<dc:language>{document_language}</dc:language>"
            if document_language
            else ""
        )
        z.writestr(
            "docProps/core.xml",
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            f'xmlns:dc="http://purl.org/dc/elements/1.1/">{language}</cp:coreProperties>',
        )
        z.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/></Relationships>',
        )
        z.writestr("xl/styles.xml", styles)
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<worksheet xmlns="{MAIN}"><sheetData>{"".join(rows)}</sheetData></worksheet>',
        )


def odf_formula(formula):
    """The formula with `;` between arguments, the separator of ODF, outside the strings."""
    out, quoted = [], False
    for char in formula:
        if char == '"':
            quoted = not quoted
        out.append(";" if char == "," and not quoted else char)
    return "of:=" + "".join(out)


NS = (
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
    'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
    'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" '
    'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
    'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"'
)


def lang(tag):
    language, country = tag.split("-")
    return f' number:language="{language}" number:country="{country}"'


def data_styles():
    dow = '<number:day-of-week number:style="long"/>'
    num = '<number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1" number:grouping="true"/>'
    return (
        '<number:date-style style:name="N_auto_date" number:automatic-order="true"><number:day/><number:text>/</number:text>'
        '<number:month/><number:text>/</number:text><number:year number:style="long"/></number:date-style>'
        f'<number:date-style style:name="N_dddd">{dow}</number:date-style>'
        f'<number:date-style style:name="N_dddd_de"{lang("de-DE")}>{dow}</number:date-style>'
        f'<number:date-style style:name="N_dddd_en"{lang("en-US")}>{dow}</number:date-style>'
        f'<number:number-style style:name="N_num">{num}</number:number-style>'
        f'<number:number-style style:name="N_num_de"{lang("de-DE")}>{num}</number:number-style>'
        f'<number:number-style style:name="N_gen_de"{lang("de-DE")}><number:number number:min-integer-digits="1"/></number:number-style>'
    )


def ods(path, tag, document_language=None):
    """An ODS package whose default style of cells has the locale `tag`, and whose `meta.xml` has the
    `dc:language` `document_language` when given."""
    default = ""
    if tag:
        language, country = tag.split("-")
        default = (
            f'<style:text-properties fo:language="{language}" fo:country="{country}"/>'
        )
    styles = (
        f"<office:document-styles {NS}><office:styles>{data_styles()}"
        f'<style:default-style style:family="table-cell">{default}</style:default-style>'
        '<style:style style:name="Default" style:family="table-cell"/>'
        "</office:styles></office:document-styles>"
    )
    automatic = [
        '<style:style style:name="C_lang_de" style:family="table-cell" style:parent-style-name="Default">'
        '<style:text-properties fo:language="de" fo:country="DE"/></style:style>',
        '<style:style style:name="C_num_de" style:family="table-cell" style:parent-style-name="Default" '
        'style:data-style-name="N_gen_de"/>',
    ]
    for _, _, _, data in DISPLAYS:
        if data:
            automatic.append(
                f'<style:style style:name="C_{data}" style:family="table-cell" '
                f'style:parent-style-name="Default" style:data-style-name="{data}"/>'
            )
    rows = []
    for _, formula in FORMULAS:
        f = quoteattr(odf_formula(formula))
        rows.append(
            f"<table:table-row><table:table-cell table:formula={f}/>"
            f'<table:table-cell table:style-name="C_lang_de" table:formula={f}/>'
            f'<table:table-cell table:style-name="C_num_de" table:formula={f}/></table:table-row>'
        )
    for _, value, _, data in DISPLAYS:
        style = f' table:style-name="C_{data}"' if data else ""
        kind = "date" if data and "dddd" in data or data == "N_auto_date" else "float"
        attr = (
            'office:date-value="2024-03-05"'
            if kind == "date"
            else f'office:value="{value}"'
        )
        rows.append(
            f'<table:table-row><table:table-cell{style} office:value-type="{kind}" {attr}/></table:table-row>'
        )
    for _, text in TEXTS:
        rows.append(
            f'<table:table-row><table:table-cell office:value-type="string"><text:p>{escape(text)}</text:p>'
            f"</table:table-cell><table:table-cell><text:p>{escape(text)}</text:p></table:table-cell></table:table-row>"
        )
    content = (
        f"<office:document-content {NS}><office:automatic-styles>{''.join(automatic)}</office:automatic-styles>"
        f'<office:body><office:spreadsheet><table:table table:name="S1">'
        f'<table:table-column table:number-columns-repeated="3"/>{"".join(rows)}</table:table>'
        "</office:spreadsheet></office:body></office:document-content>"
    )
    manifest = (
        '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
        '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
        '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
        '<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>'
        '<manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>'
    )
    language = (
        f"<dc:language>{document_language}</dc:language>" if document_language else ""
    )
    meta = (
        '<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" office:version="1.3">'
        f"<office:meta>{language}</office:meta></office:document-meta>"
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "mimetype",
            "application/vnd.oasis.opendocument.spreadsheet",
            zipfile.ZIP_STORED,
        )
        z.writestr("META-INF/manifest.xml", manifest, zipfile.ZIP_DEFLATED)
        z.writestr("content.xml", content, zipfile.ZIP_DEFLATED)
        z.writestr("styles.xml", styles, zipfile.ZIP_DEFLATED)
        z.writestr("meta.xml", meta, zipfile.ZIP_DEFLATED)


def start(work, keys, env):
    user = work / "profile" / "user"
    user.mkdir(parents=True)
    items = "".join(
        f'<item oor:path="{p}"><prop oor:name="{n}" oor:op="fuse"><value>{v}</value></prop></item>'
        for p, n, v in keys
    )
    (user / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" '
        'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"{items}</oor:items>",
        encoding="utf-8",
    )
    pipe = "p" + uuid.uuid4().hex[:8]
    command = [
        "soffice",
        f"-env:UserInstallation={(work / 'profile').as_uri()}",
        "--headless",
        "--norestore",
        "--nologo",
        "--nodefault",
        "--nolockcheck",
        f"--accept=pipe,name={pipe};urp;StarOffice.ComponentContext",
    ]
    with (work / "soffice.log").open("wb") as log:
        office = subprocess.Popen(
            command,
            stdout=log,
            stderr=log,
            start_new_session=True,
            env={**os.environ, **env},
        )
    return office, pipe


def locale_text(locale):
    return (
        "-".join(
            part for part in (locale.Language, locale.Country, locale.Variant) if part
        )
        or "(empty)"
    )


def observation(cell):
    error = cell.getError()
    if error:
        return f"e:{error}:{cell.getString()}"
    kind = cell.getType()
    if kind == EMPTY:
        return "empty"
    if kind == TEXT:
        return "text:" + cell.getString()
    if kind == FORMULA and cell.FormulaResultType2 == STRING:
        return "s:" + cell.getString()
    return f"n:{cell.getValue()!r} shown:{cell.getString()}"


def config_value(context, path, name):
    provider = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.configuration.ConfigurationProvider", context
    )
    access = provider.createInstanceWithArguments(
        "com.sun.star.configuration.ConfigurationAccess",
        (oracle.property_value("nodepath", path),),
    )
    value = access.getByName(name)
    return "(empty)" if value in ("", None) else str(value)


NATIVE = 3  # com.sun.star.sheet.FormulaLanguage
LANGUAGES = {"ODFF": 0, "ENGLISH": 2, "NATIVE": 3, "OOXML": 5, "API": 6}
SEPARATOR_GROUPS = {
    "SEPARATORS": 1,
    "ARRAY_SEPARATORS": 2,
}  # com.sun.star.sheet.FormulaMapGroup
ALL_GROUPS = 0x7FFFFFFF


def native_formula(document, cell):
    """The formula printed with the opcode map of the interface (`FormulaLanguage.NATIVE`)."""
    mapper = document.createInstance("com.sun.star.sheet.FormulaOpCodeMapper")
    parser = document.createInstance("com.sun.star.sheet.FormulaParser")
    parser.OpCodeMap = mapper.getAvailableMappings(NATIVE, ALL_GROUPS)
    parser.CompileEnglish = False
    return parser.printFormula(cell.getTokens(), cell.getCellAddress())


def separator_maps(document):
    """`(item, value)` with the separators that each formula language of the office maps."""
    mapper = document.createInstance("com.sun.star.sheet.FormulaOpCodeMapper")
    for language, number in LANGUAGES.items():
        for group, code in SEPARATOR_GROUPS.items():
            entries = mapper.getAvailableMappings(number, code)
            yield f"{language}/{group}", " ".join(entry.Name for entry in entries)


def observe_sheet(write, document, sheet, with_columns):
    for row, (item, _) in enumerate(FORMULAS):
        for column, letter in enumerate(with_columns):
            cell = sheet.getCellByPosition(column, row)
            write(f"{item}@{letter}", observation(cell))
        cell = sheet.getCellByPosition(0, row)
        write(f"{item}@getFormula", cell.getFormula())
        write(f"{item}@native", native_formula(document, cell))
    base = len(FORMULAS)
    for index, (item, *_rest) in enumerate(DISPLAYS):
        write(f"display_{item}", observation(sheet.getCellByPosition(0, base + index)))
    base += len(DISPLAYS)
    for index, (item, _) in enumerate(TEXTS):
        write(f"{item}@typed", observation(sheet.getCellByPosition(0, base + index)))
        write(f"{item}@untyped", observation(sheet.getCellByPosition(1, base + index)))


def observe_entries(write, sheet):
    for index, (kind, text) in enumerate(ENTRIES):
        cell = sheet.getCellByPosition(25, index)
        if kind == "formula":
            cell.setFormula(text)
        else:
            cell.setString(text)
        shown = observation(cell)
        if cell.getType() == FORMULA:
            shown += f" getFormula:{cell.getFormula()}"
        write(f"entry_{kind}_{text}", shown)


def observe_document(write, document):
    write("doc.CharLocale", locale_text(document.CharLocale))
    sheet = document.Sheets.getByIndex(0)
    write("cellA1.CharLocale", locale_text(sheet.getCellByPosition(0, 0).CharLocale))
    write("cellB1.CharLocale", locale_text(sheet.getCellByPosition(1, 0).CharLocale))
    write(
        "DocumentProperties.Language", locale_text(document.DocumentProperties.Language)
    )
    formats = document.NumberFormats
    for kind, name in ((2, "DATE"), (16, "NUMBER")):
        key = formats.getStandardFormat(kind, Locale())
        props = formats.getByKey(key)
        write(
            f"standard_{name}_format",
            f"{props.FormatString} locale:{locale_text(props.Locale)}",
        )
    for item, value in separator_maps(document):
        write(f"separators_{item}", value)


MARKERS = re.compile(
    r'(?:fo|style|number):(?:language|country|script)(?:-asian|-complex)?="[^"]*"'
    r'|<dc:language>[^<]*</dc:language>|\[\$[^\]]*\]|xml:lang="[^"]*"|lang="[^"]*"|<a:(?:latin|ea|cs) [^>]*>'
)


def saved_markers(path):
    found = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.endswith(".xml"):
                continue
            text = z.read(name).decode("utf-8", "replace")
            for match in MARKERS.findall(text):
                found.setdefault(name, {}).setdefault(match, 0)
                found[name][match] += 1
    return found


def save(document, path, filter_name):
    document.storeToURL(
        path.as_uri(), (oracle.property_value("FilterName", filter_name),)
    )


def run_profile(name, keys, env, sources, csv, out, saved, config):
    work = Path(tempfile.mkdtemp(prefix=f"l10n_{name}_", dir=oracle_work()))
    office, pipe = start(work, keys, env)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        for path_key, item in CONFIG_KEYS:
            try:
                config.write(
                    f"{name}\toffice\t{path_key}/{item}\t{config_value(context, path_key, item)}\n"
                )
            except NoSuchElementException as error:
                config.write(
                    f"{name}\toffice\t{path_key}/{item}\tfailed:{type(error).__name__}\n"
                )
        hidden = oracle.property_value("Hidden", True)
        documents = [(label, path, (hidden,)) for label, path in sources]
        documents.append(("new", "private:factory/scalc", (hidden,)))
        for label, filter_options in CSV_OPTIONS:
            documents.append(
                (
                    label,
                    csv,
                    (
                        hidden,
                        oracle.property_value(
                            "FilterName", "Text - txt - csv (StarCalc)"
                        ),
                        oracle.property_value("FilterOptions", filter_options),
                    ),
                )
            )
        for label, path, args in documents:
            url = path if isinstance(path, str) else path.as_uri()
            document = desktop.loadComponentFromURL(url, "_blank", 0, args)

            def write(item, value, label=label):
                clean = value.replace("\t", "\\t").replace("\n", "\\n")
                out.write(f"{name}\t{label}\t{item}\t{clean}\n")

            sheet = document.Sheets.getByIndex(0)
            if label == "new":
                for row, (_, formula) in enumerate(FORMULAS):
                    sheet.getCellByPosition(0, row).setFormula(
                        "=" + odf_formula(formula)[4:]
                    )
            if not label.startswith("csv"):
                document.calculateAll()
                observe_sheet(write, document, sheet, "ABC" if label != "new" else "A")
                observe_entries(write, sheet)
            else:
                for row, text in enumerate(CSV_LINES):
                    write(f"csv_{text}", observation(sheet.getCellByPosition(0, row)))
            observe_document(write, document)
            if not label.startswith("csv"):
                for extension, filter_name in (
                    ("xlsx", "Calc MS Excel 2007 XML"),
                    ("ods", "calc8"),
                ):
                    target = work / f"{label}.saved.{extension}"
                    save(document, target, filter_name)
                    for part, matches in sorted(saved_markers(target).items()):
                        for match, count in sorted(matches.items()):
                            saved.write(
                                f"{name}\t{label}->{extension}\t{part}\t{match} x{count}\n"
                            )
            document.close(True)
        try:
            desktop.terminate()
        except DisposedException:  # the office ends the connection when it terminates
            pass
        deadline = time.monotonic() + 20
        while office.poll() is None and time.monotonic() < deadline:
            time.sleep(0.25)
        if office.poll() is None:
            config.write(f"{name}\toffice-still-running\t-\t-\n")
            return
        written = (work / "profile" / "user" / "registrymodifications.xcu").read_text(
            encoding="utf-8"
        )
        for match in re.finditer(
            r'<item oor:path="([^"]*(?:L10N|Linguistic/General|Formula/Syntax)[^"]*)">'
            r'<prop oor:name="([^"]+)"[^>]*>(?:<value>([^<]*)</value>|<value/>)?',
            written,
        ):
            config.write(
                f"{name}\tprofile-after\t{match.group(1)}/{match.group(2)}\t{match.group(3) or '(empty)'}\n"
            )
    finally:
        oracle.kill_office(office)


def oracle_work():
    return Path(
        os.environ.get("SHEETRS_WORK", "/home/cosmoscalibur/.cache/sheetrs-work")
    )


def main():
    output = Path(sys.argv[1])
    output.mkdir(parents=True, exist_ok=True)
    books = Path(tempfile.mkdtemp(prefix="l10n_books_", dir=oracle_work()))
    xlsx(books / "book.xlsx")
    xlsx(books / "dclang-de-DE.xlsx", "de-DE")
    sources = [
        ("xlsx", books / "book.xlsx"),
        ("xlsx-dclang-de-DE", books / "dclang-de-DE.xlsx"),
    ]
    for tag in (None, "en-US", "es-CO", "de-DE"):
        label = f"ods-{tag or 'none'}"
        ods(books / f"{label}.ods", tag)
        sources.append((label, books / f"{label}.ods"))
    ods(books / "ods-dclang-de-DE.ods", None, "de-DE")
    sources.append(("ods-dclang-de-DE", books / "ods-dclang-de-DE.ods"))
    (books / "book.csv").write_text("\n".join(CSV_LINES) + "\n", encoding="utf-8")
    only = os.environ.get("L10N_PROFILES")
    with (
        open(output / "l10n_office_observations.tsv", "w", encoding="utf-8") as out,
        open(output / "l10n_office_saved.tsv", "w", encoding="utf-8") as saved,
        open(output / "l10n_office_config.tsv", "w", encoding="utf-8") as config,
    ):
        for name, keys, env in PROFILES:
            if only and name not in only.split(","):
                continue
            run_profile(
                name, keys, env, sources, books / "book.csv", out, saved, config
            )
            print("done", name, flush=True)


if __name__ == "__main__":
    main()
