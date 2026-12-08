#!/usr/bin/env python3
"""Observes what LibreOffice makes of workbook parts that are odd: sheet names it cannot use or that
repeat, a sheet whose relationship is missing, an undefined entity or a cut part.

`observe_workbook.py <output>` writes `case<TAB>sheet names given, joined by |<TAB>loaded<TAB>sheet names found, joined by |<TAB>A1 of each sheet`.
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
CASES = {
    "plain": (["S1", "S2"], None, None),
    "duplicate": (["A", "A"], None, None),
    "duplicate_case": (["a", "A"], None, None),
    "slash": (["a/b"], None, None),
    "colon": (["a:b"], None, None),
    "star_question": (["a*b?c"], None, None),
    "brackets": (["a[b]c"], None, None),
    "leading_apostrophe": (["'x"], None, None),
    "trailing_apostrophe": (["x'"], None, None),
    "empty": ([""], None, None),
    "long": (["x" * 40], None, None),
    "history": (["History"], None, None),
    "missing_relationship": (["A", "B"], "drop_second", None),
    "undefined_entity": (["a&foo;b", "B"], None, None),
    "character_reference": (["a&#38;b&#60;"], None, None),
    "cut_workbook": (["A", "B"], None, "cut"),
    "second_invalid": (["S1", "a/b"], None, None),
    "two_invalid": (["a/b", "a/b"], None, None),
    "three_mixed": (["S1", "a/b", "c:d"], None, None),
    "empty_between": (["", "S2", ""], None, None),
    "invalid_then_valid": (["x'", "S1"], None, None),
    "taken_sheet_name": (["Sheet2", "a/b"], None, None),
    "duplicate_three": (["A", "A", "A_2", "a"], None, None),
    "missing_first": (["A", "B"], "drop_first", None),
}


def sheet(index):
    return (
        f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>{index + 1}</v></c></row></sheetData></worksheet>'
    )


def package(path, names, mode, cut):
    sheets = "".join(f'<sheet name="{n}" sheetId="{i + 1}" r:id="rId{i + 1}"/>' for i, n in enumerate(names))
    workbook = f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets>{sheets}</sheets></workbook>'
    if cut:
        workbook = workbook[: workbook.index("</sheets>") - 10]
    rels = "".join(
        f'<Relationship Id="rId{i + 1}" Type="{RELS}/worksheet" Target="worksheets/sheet{i + 1}.xml"/>'
        for i in range(len(names))
        if not ((mode == "drop_second" and i == 1) or (mode == "drop_first" and i == 0))
    )
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(len(names))
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            f"{overrides}</Types>",
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr("xl/workbook.xml", workbook)
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>',
        )
        for i in range(len(names)):
            z.writestr(f"xl/worksheets/sheet{i + 1}.xml", sheet(i))


def ods_package(path, names):
    ns = (
        'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
        'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"'
    )
    tables = "".join(
        f'<table:table table:name="{n}"><table:table-row><table:table-cell office:value-type="float" office:value="{i + 1}"/></table:table-row></table:table>'
        for i, n in enumerate(names)
    )
    content = f'<?xml version="1.0"?><office:document-content {ns} office:version="1.4"><office:body><office:spreadsheet>{tables}</office:spreadsheet></office:body></office:document-content>'
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet", zipfile.ZIP_STORED)
        z.writestr(
            "META-INF/manifest.xml",
            '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.4">'
            '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
            '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>',
        )
        z.writestr("content.xml", content)


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="workbook_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for name, (names, mode, cut) in CASES.items():
                given = "|".join(names)
                path = work / f"{name}.xlsx"
                package(path, names, mode, cut)
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                if document is None:
                    out.write(f"{name}\t{given}\tno\t\t\n")
                    continue
                sheets = document.Sheets
                found = list(sheets.ElementNames)
                values = [sheets.getByIndex(i).getCellByPosition(0, 0).getString() for i in range(len(found))]
                out.write(f"{name}\t{given}\tyes\t{'|'.join(found)}\t{'|'.join(values)}\n")
                document.close(True)
            for name, (names, mode, cut) in CASES.items():
                given = "|".join(names)
                if mode or cut:
                    continue
                path = work / f"{name}.ods"
                ods_package(path, names)
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                if document is None:
                    out.write(f"ods_{name}\t{given}\tno\t\t\n")
                    continue
                sheets = document.Sheets
                found = list(sheets.ElementNames)
                values = [sheets.getByIndex(i).getCellByPosition(0, 0).getString() for i in range(len(found))]
                out.write(f"ods_{name}\t{given}\tyes\t{'|'.join(found)}\t{'|'.join(values)}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
