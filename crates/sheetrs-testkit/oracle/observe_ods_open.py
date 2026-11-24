#!/usr/bin/env python3
"""Observes which cells of an ODS file LibreOffice calculates again when it opens the file.

`observe_ods_open.py <output>` writes `generator<TAB>cell<TAB>type<TAB>value` for the cells of a document
whose formulas cache a value that is not their result (`999` for `=1+1`), for several values of the
`meta:generator` of the file, as the office holds them after the load.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from xml.sax.saxutils import quoteattr
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
META = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0"
CALCEXT = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"

GENERATORS = {
    "none": None,
    "current": "LibreOffice/26.8.0.0$Linux_X86_64 LibreOffice_project/00000000000000000000000000000000000000",
    "older": "LibreOffice/7.3.1.2$Linux_X86_64 LibreOffice_project/00000000000000000000000000000000000000",
    "windows": "LibreOffice/26.8.0.0$Windows_X86_64 LibreOffice_project/00000000000000000000000000000000000000",
    "openoffice": "OpenOffice/4.1.14$Linux_X86_64 OpenOffice.org_project/414m1$Build-9807",
    "excel": "Microsoft Excel",
    "other": "sheetrs",
}

# (formula, type, cached value): the cached value is not the result of the formula.
LOADS = 3

CELLS = [
    ("of:=[.A2]+1", "styled float", "7"),
    ("of:=[.A1]+1", "styled float", "8"),
    ("of:=[.A1]+0", "float", "9"),
    ("of:=[.A1]+0", "styled float", "9"),
    ("of:=[.A5]", "styled float", "5"),
    ("of:=1/0", "styled error", "#DIV/0!"),
    ("of:=NA()", "styled error", "#N/A"),
    ("of:=[.A7]+1", "float", "4"),
    ("of:=[.A7]+1", "styled float", "4"),
    ("of:=1+1", "styled float", "999"),
    ("of:=[.A10]+1", "float", "5"),
    ("of:=[.A10]+1", "styled float", "5"),
    ("of:=\"x\"&1", "styled float", "5"),

    ("of:=1+1", "float", "999"),
    ("of:=1/0", "float", "5"),
    ("of:=NA()", "float", "5"),
    ("of:=A3+1", "float", "7"),
    ("of:=NOW()", "float", "1"),
    ("of:=A1+1", "float", "7"),
    ("of:=1+1", "string", "abc"),
    ("of:=\"a\"&\"b\"", "float", "3"),
    ("of:=1=1", "float", "5"),
    ("of:=RAND()", "float", "5"),
    ("of:=INDIRECT(\"A1\")", "float", "5"),
    ("of:=A12", "float", "5"),
    ("of:=A13+A12", "float", "9"),
]


def cell_xml(formula, kind, value):
    style = ""
    if kind.startswith("styled "):
        kind = kind[len("styled ") :]
        style = ' table:style-name="ce1"'
    if kind == "error":
        return (
            f'<table:table-cell{style} table:formula={quoteattr(formula)} office:value-type="string" office:string-value="" '
            f'calcext:value-type="error"><text:p>{value}</text:p></table:table-cell>'
        )
    if kind == "string":
        return (
            f'<table:table-cell{style} table:formula={quoteattr(formula)} office:value-type="string" office:string-value="{value}" '
            f'calcext:value-type="string"><text:p>{value}</text:p></table:table-cell>'
        )
    return (
        f'<table:table-cell{style} table:formula={quoteattr(formula)} office:value-type="float" office:value="{value}" '
        f'calcext:value-type="float"><text:p>{value}</text:p></table:table-cell>'
    )


def package(path, generator):
    rows = "".join(f"<table:table-row>{cell_xml(*cell)}</table:table-row>" for cell in CELLS)
    content = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="{OFFICE}" '
        f'xmlns:table="{TABLE}" xmlns:text="{TEXT}" xmlns:calcext="{CALCEXT}" '
        'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:oooc="http://openoffice.org/2004/calc" '
        'xmlns:msoxl="http://schemas.microsoft.com/office/excel/formula" office:version="1.3">'
        f'<office:body><office:spreadsheet><table:table table:name="S1">{rows}</table:table>'
        "</office:spreadsheet></office:body></office:document-content>"
    )
    meta = ""
    if generator:
        meta = (
            f'<?xml version="1.0" encoding="UTF-8"?><office:document-meta xmlns:office="{OFFICE}" '
            f'xmlns:meta="{META}" office:version="1.3"><office:meta><meta:generator>{generator}</meta:generator>'
            "</office:meta></office:document-meta>"
        )
    manifest = (
        '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
        '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
        '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
        + ('<manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>' if generator else "")
        + "</manifest:manifest>"
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("META-INF/manifest.xml", manifest)
        z.writestr("content.xml", content)
        if generator:
            z.writestr("meta.xml", meta)


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="ods_open_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            # The generator that the office itself writes, which is what a file it saved is recognised by.
            blank = oracle.new_document(desktop)
            own = work / "own.ods"
            blank.storeToURL(own.as_uri(), (oracle.property_value("FilterName", oracle.SAVE_FILTERS["ods"]),))
            blank.close(True)
            with zipfile.ZipFile(own) as archive:
                meta = archive.read("meta.xml").decode()
            generator_own = meta.split("<meta:generator>")[1].split("</meta:generator>")[0]
            out.write(f"own generator\t-\t{generator_own}\t\t\n")
            for name, generator in {**GENERATORS, "own": generator_own}.items():
                path = work / f"{name}.ods"
                package(path, generator)
                document = None
                for _ in range(LOADS):
                    document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                    if document is not None:
                        break
                if document is None:
                    out.write(f"{name}\t-\tno document\t\n")
                    continue
                sheet = document.Sheets.getByIndex(0)
                for row, (formula, kind, cached) in enumerate(CELLS):
                    cell = sheet.getCellByPosition(0, row)
                    shown = cell.getString() if cell.getError() == 0 else f"error {cell.getError()}"
                    out.write(f"{name}\tA{row + 1}\t{formula} cached {kind} {cached}\t{shown}\t{cell.getValue()}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
