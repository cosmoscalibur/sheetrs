#!/usr/bin/env python3
"""Observes how LibreOffice reads the name of a function in a formula of an ODS file: the case of the letters, the
prefix `COM.MICROSOFT.` and the names that a function has in the other format.

`observe_ods_function_case.py <output>` writes `written<TAB>formula<TAB>error` for each formula, where `written` is the
text of the formula in the ODS file (after `of:=`) and `formula` is the text the office holds after the load.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

spec = importlib.util.spec_from_file_location(
    "observe_config", Path(__file__).with_name("observe_config.py")
)
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

CASES = [
    "SUM(1)",
    "sum(1)",
    "Sum(1)",
    "MULTIPLE.OPERATIONS([.A1];[.B1];[.C1])",
    "multiple.operations([.A1];[.B1];[.C1])",
    "Multiple.Operations([.A1];[.B1];[.C1])",
    "COM.MICROSOFT.CONCAT([.A1])",
    "com.microsoft.concat([.A1])",
    "Com.Microsoft.Concat([.A1])",
    "COM.MICROSOFT.STDEV.S([.A1:.A3])",
    "com.microsoft.stdev.s([.A1:.A3])",
    "STDEV.S([.A1:.A3])",
    "stdev.s([.A1:.A3])",
    "CONCAT([.A1])",
    "concat([.A1])",
    "ISFORMULA([.A1])",
    "isformula([.A1])",
    "FORMULA([.A1])",
    "formula([.A1])",
    "LOG10(100)",
    "log10(100)",
    "ATAN2(1;1)",
    "atan2(1;1)",
    "NOSUCH(1)",
    "nosuch(1)",
    "TABLE([.A1];[.B1];[.C1])",
    "table([.A1];[.B1];[.C1])",
]


def ods(path):
    table = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    text_ns = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    of_ns = "urn:oasis:names:tc:opendocument:xmlns:of:1.2"
    rows = ""
    for case in CASES:
        formula = escape("of:=" + case, {'"': "&quot;"})
        rows += (
            "<table:table-row><table:table-cell/><table:table-cell "
            f'table:formula="{formula}" office:value-type="float" office:value="0"/></table:table-row>'
        )
    content = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="{office}" xmlns:table="{table}" '
        f'xmlns:text="{text_ns}" xmlns:of="{of_ns}" office:version="1.3"><office:body><office:spreadsheet>'
        f'<table:table table:name="S1"><table:table-column table:number-columns-repeated="2"/>{rows}</table:table>'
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


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="function_case_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        path = work / "function_case.ods"
        ods(path)
        document = desktop.loadComponentFromURL(
            path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
        )
        sheet = document.Sheets.getByIndex(0)
        document.calculateAll()
        with open(output, "w", encoding="utf-8") as out:
            for row, case in enumerate(CASES):
                cell = sheet.getCellByPosition(1, row)
                out.write(f"{case}\t{cell.getFormula()}\t{cell.getError()}\n")
        document.close(True)
        desktop.terminate()
    finally:
        oracle.kill_office(office)
        office.wait()


main()
