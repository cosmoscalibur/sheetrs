#!/usr/bin/env python3
"""Tells which `table:formula` texts LibreOffice compiles when it loads an ODS.

`compile_check.py <formulas> <output> [--shared]` reads one `table:formula` text per line (prefix included)
and writes `text<TAB>kept<TAB>error` lines, in the order of the input: `kept` is `1` when a cell with its own
style that caches the number 5 still holds that 5 after the load, and `0` when LibreOffice
calculated it again or gave an error, which is what it does with a text that does not compile. `error` is the code of the error
the cell holds, `0` when it holds none. Each text has a document of its own unless `--shared` puts them all in one.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import quoteattr


spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

NAMESPACES = (
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
    'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
    'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" '
    'xmlns:oooc="http://openoffice.org/2004/calc" '
    'xmlns:msoxl="http://schemas.microsoft.com/office/excel/formula" '
    'xmlns:ff="urn:oasis:names:tc:opendocument:xmlns:of:1.2" '
    'xmlns:bar="urn:example:other"'
)
MANIFEST = (
    '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest '
    'xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
    '<manifest:file-entry manifest:full-path="/" '
    'manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
    '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
    "</manifest:manifest>"
)
COLUMN = 5
# How many times a load that gives no document is tried before it counts as a failure.
LOADS = 3


def package(path, formulas):
    rows = "".join(
        "<table:table-row>"
        '<table:table-cell table:number-columns-repeated="5"/>'
        f'<table:table-cell table:style-name="ce1" table:formula={quoteattr(text, {chr(10): "&#10;"})} '
        'office:value-type="float" office:value="5"/></table:table-row>'
        for text in formulas
    )
    content = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content {NAMESPACES} '
        'office:version="1.3"><office:body><office:spreadsheet>'
        f'<table:table table:name="S1">{rows}</table:table>'
        "</office:spreadsheet></office:body></office:document-content>"
    )
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr(
            zipfile.ZipInfo("mimetype"),
            "application/vnd.oasis.opendocument.spreadsheet",
        )
        archive.writestr("content.xml", content)
        archive.writestr("META-INF/manifest.xml", MANIFEST)


def check(formulas, isolated=False):
    """Returns `(kept, error)` for each text of `formulas`, in order.

    A formula that reads a range with other formula cells in it is calculated again when one of
    them is, so the texts of a document do not tell for each other whether they compile. With
    `isolated` each text has a document of its own, where the only cell that holds a formula is
    its cell.
    """
    pipe = f"sheetrs_compile_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-compile-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            groups = [[text] for text in formulas] if isolated else [formulas]
            found = []
            for number, group in enumerate(groups):
                path = work / f"formulas{number}.ods"
                package(path, group)
                for _ in range(LOADS):
                    document = desktop.loadComponentFromURL(
                        path.as_uri(),
                        "_blank",
                        0,
                        (oracle.property_value("Hidden", True),),
                    )
                    if document is not None:
                        break
                if document is None:
                    # A document that does not load has no cell: reported as an error of no code.
                    found.extend((False, -1) for _ in group)
                    path.unlink()
                    continue
                sheet = document.Sheets.getByIndex(0)
                area = sheet.getCellRangeByPosition(
                    COLUMN, 0, COLUMN, max(len(group) - 1, 0)
                )
                values = area.getDataArray()
                for row in range(len(group)):
                    error = sheet.getCellByPosition(COLUMN, row).getError()
                    found.append((error == 0 and values[row][0] == 5.0, error))
                document.close(True)
                path.unlink()
            desktop.terminate()
            return found
        finally:
            oracle.kill_office(office)
            office.wait()


def main():
    isolated = "--shared" not in sys.argv[3:]
    source, target = Path(sys.argv[1]), Path(sys.argv[2])
    formulas = source.read_text(encoding="utf-8").splitlines()
    with target.open("w", encoding="utf-8") as out:
        for text, (kept, error) in zip(formulas, check(formulas, isolated)):
            out.write(f"{text}\t{int(kept)}\t{error}\n")


if __name__ == "__main__":
    main()
