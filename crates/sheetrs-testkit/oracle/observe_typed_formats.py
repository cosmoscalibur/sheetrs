#!/usr/bin/env python3
"""Observes the number format that the office gives a General cell with what is typed, in each locale.

`observe_typed_formats.py <locales.json> <output>`: for each locale of the table the office starts with that system
locale (`observe_locale.py`), types one value of each kind by replacing all, and writes the codes that the XLSX export
gives the cells: `tag<TAB>` and one code for each of `KINDS`, empty where the cell keeps the General format.
"""

import html
import importlib.util
import json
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

# The order of the columns of the output, and of `sheetrs_core::TypedKind`.
KINDS = [
    "percent",
    "date",
    "date_time",
    "iso_date",
    "iso_date_time",
    "iso_t",
    "time",
    "elapsed",
    "minutes",
    "scientific",
    "currency",
]


def inputs(item):
    """The typed values of each kind, written as `item`, a locale of the table, writes them: those of a kind with
    several are tried in order, and the first that the office reads gives its format."""
    decimal = item["decimal"]
    patterns = item["date_acceptance_patterns"]
    # A pattern written as ISO 8601 takes the formats of that standard, which have their own kinds, so it is tried
    # after the other patterns of the locale, those without a year among them.
    ranked = sorted(patterns, key=lambda p: (p.startswith("Y-"), not all(c in p for c in "DMY")))
    dates = [p.replace("Y", "2024").replace("M", "3").replace("D", "25") for p in ranked]
    return [
        ["12%"],
        dates,
        [date + " 10:30" for date in dates],
        ["2024-03-25"],
        ["2024-03-25 10:30"],
        ["2024-03-25T10:30:00"],
        ["12:30"],
        ["25:00"],
        ["02:03" + item["time_100sec_separator"] + "5"],
        ["1" + decimal + "5E2"],
        [item["currency"]["symbol"] + "1234"],
    ]


def codes(path, count):
    """The number format of each of the first `count` cells of column A, empty for General and for a text."""
    package = zipfile.ZipFile(path)
    styles = package.read("xl/styles.xml").decode()
    sheet = package.read("xl/worksheets/sheet1.xml").decode()
    written = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))
    formats = re.findall(
        r'<xf numFmtId="(\d+)"', styles.split("<cellXfs")[1].split("</cellXfs>")[0]
    )
    found = []
    for row in range(count):
        cell = re.search(r'<c r="A%d"(?: s="(\d+)")?(?: t="(\w+)")?' % (row + 1), sheet)
        code = html.unescape(written.get(formats[int(cell[1] or 0)], ""))
        found.append("" if cell[2] == "s" or code.lower() == "general" else code)
    return found


def observe(item):
    tag = item["tag"]
    kinds = inputs(item)
    typed = [text for texts in kinds for text in texts]
    work = Path(tempfile.mkdtemp(prefix="typed_", dir=config.WORK))
    office, pipe = locale_probe.start(work, tag)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        document = oracle.new_document(desktop)
        sheet = document.Sheets.getByIndex(0)
        for row, text in enumerate(typed):
            sheet.getCellByPosition(0, row).setString("q" + text)
        # Replacing types what is left, which writing a string does not.
        descriptor = sheet.createReplaceDescriptor()
        descriptor.SearchString = "q"
        descriptor.ReplaceString = ""
        sheet.replaceAll(descriptor)
        out = work / "typed.xlsx"
        document.storeToURL(
            out.as_uri(),
            (oracle.property_value("FilterName", "Calc MS Excel 2007 XML"),),
        )
        document.close(True)
        found = iter(codes(out, len(typed)))
        return [next((code for code in [next(found) for _ in texts] if code), "") for texts in kinds]
    finally:
        oracle.kill_office(office)


def main():
    source, output = sys.argv[1:3]
    items = json.loads(Path(source).read_text(encoding="utf-8"))
    with open(output, "w", encoding="utf-8") as out:
        for item in items:
            out.write("\t".join([item["tag"], *observe(item)]) + "\n")


if __name__ == "__main__":
    main()
