#!/usr/bin/env python3
"""Observes when LibreOffice calculates again the calls of CELL and INFO, which read what no
reference of the formula names. A new document holds each call in column E (and a reference, a
constant, a CELL inside another expression and a CELL whose type is in a cell, to compare with); it
is saved as XLSX and as ODS with -999 as the cached result of every formula, and loaded: a result
other than -999 was calculated at the load. Then the width of column B changes, an unrelated cell
is edited, the number format of B2 changes, another unrelated cell is edited, and `calculate()` and
`calculateAll()` run, with the results read after each step.

`observe_cell_recalc.py <output>`: a header with the steps, then a line for each formula with its
result after each step; the location of the document is written as `<dir>` and a control
character as `\\u{0000}`.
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
from com.sun.star.lang import Locale

TYPES = [
    "address",
    "col",
    "color",
    "contents",
    "filename",
    "format",
    "parentheses",
    "prefix",
    "protect",
    "row",
    "type",
    "width",
    "sheet",
]
INFOS = [
    "system",
    "osversion",
    "release",
    "numfile",
    "recalc",
    "directory",
    "memavail",
    "memused",
    "totmem",
    "origin",
]


def formulas():
    rows = []
    for kind in TYPES:
        rows.append(f'CELL("{kind}";B2)')
        rows.append(f'CELL("{kind}")')
    rows.extend(f'INFO("{kind}")' for kind in INFOS)
    rows.extend(["B2*2", "1+1", 'CELL("type";B2)&""', "CELL(D1;B2)"])
    return rows


def shown(text):
    """`text` with its control characters escaped (`CELL("prefix")` is U+0000)."""
    return "".join(f"\\u{{{ord(c):04x}}}" if ord(c) < 0x20 else c for c in text)


def read(sheet, rows):
    return [sheet.getCellByPosition(4, r).getString() for r in range(len(rows))]


def stale_xlsx(src, dst):
    zin = zipfile.ZipFile(src)
    zout = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "xl/worksheets/sheet1.xml":
            text = data.decode()

            def fix(m):
                cell = m.group(0)
                if "<f" not in cell or 'r="E' not in cell[:20]:
                    return cell
                cell = re.sub(r'\st="[a-z]+"', "", cell, count=1)
                cell = re.sub(r"<v>.*?</v>", "<v>-999</v>", cell)
                if "<v>" not in cell:
                    cell = cell.replace("</c>", "<v>-999</v></c>")
                return cell

            text = re.sub(r"<c [^>]*>.*?</c>", fix, text, flags=re.S)
            data = text.encode()
        zout.writestr(item, data)
    zout.close()


def stale_ods(src, dst):
    zin = zipfile.ZipFile(src)
    zout = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "content.xml":
            text = data.decode()

            def fix(m):
                cell = m.group(0)
                if "table:formula" not in cell:
                    return cell
                start = re.sub(
                    r'\soffice:(value-type|value|string-value|boolean-value|date-value|time-value)="[^"]*"',
                    "",
                    m.group(1),
                )
                start = re.sub(r'\scalcext:value-type="[^"]*"', "", start)
                start = start.replace(
                    "<table:table-cell",
                    '<table:table-cell office:value-type="float" office:value="-999" calcext:value-type="float"',
                    1,
                )
                return start + "<text:p>-999</text:p></table:table-cell>"

            text = re.sub(
                r"(<table:table-cell [^>]*table:formula[^>]*>)(.*?)</table:table-cell>",
                fix,
                text,
                flags=re.S,
            )
            data = text.encode()
        if item.filename == "mimetype":
            zout.writestr(item, data, compress_type=zipfile.ZIP_STORED)
        else:
            zout.writestr(item, data)
    zout.close()


def main():
    out = Path(sys.argv[1])
    work = Path(tempfile.mkdtemp(prefix="cellprobe_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    rows = formulas()
    lines = []
    try:
        ctx = oracle.connect(office, pipe, work / "soffice.log")
        desktop = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", ctx
        )
        doc = oracle.new_document(desktop)
        sheet = doc.Sheets.getByIndex(0)
        sheet.getCellRangeByName("B2").setValue(1.5)
        sheet.getCellRangeByName("D1").setString("type")
        for row, formula in enumerate(rows):
            sheet.getCellByPosition(4, row).setFormula("=" + formula)
        lines.append(("fresh", read(sheet, rows)))
        for fmt, filt in (("xlsx", "Calc MS Excel 2007 XML"), ("ods", "calc8")):
            base = work / f"base.{fmt}"
            doc.storeToURL(base.as_uri(), (oracle.property_value("FilterName", filt),))
            stale = work / f"stale.{fmt}"
            (stale_xlsx if fmt == "xlsx" else stale_ods)(base, stale)
            loaded = desktop.loadComponentFromURL(
                stale.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
            )
            s = loaded.Sheets.getByIndex(0)
            lines.append((f"{fmt}_load", read(s, rows)))
            # A column width, then an edit of an unrelated cell.
            s.Columns.getByIndex(1).Width = 5000
            lines.append((f"{fmt}_width_noedit", read(s, rows)))
            s.getCellRangeByName("Z100").setValue(7)
            lines.append((f"{fmt}_width_edit", read(s, rows)))
            formats = loaded.NumberFormats
            key = formats.queryKey("0.00%", Locale("en", "US", ""), False)
            if key == -1:
                key = formats.addNew("0.00%", Locale("en", "US", ""))
            s.getCellRangeByName("B2").NumberFormat = key
            s.getCellRangeByName("B2").CharColor = 0xFF0000
            lines.append((f"{fmt}_format_noedit", read(s, rows)))
            s.getCellRangeByName("Z101").setValue(8)
            lines.append((f"{fmt}_format_edit", read(s, rows)))
            loaded.calculate()
            lines.append((f"{fmt}_calculate", read(s, rows)))
            loaded.calculateAll()
            lines.append((f"{fmt}_calculateall", read(s, rows)))
            loaded.close(True)
        directory = work.as_uri()
        with open(out, "w", encoding="utf-8") as handle:
            handle.write("formula\t" + "\t".join(label for label, _ in lines) + "\n")
            for row, formula in enumerate(rows):
                results = (shown(values[row].replace(directory, "<dir>")) for _, values in lines)
                handle.write(formula + "\t" + "\t".join(results) + "\n")
    finally:
        oracle.kill_office(office)


main()
