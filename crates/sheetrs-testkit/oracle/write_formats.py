#!/usr/bin/env python3
"""Makes workbooks whose cells have the number formats of a list, in the formats the office writes.

`write_formats.py <codes> <output-directory>` reads one number format code (as the office shows
it, en_US) per line, gives each to the cell of the first column of its row (the value 1234.5 in
the second), and stores the workbook as `formats.ods` and `formats.xlsx` in the directory, with
what the office makes of each when it saves it again in both formats (`office_<source>.<format>`). A line
that the office does not accept as a format is left as it is, with the cell in `General`.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)


# The values of the cells of a row: a positive number, a negative one, zero, a fraction and text.
VALUES = (1234.5, -1234.5, 0.0, 0.3, "abc")


def store(document, path, filter_name):
    document.storeToURL(path.as_uri(), (oracle.property_value("FilterName", filter_name),))


def main():
    codes = Path(sys.argv[1]).read_text(encoding="utf-8").split("\n")
    if codes and codes[-1] == "":
        codes.pop()
    target = Path(sys.argv[2]).resolve()
    pipe = f"sheetrs_write_formats_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-write-formats-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            document = oracle.new_document(desktop)
            sheet = document.Sheets.getByIndex(0)
            formats = document.NumberFormats
            locale = document.CharLocale
            locale.Language, locale.Country = "en", "US"
            for row, code in enumerate(codes):
                key = formats.queryKey(code, locale, False)
                if key == -1:
                    try:
                        key = formats.addNew(code, locale)
                    except Exception:
                        continue
                for column, value in enumerate(VALUES):
                    cell = sheet.getCellByPosition(column, row)
                    if isinstance(value, str):
                        cell.String = value
                    else:
                        cell.Value = value
                    cell.NumberFormat = key
            filters = (("ods", "calc8"), ("xlsx", "Calc MS Excel 2007 XML"))
            for extension, filter_name in filters:
                store(document, target / f"formats.{extension}", filter_name)
            document.close(True)
            hidden = (oracle.property_value("Hidden", True),)
            for source, _ in filters:
                loaded = desktop.loadComponentFromURL(
                    (target / f"formats.{source}").as_uri(), "_blank", 0, hidden
                )
                for extension, filter_name in filters:
                    store(loaded, target / f"office_{source}.{extension}", filter_name)
                loaded.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
