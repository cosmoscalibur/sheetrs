#!/usr/bin/env python3
"""Makes workbooks whose rows and columns have number formats, in the formats the office writes.

`write_line_formats.py <output-directory>` gives the column A the format `0.00%`, the column C
`YYYY-MM-DD` and the row 5 `#,##0.00` (the row after the columns), puts numbers in A3, B2 and C9,
and stores the workbook as `lines.ods` and `lines.xlsx` in the directory.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)


def main():
    target = Path(sys.argv[1]).resolve()
    pipe = f"sheetrs_write_line_formats_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-write-line-formats-") as directory:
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

            def key(code):
                found = formats.queryKey(code, locale, False)
                return found if found != -1 else formats.addNew(code, locale)

            sheet.Columns.getByIndex(0).NumberFormat = key("0.00%")
            sheet.Columns.getByIndex(2).NumberFormat = key("YYYY-MM-DD")
            sheet.Rows.getByIndex(4).NumberFormat = key("#,##0.00")
            sheet.getCellByPosition(0, 2).Value = 0.25
            sheet.getCellByPosition(1, 1).Value = 7.5
            sheet.getCellByPosition(2, 8).Value = 44000.5
            for name, filter_name in (("lines.ods", "calc8"), ("lines.xlsx", "Calc MS Excel 2007 XML")):
                document.storeToURL(
                    (target / name).as_uri(),
                    (oracle.property_value("FilterName", filter_name),),
                )
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
