#!/usr/bin/env python3
"""Writes the number format that LibreOffice has for each cell of the first column of a workbook.

`dump_formats.py <workbook> <output> [rows]` writes `sheet<TAB>row<TAB>format<TAB>type` for the first
`rows` rows (1000 when not given) of every sheet: the code of the number format of the cell as the
office shows it (`NumberFormats.getByKey(cell.NumberFormat).FormatString`) and its type
(`com.sun.star.util.NumberFormat`, whose bit 1 says that the format is not one of the standard ones),
then the text that the cells of the first five columns show.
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
    source, target = Path(sys.argv[1]).resolve(), sys.argv[2]
    rows = int(sys.argv[3]) if len(sys.argv) > 3 else 1000
    pipe = f"sheetrs_formats_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-formats-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            document = desktop.loadComponentFromURL(
                source.as_uri(),
                "_blank",
                0,
                (oracle.property_value("Hidden", True), oracle.property_value("ReadOnly", True)),
            )
            formats = document.NumberFormats
            with open(target, "w", encoding="utf-8") as out:
                for index, sheet in enumerate(document.Sheets):
                    for row in range(rows):
                        found = formats.getByKey(sheet.getCellByPosition(0, row).NumberFormat)
                        shown = "\t".join(
                            sheet.getCellByPosition(column, row).String.replace("\t", " ").replace("\n", " ")
                            for column in range(5)
                        )
                        out.write(f"{index}\t{row}\t{found.FormatString}\t{found.Type}\t{shown}\n")
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
