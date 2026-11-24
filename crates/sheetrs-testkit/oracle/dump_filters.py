#!/usr/bin/env python3
"""Writes the filter that LibreOffice has for the sheets of workbooks, as it saves it in ODS.

`dump_filters.py <output> <workbook>...` writes `workbook<TAB>table:database-ranges`, the element that the
office saves in ODS after loading each workbook (empty when it saves none).
"""

import importlib.util
import re
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)


def main():
    output, files = sys.argv[1], sys.argv[2:]
    pipe = f"sheetrs_filters_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-filters-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
            with open(output, "w", encoding="utf-8") as out:
                for name in files:
                    document = desktop.loadComponentFromURL(
                        Path(name).resolve().as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
                    )
                    if document is None:
                        out.write(f"{name}\tNOT LOADED\n")
                        continue
                    saved = work / "saved.ods"
                    document.storeToURL(saved.as_uri(), (oracle.property_value("FilterName", "calc8"),))
                    document.close(True)
                    content = zipfile.ZipFile(saved).read("content.xml").decode()
                    found = re.findall(r"<table:database-ranges>.*?</table:database-ranges>", content, flags=re.S)
                    out.write(f"{name}\t{found[0] if found else ''}\n")
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
