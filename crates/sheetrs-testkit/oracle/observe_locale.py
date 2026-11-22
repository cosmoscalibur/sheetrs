#!/usr/bin/env python3
"""Observes how formulas calculate in LibreOffice configured for a locale.

`observe_locale.py <tag> <data> <inputs> <output>`: the office starts with a profile of its own whose
system locale is `tag` (the setting of LibreOffice that the formats of a new document and the reading of
texts follow), and the same workbook as `observe_config.py` is calculated in it. The output has
`row<TAB>observation`.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>{tag}</value></prop></item>
</oor:items>
"""


def start(work, tag):
    user = work / "profile" / "user"
    user.mkdir(parents=True)
    (user / "registrymodifications.xcu").write_text(PROFILE.format(tag=tag), encoding="utf-8")
    pipe = "p" + uuid.uuid4().hex[:8]
    return oracle.start_office(work, pipe), pipe


def main():
    tag, data, inputs, output = sys.argv[1:5]
    data, formulas = config.read_lines(data), config.read_lines(inputs)
    work = Path(tempfile.mkdtemp(prefix="locale_", dir=config.WORK))
    book = work / "book.xlsx"
    config.package(book, data, formulas)
    office, pipe = start(work, tag)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = desktop.loadComponentFromURL(
            book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
        )
        document.calculateAll()
        sheet = document.Sheets.getByIndex(0)
        with open(output, "w", encoding="utf-8") as out:
            for row in range(len(formulas)):
                cell = sheet.getCellRangeByName(f"{config.FORMULA_COLUMN}{row + 1}")
                out.write(f"{row}\t{config.observation(cell)}\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
