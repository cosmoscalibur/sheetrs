#!/usr/bin/env python3
"""Observes which language identifiers of a format (`[$-LCID]`) the office reads.

`observe_lcid.py <output>`: with the system locale `en-US`, `TEXT(DATE(2024;3;5);"[$-X]dddd mmmm")` is calculated for
every identifier X from 1 to FFFF. The office reads an identifier that it knows and ignores one that it does not (the
names are those of the system locale). The output has `X<TAB>names` in hexadecimal for each identifier that gave names
other than those of `en-US`.
"""

import importlib.util
import sys
import tempfile
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "observe_locale", Path(__file__).with_name("observe_locale.py")
)
locale_probe = importlib.util.module_from_spec(spec)
spec.loader.exec_module(locale_probe)
oracle = locale_probe.oracle
config = locale_probe.config

DEFAULT = "Tuesday March"


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="lcid_", dir=config.WORK))
    office, pipe = locale_probe.start(work, "en-US")
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        document = desktop.loadComponentFromURL(
            "private:factory/scalc",
            "_blank",
            0,
            (oracle.property_value("Hidden", True),),
        )
        sheet = document.Sheets.getByIndex(0)
        count = 0xFFFF
        for index in range(count):
            sheet.getCellByPosition(0, index).setFormula(
                f'=TEXT(DATE(2024;3;5);"[$-{index + 1:X}]dddd mmmm")'
            )
        document.calculateAll()
        results = sheet.getCellRangeByPosition(0, 0, 0, count - 1).getDataArray()
        with open(output, "w", encoding="utf-8") as out:
            for index, (text,) in enumerate(results):
                if isinstance(text, str) and text != DEFAULT:
                    out.write(f"{index + 1:X}\t{text}\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
