#!/usr/bin/env python3
"""Observes the same formulas in the office started with each of several system locales.

`observe_locales.py <inputs> <output> <tag>...`: one formula per line in `inputs`, and for each tag the office starts
with that system locale (`observe_locale.py`) and calculates them. The locales that give the same observations are one
group: the output has `tag,tag,...<TAB>row<TAB>observation` for each row of each group.
"""

import importlib.util
import sys
import tempfile
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_locale", Path(__file__).with_name("observe_locale.py"))
locale_probe = importlib.util.module_from_spec(spec)
spec.loader.exec_module(locale_probe)
oracle = locale_probe.oracle
config = locale_probe.config


def main():
    inputs, output, *tags = sys.argv[1:]
    formulas = config.read_lines(inputs)
    observed = {}
    for tag in tags:
        work = Path(tempfile.mkdtemp(prefix="locales_", dir=config.WORK))
        book = work / "book.xlsx"
        config.package(book, [], formulas)
        office, pipe = locale_probe.start(work, tag)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
            document = desktop.loadComponentFromURL(
                book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
            )
            document.calculateAll()
            sheet = document.Sheets.getByIndex(0)
            observed[tag] = [
                config.observation(sheet.getCellRangeByName(f"{config.FORMULA_COLUMN}{row + 1}"))
                for row in range(len(formulas))
            ]
            document.close(True)
        finally:
            oracle.kill_office(office)
    groups = {}
    for tag, rows in observed.items():
        groups.setdefault(tuple(rows), []).append(tag)
    with open(output, "w", encoding="utf-8") as out:
        for rows, group in groups.items():
            for row, observation in enumerate(rows):
                out.write(f"{','.join(group)}\t{row}\t{observation}\n")


if __name__ == "__main__":
    main()
