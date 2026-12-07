#!/usr/bin/env python3
"""Observes how formulas order texts, with the office started for a locale.

`observe_order.py <tag> <words> <output>`: the words (one per line) are compared two by two with `<` in a sheet of
the office whose system locale is `tag`, and the output has `rank<TAB>word` for each word: the number of words that
are below it, so that words that the comparison does not tell apart have the same rank.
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


def main():
    tag, words_path, output = sys.argv[1:4]
    words = [w for w in Path(words_path).read_text(encoding="utf-8").split("\n") if w]
    work = Path(tempfile.mkdtemp(prefix="order_", dir=config.WORK))
    office, pipe = locale_probe.start(work, tag)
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
        # An XLSX loads with the comparison of texts that does not tell the case.
        document.IgnoreCase = True
        sheet = document.Sheets.getByIndex(0)
        count = len(words)
        for index, word in enumerate(words):
            sheet.getCellByPosition(0, index).setString(word)
        for index in range(count):
            sheet.getCellByPosition(1, index).setFormula(
                f"=SUMPRODUCT(IF($A$1:$A${count}<A{index + 1};1;0))"
            )
        document.calculateAll()
        with open(output, "w", encoding="utf-8") as out:
            for index, word in enumerate(words):
                rank = int(sheet.getCellByPosition(1, index).getValue())
                out.write(f"{rank}\t{word}\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
