#!/usr/bin/env python3
"""Observes how formulas order texts, with the office started for each of several locales.

`observe_order.py <words> <output> <ignore|keep> <tag>...`: the words (one per line) are compared two by two with `<` in a
sheet of the office whose system locale is the tag, without regard to case (`ignore`, what an XLSX loads with) or
telling the case (`keep`, `IgnoreCase` off). The locales that rank the words in the same way are one group, and the
output has `tag,tag,...<TAB>rank<TAB>word` for each word of each group: the rank is the number of words that are below
it, so that words that the comparison does not tell apart have the same rank.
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


def ranks(words, tag, ignore_case):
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
        document.IgnoreCase = ignore_case
        sheet = document.Sheets.getByIndex(0)
        count = len(words)
        for index, word in enumerate(words):
            sheet.getCellByPosition(0, index).setString(word)
        for index in range(count):
            sheet.getCellByPosition(1, index).setFormula(
                f"=SUMPRODUCT(IF($A$1:$A${count}<A{index + 1};1;0))"
            )
        document.calculateAll()
        found = [int(sheet.getCellByPosition(1, index).getValue()) for index in range(count)]
        document.close(True)
        return tuple(found)
    finally:
        oracle.kill_office(office)


def main():
    words_path, output, case, *tags = sys.argv[1:]
    assert case in ("ignore", "keep"), case
    words = [w for w in Path(words_path).read_text(encoding="utf-8").split("\n") if w]
    groups = {}
    for tag in tags:
        groups.setdefault(ranks(words, tag, case == "ignore"), []).append(tag)
    with open(output, "w", encoding="utf-8") as out:
        for found, group in groups.items():
            for rank, word in zip(found, words):
                out.write(f"{','.join(group)}\t{rank}\t{word}\n")


if __name__ == "__main__":
    main()
