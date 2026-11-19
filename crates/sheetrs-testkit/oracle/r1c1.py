#!/usr/bin/env python3
"""Converts references between A1 and R1C1 with the formula parser of LibreOffice.

Reads lines of `base<TAB>text` from stdin, where `base` is a cell such as `D5` and `text` a
formula in A1 (the grammar of XLSX), and writes `base<TAB>text<TAB>r1c1` where `r1c1` is the
formula written in R1C1, and then the formula that R1C1 text reads back as in A1, so that the
line is `base<TAB>a1<TAB>r1c1<TAB>back`. A text that cannot be parsed is written as `-`.
"""

import importlib.util
import re
import sys
import tempfile
import uuid
from pathlib import Path

import uno
from com.sun.star.table import CellAddress

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

XL_A1 = 3  # com.sun.star.sheet.AddressConvention.XL_OOX
XL_R1C1 = 2


def cell(base):
    letters, digits = re.fullmatch(r"([A-Z]+)(\d+)", base).groups()
    column = 0
    for letter in letters:
        column = column * 26 + ord(letter) - 64
    address = CellAddress()
    address.Sheet, address.Column, address.Row = 0, column - 1, int(digits) - 1
    return address


def convert(parser, text, position, source, target):
    try:
        parser.FormulaConvention = source
        tokens = parser.parseFormula(text, position)
        parser.FormulaConvention = target
        return parser.printFormula(tokens, position)
    except Exception:
        return "-"


def main():
    pipe = f"sheetrs_r1c1_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-r1c1-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            document = oracle.new_document(desktop)
            parser = document.createInstance("com.sun.star.sheet.FormulaParser")
            for line in sys.stdin:
                if not line.strip():
                    continue
                base, text = line.rstrip("\n").split("\t", 1)
                position = cell(base)
                r1c1 = convert(parser, text, position, XL_A1, XL_R1C1)
                back = convert(parser, r1c1, position, XL_R1C1, XL_A1) if r1c1 != "-" else "-"
                print(f"{base}\t{text}\t{r1c1}\t{back}")
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
