#!/usr/bin/env python3
"""Observes how LibreOffice compares the names of sheets and what it does with a long one.

`observe_sheet_names.py <output>` writes one line per probe:

* `match<TAB>name<TAB>other<TAB>yes|no`: whether the sheet called `name` is found by `other`
  (`Sheets.hasByName`), which shows what the office takes for the same name;
* `rename<TAB>name<TAB>other<TAB>yes|no`: whether the office lets a second sheet take `other` when
  the first is called `name` (`Sheets.insertNewByName` plus the name it ends up with);
* `xlsx_length<TAB>characters<TAB>name_in_the_package`: the sheet name of a document saved as XLSX.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "observe_config", Path(__file__).with_name("observe_config.py")
)
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

PAIRS = [
    ("Straße", "STRASSE"),
    ("Straße", "strasse"),
    ("Straße", "STRAßE"),
    ("İstanbul", "istanbul"),
    ("İstanbul", "i̇stanbul"),
    ("Istanbul", "ıstanbul"),
    ("ǅ", "ǆ"),
    ("ǅ", "Ǆ"),
    ("Σ", "ς"),
    ("Σ", "σ"),
    ("ﬁ", "FI"),
    ("ﬁ", "ﬁ"),
    ("Ä", "ä"),
    ("é", "É"),
    ("é", "é"),
    ("Ω", "Ω"),
    ("ß", "ẞ"),
    ("ß", "SS"),
    ("ß", "ss"),
    ("ŉ", "ʼN"),
    ("ǰ", "J̌"),
    ("ΐ", "Ϊ́"),
    ("ᾳ", "ΑΙ"),
    ("ᾳ", "ᾼ"),
    ("ſ", "S"),
    ("ſ", "s"),
    ("\u212a", "k"),
    ("\u212a", "K"),
    ("\u212b", "å"),
    ("\u212b", "Å"),
    ("ŀ", "Ŀ"),
    ("ǆ", "ǅ"),
    ("ᲀ", "В"),
    ("ᲀ", "в"),
    ("ꭰ", "Ꭰ"),
    ("ꭰ", "ꭰ"),
    ("ϐ", "Β"),
    ("ϐ", "β"),
    ("ẛ", "Ṡ"),
    ("ẛ", "ṡ"),
    ("ΐ", "ΐ"),
]
LENGTHS = [30, 31, 32, 40]


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="names_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        with open(output, "w", encoding="utf-8") as out:
            for name, other in PAIRS:
                document = oracle.new_document(desktop)
                sheets = document.Sheets
                sheets.getByIndex(0).setName(name)
                out.write(
                    f"match\t{name}\t{other}\t{'yes' if sheets.hasByName(other) else 'no'}\n"
                )
                before = sheets.getCount()
                try:
                    sheets.insertNewByName(other, 1)
                except Exception:
                    pass
                took = (
                    sheets.getCount() > before
                    and sheets.hasByName(other)
                    and sheets.getElementNames()[1] == other
                )
                out.write(f"rename\t{name}\t{other}\t{'yes' if took else 'no'}\n")
                document.close(True)
            for length in LENGTHS:
                document = oracle.new_document(desktop)
                document.Sheets.getByIndex(0).setName("a" * length)
                path = work / f"long_{length}.xlsx"
                document.storeToURL(
                    path.as_uri(),
                    (oracle.property_value("FilterName", "Calc MS Excel 2007 XML"),),
                )
                document.close(True)
                with zipfile.ZipFile(path) as package:
                    workbook = package.read("xl/workbook.xml").decode("utf-8")
                start = workbook.index('<sheet name="') + len('<sheet name="')
                stored = workbook[start : workbook.index('"', start)]
                out.write(f"xlsx_length\t{length}\t{len(stored)}\n")
            for first, second in [
                ("a" * 31 + "1", "a" * 31 + "2"),
                ("a" * 30 + "\U0001f600", "b"),
                ("a" * 29 + "\U0001f600", "b"),
                ("a" * 31 + "x", "a" * 31),
            ]:
                document = oracle.new_document(desktop)
                sheets = document.Sheets
                sheets.getByIndex(0).setName(first)
                sheets.insertNewByName(second, 1)
                path = work / "pair.xlsx"
                document.storeToURL(
                    path.as_uri(), (oracle.property_value("FilterName", "Calc MS Excel 2007 XML"),)
                )
                document.close(True)
                with zipfile.ZipFile(path) as package:
                    workbook = package.read("xl/workbook.xml").decode("utf-8")
                stored = [part.split('"', 1)[0] for part in workbook.split('<sheet name="')[1:]]
                out.write(f"xlsx_pair\t{first}|{second}\t{'|'.join(stored)}\t{[len(n) for n in stored]}\n")
    finally:
        oracle.kill_office(office)


main()
