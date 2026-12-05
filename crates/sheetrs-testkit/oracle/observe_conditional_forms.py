#!/usr/bin/env python3
"""Observes the forms in which LibreOffice writes a conditional format that reads another sheet, and what it reads
from an ODS whose conditional formats are only `style:map`.

`observe_conditional_forms.py <directory>` saves `cf.xlsx` and `cf.ods` there from a document whose `A1:A5` has a
condition greater than `$Other.$A$1`, writes `map_only.ods` (the ODS without `calcext:conditional-formats`) and prints
whether the XLSX sheet has an `extLst`, whether the ODS has `style:map`, and the conditional formats of the cells
`A1:A5` of each ODS once loaded.
"""

import importlib.util
import re
import sys
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

from com.sun.star.sheet.ConditionOperator import BETWEEN, FORMULA, GREATER


def save(desktop, work):
    document = oracle.new_document(desktop)
    sheets = document.Sheets
    sheets.insertNewByName("Other", 1)
    sheet = sheets.getByIndex(0)
    for row in range(5):
        sheet.getCellByPosition(0, row).setValue(row)
    sheets.getByIndex(1).getCellByPosition(0, 0).setValue(2)
    cells = sheet.getCellRangeByName("A1:A5")
    formats = cells.ConditionalFormat
    formats.addNew(
        (
            oracle.property_value("Operator", GREATER),
            oracle.property_value("Formula1", "$Other.$A$1"),
            oracle.property_value("StyleName", "Good"),
        )
    )
    cells.ConditionalFormat = formats
    # Two more formats, each over cells apart: a range between two numbers and a formula.
    for cells_name, condition in (
        ("C1:C2", ((BETWEEN, "1", "3"), "Bad")),
        ("E2:F3", ((FORMULA, "$A2>2", ""), "Good")),
    ):
        (operator, first, second), style = condition
        cells = sheet.getCellRangeByName(cells_name)
        formats = cells.ConditionalFormat
        formats.addNew(
            (
                oracle.property_value("Operator", operator),
                oracle.property_value("Formula1", first),
                oracle.property_value("Formula2", second),
                oracle.property_value("StyleName", style),
            )
        )
        cells.ConditionalFormat = formats
    for kind, name in (("xlsx", "Calc MS Excel 2007 XML"), ("ods", "calc8")):
        document.storeToURL(
            (work / f"cf.{kind}").as_uri(), (oracle.property_value("FilterName", name),)
        )
    document.close(True)


def strip(work):
    with (
        zipfile.ZipFile(work / "cf.ods") as source,
        zipfile.ZipFile(work / "map_only.ods", "w") as out,
    ):
        for item in source.infolist():
            data = source.read(item.filename)
            if item.filename == "content.xml":
                text = re.sub(
                    r"<calcext:conditional-formats>.*?</calcext:conditional-formats>",
                    "",
                    data.decode(),
                    flags=re.S,
                )
                data = text.encode()
            out.writestr(item, data)


def main():
    work = Path(sys.argv[1])
    work.mkdir(parents=True, exist_ok=True)
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        save(desktop, work)
        strip(work)
        with zipfile.ZipFile(work / "cf.xlsx") as package:
            sheet = package.read("xl/worksheets/sheet1.xml").decode()
        print(f"xlsx\textLst\t{'<extLst' in sheet}")
        with zipfile.ZipFile(work / "cf.ods") as package:
            content = package.read("content.xml").decode()
        print(f"ods\tstyle:map\t{'<style:map' in content}")
        for found in re.findall(r"<style:map [^>]*>", content):
            print(f"ods\tmap\t{found}")
        for found in re.findall(r"<calcext:condition [^>]*>", content):
            print(f"ods\tcalcext\t{found}")
        for found in re.findall(r"<table:table-cell [^>]*style-name=\"ce[^>]*>", content):
            print(f"ods\tcell\t{found}")
        for name in ("cf.ods", "map_only.ods"):
            document = desktop.loadComponentFromURL(
                (work / name).as_uri(),
                "_blank",
                0,
                (oracle.property_value("Hidden", True),),
            )
            sheet = document.Sheets.getByIndex(0)
            counts = [
                sheet.getCellByPosition(0, row).ConditionalFormat.getCount()
                for row in range(5)
            ]
            formats = sheet.ConditionalFormats.getConditionalFormats()
            print(f"{name}\tformats\t{len(formats)}\tconditions of A1:A5\t{counts}")
            for format in formats:
                ranges = format.Range.getRangeAddressesAsString()
                entries = [
                    (
                        format.getByIndex(index).Operator,
                        format.getByIndex(index).Formula1,
                        format.getByIndex(index).Formula2,
                        format.getByIndex(index).StyleName,
                    )
                    for index in range(format.getCount())
                ]
                print(f"{name}\tformat\t{ranges}\t{entries}")
            document.close(True)
    finally:
        oracle.kill_office(office)


main()
