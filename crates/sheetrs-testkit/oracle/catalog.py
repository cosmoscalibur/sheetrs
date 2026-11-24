#!/usr/bin/env python3
"""Lists the functions of LibreOffice with the names they are saved under.

Writes one line per function to stdout: its name in LibreOffice, its category, its number of
arguments, its name in XLSX and its name in ODS (without the `of:=` prefix), separated by tabs.
The names in XLSX and ODS are those LibreOffice saves a formula that calls the function with:
a function it does not save under a name of its own is saved in lower case.
"""

import html
import importlib.util
import re
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)


def saved_names(document, work, extension, filter_name):
    path = work / f"saved.{extension}"
    document.storeToURL(path.as_uri(), (oracle.property_value("FilterName", filter_name),))
    archive = zipfile.ZipFile(path)
    if extension == "xlsx":
        text = archive.read("xl/worksheets/sheet1.xml").decode()
        found = {}
        for cell in re.finditer(r'<c r="A(\d+)"[^>]*>(.*?)</c>', text):
            formula = re.search(r"<f[^>]*>(.*?)</f>", cell.group(2))
            found[int(cell.group(1))] = html.unescape(formula.group(1)) if formula else None
        return found
    text = archive.read("content.xml").decode()
    formulas = [html.unescape(f) for f in re.findall(r'table:formula="([^"]*)"', text)]
    return {index + 1: formula[len("of:="):] for index, formula in enumerate(formulas)}


def main():
    pipe = f"sheetrs_catalog_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-catalog-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            descriptions = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.sheet.FunctionDescriptions", context
            )
            functions = []
            for index in range(descriptions.getCount()):
                properties = {p.Name: p.Value for p in descriptions.getByIndex(index)}
                functions.append(
                    (
                        properties["Name"],
                        properties.get("Category"),
                        len(properties.get("Arguments") or ()),
                    )
                )
            functions.sort()
            document = oracle.new_document(desktop)
            sheet = document.Sheets.getByIndex(0)
            for row, (name, _, _) in enumerate(functions):
                sheet.getCellByPosition(0, row).setFormula(f"={name}(1)")
            xlsx = saved_names(document, work, "xlsx", "Calc MS Excel 2007 XML")
            ods = saved_names(document, work, "ods", "calc8")
            for row, (name, category, arguments) in enumerate(functions, start=1):
                def head(formula):
                    return formula.split("(")[0] if formula else "-"
                print(f"{name}\t{category}\t{arguments}\t{head(xlsx.get(row))}\t{head(ods.get(row))}")
            # The function of the data tables is not in the descriptions that the office lists: XLSX writes it
            # as `TABLE` (`datatable_observations.tsv`).
            print("MULTIPLE.OPERATIONS\t9\t5\tTABLE\tMULTIPLE.OPERATIONS")
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
