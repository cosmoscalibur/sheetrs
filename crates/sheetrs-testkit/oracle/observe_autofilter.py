#!/usr/bin/env python3
"""Observes what LibreOffice makes of the `<autoFilter>` of an XLSX worksheet.

`observe_autofilter.py <output>` writes `variant<TAB>autoFilter<TAB>ods<TAB>xlsx<TAB>hidden rows`: the
element that the worksheet has, the `table:database-ranges` that the office saves in ODS for it, the
`<autoFilter>` that it saves in XLSX, and the rows it hides (from one), for each variant of the
conditions of the filter.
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

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

COLUMNS = {
    "equal_one": '<filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn>',
    "equal_two": '<filterColumn colId="0"><filters><filter val="a"/><filter val="b"/></filters></filterColumn>',
    "greater": '<filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="20"/></customFilters></filterColumn>',
    "between_and": '<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="10"/><customFilter operator="lessThan" val="40"/></customFilters></filterColumn>',
    "outside_or": '<filterColumn colId="1"><customFilters><customFilter operator="lessThan" val="20"/><customFilter operator="greaterThan" val="40"/></customFilters></filterColumn>',
    "top_values": '<filterColumn colId="1"><top10 top="1" val="2"/></filterColumn>',
    "top_percent": '<filterColumn colId="1"><top10 top="1" percent="1" val="50"/></filterColumn>',
    "bottom_values": '<filterColumn colId="1"><top10 top="0" val="2"/></filterColumn>',
    "dynamic": '<filterColumn colId="1"><dynamicFilter type="aboveAverage"/></filterColumn>',
    "blank": '<filterColumn colId="0"><filters blank="1"/></filterColumn>',
    "two_columns": '<filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="10"/></customFilters></filterColumn>',
    "begins_with": '<filterColumn colId="0"><customFilters><customFilter operator="equal" val="a*"/></customFilters></filterColumn>',
    "numbers": '<filterColumn colId="1"><filters><filter val="20"/><filter val="30"/></filters></filterColumn>',
    "not_equal": '<filterColumn colId="0"><customFilters><customFilter operator="notEqual" val="a"/></customFilters></filterColumn>',
    "hidden_button": '<filterColumn colId="0" hiddenButton="1"><filters><filter val="a"/></filters></filterColumn>',
    "hidden_alone": '<filterColumn colId="0" hiddenButton="1"/>',
    "hidden_second": '<filterColumn colId="1" hiddenButton="1"/>',
    "show_button_off": '<filterColumn colId="0" showButton="0"/>',
    "hidden_beside_condition": '<filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn><filterColumn colId="1" hiddenButton="1"/>',
    "greater_equal": '<filterColumn colId="1"><customFilters><customFilter operator="greaterThanOrEqual" val="20"/></customFilters></filterColumn>',
    "ends_with": '<filterColumn colId="0"><customFilters><customFilter operator="equal" val="*a"/></customFilters></filterColumn>',
    "contains": '<filterColumn colId="0"><customFilters><customFilter operator="equal" val="*a*"/></customFilters></filterColumn>',
    "not_contains": '<filterColumn colId="0"><customFilters><customFilter operator="notEqual" val="*a*"/></customFilters></filterColumn>',
    "no_conditions": "",
}


def package(path, element):
    rows = "".join(
        f'<row r="{r}"><c r="A{r}" t="inlineStr"><is><t>{"habca"[r - 1]}</t></is></c><c r="B{r}"><v>{r * 10}</v></c></row>'
        for r in range(1, 6)
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
        )
        z.writestr("_rels/.rels", f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData>{element}</worksheet>')


def save(document, work, name, filter_name):
    path = work / name
    document.storeToURL(path.as_uri(), (oracle.property_value("FilterName", filter_name),))
    return zipfile.ZipFile(path)


def main():
    output = sys.argv[1]
    pipe = f"sheetrs_filter_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-filter-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
            with open(output, "w", encoding="utf-8") as out:
                for name, columns in COLUMNS.items():
                    element = f'<autoFilter ref="A1:B5">{columns}</autoFilter>'
                    source = work / f"{name}.xlsx"
                    package(source, element)
                    document = desktop.loadComponentFromURL(source.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                    ods = save(document, work, f"{name}.ods", "calc8").read("content.xml").decode()
                    xlsx = save(document, work, f"{name}_out.xlsx", "Calc MS Excel 2007 XML").read("xl/worksheets/sheet1.xml").decode()
                    sheet = document.Sheets.getByIndex(0)
                    hidden = [r + 1 for r in range(5) if sheet.Rows.getByIndex(r).IsFiltered]
                    document.close(True)
                    ranges = re.findall(r"<table:database-ranges>.*?</table:database-ranges>", ods, flags=re.S)
                    filters = re.findall(r"<autoFilter.*?</autoFilter>", xlsx, flags=re.S)
                    out.write("\t".join([name, element, ranges[0] if ranges else "", filters[0] if filters else "", ",".join(map(str, hidden))]) + "\n")
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
