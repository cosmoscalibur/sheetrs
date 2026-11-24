#!/usr/bin/env python3
"""Observes how formulas calculate under settings of the document, in LibreOffice.

`observe_config.py <data> <inputs> <variants> <output>`: `data` has one cell per line
(`A1<TAB>s:text`, `A1<TAB>n:1` or `A1<TAB>e:#N/A`), `inputs` one formula per line in the grammar of XLSX, and `variants`
one line per variant, `name<TAB>Property=value;Property=value` with the properties of the document
(`IgnoreCase`, `MatchWholeCell`, `Wildcards`, `RegularExpressions`, `CalcAsShown`,
`IsIterationEnabled`, `IterationCount`, `IterationEpsilon`) and the keys `locale=<tag>` of the office. The
output has `variant<TAB>row<TAB>observation` with `n:`, `s:` or `e:code:text`.
"""

import importlib.util
import os
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

import uno
from com.sun.star.sheet.FormulaResult import STRING

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
FORMULA_COLUMN = "H"
# The directory the container shares with the machine (HOME is not it).
WORK = Path(os.environ.get("SHEETRS_WORK", "/home/cosmoscalibur/.cache/sheetrs-work"))


def read_lines(path):
    return [line.rstrip("\n") for line in Path(path).read_text(encoding="utf-8").split("\n") if line.strip()]


def package(path, data, formulas, calc=""):
    rows = {}
    for line in data:
        address, content = line.split("\t", 1)
        letters = address.rstrip("0123456789")
        rows.setdefault(int(address[len(letters):]), []).append((letters, content))
    for index, formula in enumerate(formulas):
        rows.setdefault(index + 1, []).append((FORMULA_COLUMN, "f:" + formula))
    body = ""
    for number in sorted(rows):
        cells = ""
        for letters, content in sorted(rows[number], key=lambda cell: (len(cell[0]), cell[0])):
            kind, text = content.split(":", 1)
            ref = f"{letters}{number}"
            if kind == "f":
                cells += f'<c r="{ref}"><f>{escape(text)}</f></c>'
            elif kind == "e":
                cells += f'<c r="{ref}" t="e"><v>{escape(text)}</v></c>'
            elif kind == "s":
                cells += f'<c r="{ref}" t="inlineStr"><is><t>{escape(text)}</t></is></c>'
            else:
                cells += f'<c r="{ref}"><v>{text}</v></c>'
        body += f'<row r="{number}">{cells}</row>'
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr("_rels/.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>{calc}</workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{MAIN}"><sheetData>{body}</sheetData></worksheet>')


def observation(cell):
    error = cell.getError()
    if error:
        return f"e:{error}:{cell.getString()}"
    if cell.FormulaResultType2 == STRING:
        return "s:" + cell.getString().replace("\n", "\\n")
    return "n:" + repr(cell.getValue())


def parse_variant(text):
    values = {}
    for item in filter(None, text.split(";")):
        key, value = item.split("=", 1)
        values[key] = value
    return values


def convert(name, text):
    if name in ("IterationCount",):
        return int(text)
    if name in ("IterationEpsilon",):
        return float(text)
    return text == "true"


def main():
    data, inputs, variants, output = sys.argv[1:5]
    data, formulas = read_lines(data), read_lines(inputs)
    work = Path(tempfile.mkdtemp(prefix="config_", dir=WORK))
    book = work / "book.xlsx"
    package(book, data, formulas)
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for line in read_lines(variants):
                name, spec_text = line.split("\t", 1)
                document = desktop.loadComponentFromURL(
                    book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
                )
                for key, value in parse_variant(spec_text).items():
                    document.setPropertyValue(key, convert(key, value))
                document.calculateAll()
                sheet = document.Sheets.getByIndex(0)
                for row in range(len(formulas)):
                    cell = sheet.getCellRangeByName(f"{FORMULA_COLUMN}{row + 1}")
                    out.write(f"{name}\t{row}\t{observation(cell)}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
