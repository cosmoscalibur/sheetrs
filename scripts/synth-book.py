#!/usr/bin/env python3
"""Writes a synthetic XLSX of a given size, the same on every machine, for the measurements that cannot use the private
books (a virtual machine of Windows): `synth-book.py <rows> <output.xlsx>`.

Three sheets: `Entradas` (ten constants), `Datos` (two constants for each row) and `Calculo` (five formulas for each row that
read the constants, the inputs and the row before, and three totals). The numbers come from a fixed generator, so two runs
write the same bytes.
"""

import random
import sys
import zipfile

rows, output = int(sys.argv[1]), sys.argv[2]
random.seed(11)
HEAD = '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
TAIL = "</sheetData></worksheet>"


def entradas():
    cells = "".join(
        f'<row r="{i}"><c r="A{i}" t="inlineStr"><is><t>Parametro {i}</t></is></c><c r="B{i}"><v>{random.uniform(0.5, 2):.6f}</v></c></row>'
        for i in range(1, 11)
    )
    return HEAD + cells + TAIL


def datos():
    out = [HEAD]
    for i in range(1, rows + 1):
        out.append(f'<row r="{i}"><c r="A{i}"><v>{random.randint(1, 1000)}</v></c><c r="B{i}"><v>{random.uniform(0, 100):.4f}</v></c></row>')
    out.append(TAIL)
    return "".join(out)


def calculo():
    out = [HEAD]
    for i in range(1, rows + 1):
        previous = f"E{i - 1}" if i > 1 else "0"
        out.append(
            f'<row r="{i}">'
            f'<c r="A{i}"><f>Datos!A{i}*Entradas!$B$1</f><v>0</v></c>'
            f'<c r="B{i}"><f>Datos!B{i}*Entradas!$B$2+A{i}</f><v>0</v></c>'
            f'<c r="C{i}"><f>IF(B{i}&gt;Entradas!$B$3*50,B{i}-Entradas!$B$4,B{i}+Entradas!$B$5)</f><v>0</v></c>'
            f'<c r="D{i}"><f>ROUND(SQRT(ABS(C{i}))+LN(A{i}+1),4)</f><v>0</v></c>'
            f'<c r="E{i}"><f>{previous}+D{i}*Entradas!$B$6</f><v>0</v></c></row>'
        )
    n = rows + 1
    out.append(f'<row r="{n}"><c r="A{n}"><f>SUM(A1:A{rows})</f><v>0</v></c><c r="B{n}"><f>AVERAGE(B1:B{rows})</f><v>0</v></c><c r="C{n}"><f>MAX(C1:C{rows})</f><v>0</v></c></row>')
    out.append(TAIL)
    return "".join(out)


names = ["Entradas", "Datos", "Calculo"]
parts = {
    "[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in (1, 2, 3))
    + "</Types>",
    "_rels/.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    "xl/workbook.xml": '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
    + "".join(f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"/>' for i, name in enumerate(names, 1))
    + "</sheets></workbook>",
    "xl/_rels/workbook.xml.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in (1, 2, 3))
    + "</Relationships>",
    "xl/worksheets/sheet1.xml": entradas(),
    "xl/worksheets/sheet2.xml": datos(),
    "xl/worksheets/sheet3.xml": calculo(),
}
with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
    for name, text in parts.items():
        archive.writestr(name, text)
print(f"{output}: {rows} rows, {5 * rows + 3} formulas")
