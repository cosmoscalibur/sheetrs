#!/usr/bin/env python3
"""Observes how LibreOffice reads the text of the cells of an XLSX worksheet.

`observe_xlsx_lexical.py <inputs.json> <output.jsonl>`: `inputs` (`crates/sheetrs-testkit/data/xlsx_lexical_inputs.json`)
has lists of the content of the `v` element (as XML, with its character references) of a cell
that is a number (`number`, `number_more`), a boolean (`boolean`, `boolean_more`), an index of
the shared strings `a` (`index`) or `a` and `b` (`index_more`) and an error (`error`), and of the
formulas (`function`) of cells that cache the number 999, and the `ref` attribute of the first of two
cells of a shared formula (`shared_ref`) and of an array formula (`array_ref`). The output has a line for
each content: the `kind`, the `xml` and the `text` that the element holds once the references are
resolved, the `strings` of the table, the `range` of the sheet that was read and its `cells`.
"""

import html
import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path

WORK = Path(os.environ.get("SHEETRS_WORK", "/home/cosmoscalibur/.cache/sheetrs-work")) / "xlsx_lexical"
ORACLE = Path(__file__).with_name("oracle.py")
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SHEET = "worksheet"
KINDS = {
    "number": ("", None),
    "number_more": ("", None),
    "boolean": (' t="b"', None),
    "boolean_more": (' t="b"', None),
    "index": (' t="s"', ["a"]),
    "index_more": (' t="s"', ["a", "b"]),
    "error": (' t="e"', None),
}


def package(path, cell, strings):
    sheet = f'<worksheet xmlns="{MAIN}"><sheetData><row r="1">{cell}</row></sheetData></worksheet>'
    relationships = f'<Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/>'
    overrides = (
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    )
    if strings:
        relationships += f'<Relationship Id="rId2" Type="{RELS}/sharedStrings" Target="sharedStrings.xml"/>'
        overrides += '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            f'<Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>',
        )
        z.writestr(
            "_rels/.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>',
        )
        z.writestr("xl/worksheets/sheet1.xml", sheet)
        if strings:
            items = "".join(f"<si><t>{text}</t></si>" for text in strings)
            z.writestr("xl/sharedStrings.xml", f'<sst xmlns="{MAIN}">{items}</sst>')


def main():
    inputs = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    WORK.mkdir(parents=True, exist_ok=True)
    cases, lines = [], []
    for kind, values in inputs.items():
        for value in values:
            read_range = "A1"
            if kind == "function":
                cell, strings = f'<c r="A1"><f>{value}</f><v>999</v></c>', None
            elif kind == "shared_ref":
                cell = (
                    f'<c r="A1"><f t="shared" ref="{value}" si="0">1+1</f><v>2</v></c></row>'
                    '<row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c>'
                )
                strings, read_range = None, "A1:A3"
            elif kind == "array_ref":
                cell = f'<c r="A1"><f t="array" ref="{value}">1+1</f><v>2</v></c>'
                strings, read_range = None, "A1:B3"
            else:
                attributes, strings = KINDS[kind]
                cell = f'<c r="A1"{attributes}><v>{value}</v></c>'
            path = WORK / f"case_{len(cases)}.xlsx"
            package(path, cell, strings)
            cases.append(
                {
                    "name": f"{kind}[{value}]",
                    "sheets": [{"name": "Dummy", "cells": {}}],
                    "ops": [{"op": "open", "path": str(path)}],
                    "reads": [{"sheet": "S1", "range": read_range}],
                }
            )
            lines.append(
                {
                    "kind": kind,
                    "xml": value,
                    "text": html.unescape(value),
                    "strings": strings or [],
                    "range": read_range,
                }
            )
    run = subprocess.run(
        [sys.executable, str(ORACLE)],
        input=json.dumps({"cases": cases}).encode("utf-8"),
        stdout=subprocess.PIPE,
        check=True,
    )
    results = json.loads(run.stdout)["results"]
    with open(sys.argv[2], "w", encoding="utf-8") as out:
        for line, result in zip(lines, results):
            if "error" in result:
                line["failed"] = True
            else:
                line["cells"] = result["reads"][0]["cells"]
            out.write(json.dumps(line, ensure_ascii=True, separators=(",", ":")) + "\n")


main()
