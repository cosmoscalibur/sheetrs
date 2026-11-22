#!/usr/bin/env python3
"""Describes the results that an XLSX file holds, without opening it in an office.

`dump_cache.py <workbook> <output.tsv>` writes the format of `dump_result.py` from the XML of the
package: the result cached in each cell (`<v>` and the type `t`), whether the cell has a formula,
and the hidden rows of each sheet. It is the value that a reader of the file gets, while
`dump_result.py` is the value that `LibreOffice` shows after it has calculated again what it does
not trust when it loads the file (shared formulas and the files that name Excel as their program, for
one), so two files that hold the same results can differ there. Booleans are numbers, as the
office reports them. The output holds the contents of the cells: keep it out of the repository.
"""

import re
import sys
import zipfile
from xml.etree import ElementTree

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RELATIONSHIPS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PACKAGE = "{http://schemas.openxmlformats.org/package/2006/relationships}"
ADDRESS = re.compile(r"([A-Z]+)([0-9]+)")


def escaped(text):
    return (
        text.replace("\\", "\\\\")
        .replace("\t", "\\t")
        .replace("\n", "\\n")
        .replace("\r", "\\r")
    )


def column_index(letters):
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number - 1


def runs(rows):
    found = []
    for row in rows:
        if found and found[-1][0] + found[-1][1] == row:
            found[-1][1] += 1
        else:
            found.append([row, 1])
    return found


def text_of(element):
    return "".join(piece.text or "" for piece in element.iter(MAIN + "t"))


def shared_strings(package):
    if "xl/sharedStrings.xml" not in package.namelist():
        return []
    strings = []
    with package.open("xl/sharedStrings.xml") as part:
        for _, element in ElementTree.iterparse(part):
            if element.tag == MAIN + "si":
                strings.append(text_of(element))
                element.clear()
    return strings


def sheet_parts(package):
    targets = {}
    with package.open("xl/_rels/workbook.xml.rels") as part:
        for relation in (
            ElementTree.parse(part).getroot().iter(PACKAGE + "Relationship")
        ):
            target = relation.get("Target").lstrip("/")
            targets[relation.get("Id")] = (
                target if target.startswith("xl/") else "xl/" + target
            )
    with package.open("xl/workbook.xml") as part:
        sheets = ElementTree.parse(part).getroot().iter(MAIN + "sheet")
        return [targets[sheet.get(RELATIONSHIPS + "id")] for sheet in sheets]


def dump_sheet(package, part, index, strings, out):
    lines, formulas, hidden = [], 0, []
    with package.open(part) as source:
        for _, element in ElementTree.iterparse(source):
            if element.tag == MAIN + "row":
                if element.get("hidden") in ("1", "true"):
                    hidden.append(int(element.get("r")) - 1)
                for cell in element.iter(MAIN + "c"):
                    match = ADDRESS.fullmatch(cell.get("r"))
                    row, column = int(match.group(2)) - 1, column_index(match.group(1))
                    formula = cell.find(MAIN + "f") is not None
                    value = cell.find(MAIN + "v")
                    kind = cell.get("t", "n")
                    if kind == "inlineStr":
                        shown, label = text_of(cell.find(MAIN + "is")), "s"
                    elif value is None or value.text is None:
                        if not formula:
                            continue
                        shown, label = "", "s"
                    elif kind == "s":
                        shown, label = strings[int(value.text)], "s"
                    elif kind in ("str", "d"):
                        shown, label = value.text, "s"
                    elif kind == "e":
                        shown, label = value.text, "e"
                    elif kind == "b":
                        shown, label = repr(float(value.text)), "n"
                    else:
                        shown, label = repr(float(value.text)), "n"
                    formulas += formula
                    lines.append(
                        f"C\t{index}\t{row}\t{column}\t{label}\t{'f' if formula else '-'}\t{escaped(shown)}\n"
                    )
                element.clear()
    out.write(f"S\t{index}\t{formulas}\t{len(lines)}\t{runs(hidden)}\n")
    out.writelines(lines)


def main():
    with (
        zipfile.ZipFile(sys.argv[1]) as package,
        open(sys.argv[2], "w", encoding="utf-8") as out,
    ):
        strings = shared_strings(package)
        for index, part in enumerate(sheet_parts(package)):
            dump_sheet(package, part, index, strings, out)


main()
