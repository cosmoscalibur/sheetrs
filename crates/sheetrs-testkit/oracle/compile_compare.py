#!/usr/bin/env python3
"""The outputs of a compiled workbook against the cells that the office calculated.

`compile_compare.py <uno.tsv> <outputs.json> <manifest.json> <prefix>` keeps the formula cells of the
dump of `compile_uno.py`, writes the outputs of the compiled workbook in the same format, and runs
`compare_results.py` on the two, which prints counts and never a cell. The files `<prefix>.uno.tsv`
and `<prefix>.ours.tsv` hold the contents of the workbook: the caller removes them.
"""

import json
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).parent


def escaped(text):
    return (
        text.replace("\\", "\\\\")
        .replace("\t", "\\t")
        .replace("\n", "\\n")
        .replace("\r", "\\r")
    )


def split_reference(text):
    if text.startswith("'"):
        name, index = [], 1
        while index < len(text):
            if text[index] == "'":
                if text[index + 1 : index + 2] == "'":
                    name.append("'")
                    index += 2
                    continue
                break
            name.append(text[index])
            index += 1
        return "".join(name), text[index + 2 :]
    name, _, address = text.partition("!")
    return name, address


def parse_cell(address):
    letters = "".join(c for c in address if c.isalpha())
    digits = "".join(c for c in address if c.isdigit())
    column = 0
    for letter in letters.upper():
        column = column * 26 + ord(letter) - 64
    return int(digits) - 1, column - 1


def cells_of(reference, value):
    """The (row, column, value) of an output: one cell or the rows of a range."""
    _, address = split_reference(reference)
    first = parse_cell(address.split(":")[0])
    if ":" not in address:
        yield first[0], first[1], value
        return
    for r, row in enumerate(value):
        for c, item in enumerate(row):
            yield first[0] + r, first[1] + c, item


def line_of(index, row, column, value):
    if isinstance(value, dict):
        kind, shown = "e", value["error"]
    elif isinstance(value, bool):
        kind, shown = "n", repr(float(value))
    elif isinstance(value, (int, float)):
        kind, shown = "n", repr(float(value))
    elif value is None:
        kind, shown = "s", ""
    else:
        kind, shown = "s", value
    return f"C\t{index}\t{row}\t{column}\t{kind}\tf\t{escaped(shown)}\n"


def main():
    uno_path, outputs_path, manifest_path, prefix = sys.argv[1:5]
    sheets = json.loads(Path(manifest_path).read_text())["sheets"]
    index_of = {}
    for index, name in enumerate(sheets):
        index_of.setdefault(name, index)
    ours = {}
    outputs = json.loads(Path(outputs_path).read_text())["outputs"]
    for reference, value in outputs.items():
        sheet_name, _ = split_reference(reference)
        for row, column, item in cells_of(reference, value):
            ours[(index_of[sheet_name], row, column)] = line_of(index_of[sheet_name], row, column, item)
    reference_lines = {}
    with open(uno_path, encoding="utf-8") as lines:
        for line in lines:
            parts = line.split("\t", 6)
            if parts[0] == "C" and parts[5] != "-":
                reference_lines[(int(parts[1]), int(parts[2]), int(parts[3]))] = line

    def write(path, cells):
        per_sheet = {}
        for sheet, row, column in cells:
            per_sheet[sheet] = per_sheet.get(sheet, 0) + 1
        with open(path, "w", encoding="utf-8") as out:
            for sheet in range(len(sheets)):
                count = per_sheet.get(sheet, 0)
                out.write(f"S\t{sheet}\t{count}\t{count}\t[]\n")
                out.writelines(cells[key] for key in sorted(cells) if key[0] == sheet)

    write(f"{prefix}.uno.tsv", reference_lines)
    write(f"{prefix}.ours.tsv", ours)
    sys.stdout.flush()
    subprocess.run(
        [
            sys.executable,
            str(HERE / "compare_results.py"),
            f"{prefix}.uno.tsv",
            f"{prefix}.ours.tsv",
            f"{prefix}.uno.tsv",
        ],
        check=True,
    )


main()
