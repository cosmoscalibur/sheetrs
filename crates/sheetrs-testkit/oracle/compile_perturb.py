#!/usr/bin/env python3
"""Picks numeric inputs and moves them by one percent, the same way for the same seed.

`compile_perturb.py <template.json> <seed> <count> <output.json>` reads the input data that
`sheetrs run <book> --manifest <manifest of compile_template_manifest.py>` prints, picks `count` numeric cells that are not zero with `random.Random(seed)` (all of them when `count` is 0)
and writes the input data that gives each one 1 % more, or 1 % less for every second one. It prints the
number of numeric inputs it chose among, and no content.
"""

import json
import random
import sys
from pathlib import Path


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


def letters(column):
    name = ""
    column += 1
    while column:
        column, rest = divmod(column - 1, 26)
        name = chr(65 + rest) + name
    return name


def parse_cell(address):
    text = "".join(c for c in address if c.isalpha())
    digits = "".join(c for c in address if c.isdigit())
    column = 0
    for letter in text.upper():
        column = column * 26 + ord(letter) - 64
    return int(digits) - 1, column - 1


def quoted(name):
    if name.replace("_", "a").isalnum() and not name[0].isdigit():
        return name
    return "'" + name.replace("'", "''") + "'"


def main():
    template = json.loads(Path(sys.argv[1]).read_text())["outputs"]
    seed, count = int(sys.argv[2]), int(sys.argv[3])
    numeric = []
    for reference, value in template.items():
        sheet_name, address = split_reference(reference)
        first = parse_cell(address.split(":")[0])
        rows = value if ":" in address else [[value]]
        for r, row in enumerate(rows):
            for c, item in enumerate(row):
                if isinstance(item, (int, float)) and not isinstance(item, bool) and item != 0:
                    numeric.append((sheet_name, first[0] + r, first[1] + c, item))
    chosen = numeric if count == 0 else random.Random(seed).sample(numeric, count)
    result = {}
    for index, (sheet_name, row, column, item) in enumerate(chosen):
        factor = 1.01 if index % 2 == 0 else 0.99
        result[f"{quoted(sheet_name)}!{letters(column)}{row + 1}"] = item * factor
    Path(sys.argv[4]).write_text(json.dumps(result))
    print(f"numeric_inputs\t{len(numeric)}\tperturbed\t{len(result)}")


main()
