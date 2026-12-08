#!/usr/bin/env python3
"""Observes how LibreOffice reads delimited text with the import filter.

`observe_csv_read.py <inputs.json> <output.jsonl>`: `inputs` (`crates/sheetrs-testkit/data/csv_read_inputs.json`)
has the `sets` of fields and files and the `groups` that read them, each with the options of the filter
that differ from the default one (comma, double quote, UTF-8, English (United States), every option off).
A part `[set, "field"]` of a group is a file of one field (the set names the fields), and `[set, "text"]` a
file whose text is the item `[name, text]` of the set. A group with `translate` `[separator, delimiter]`
writes its files with that separator and delimiter in place of the comma and the double quote; a group
with `files` names them `[name, text, range]`, and one with `byte_files` `[name, hex bytes, range]` reads
files that are not text of UTF-8. The output has a line for each file: the `group`, the `name`, the `bytes`
in hexadecimal, the `range`, the `filter` that was used, the `year` of the import when the group reads dates
without one, and the observed `cells` of the range, or `failed` when the office did not load the file.
"""

import datetime
import json
import os
import subprocess
import sys
from pathlib import Path

WORK = (
    Path(os.environ.get("SHEETRS_WORK", "/home/cosmoscalibur/.cache/sheetrs-work"))
    / "csv_read"
)
ORACLE = Path(__file__).with_name("oracle.py")
DEFAULT = {
    "separator": 44,
    "delimiter": 34,
    "charset": 76,
    "language": 1033,
    "quoted_fields": "detected",
    "special_numbers": "text",
    "formula_fields": "text",
    "spaces": "kept",
}


def translated(text, separator, delimiter):
    """The text of a file with the comma and the double quote written as `separator` and `delimiter`."""
    written = text.replace(",", "\x01").replace('"', delimiter or '"')
    written = written.replace(separator, "\x02").replace("\x01", separator)
    return written.replace("\x02", ",")


def files_of(group, sets):
    if "files" in group:
        return [tuple(entry) for entry in group["files"]]
    if "byte_files" in group:
        return [(name, bytes.fromhex(content), cells) for name, content, cells in group["byte_files"]]
    files = []
    for set_name, kind in group["parts"]:
        for item in sets[set_name]:
            if kind == "field":
                files.append((f"field[{item}]", f"{item}\n", "A1:A1"))
            else:
                name, text = item
                if "translate" in group:
                    text = translated(text, *group["translate"])
                files.append((name, text, "A1:F5"))
    return files


def main():
    inputs = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    WORK.mkdir(parents=True, exist_ok=True)
    cases, lines = [], []
    for group in inputs["groups"]:
        filter_options = {**DEFAULT, **group.get("filter", {})}
        year = datetime.date.today().year if group.get("year") else None
        for index, (name, text, cells) in enumerate(files_of(group, inputs["sets"])):
            stem = f"{group['name']}_{index}"
            path = WORK / f"{stem}.csv"
            path.write_bytes(text if isinstance(text, bytes) else text.encode("utf-8"))
            cases.append(
                {
                    "name": f"{group['name']} {name}",
                    "sheets": [{"name": "Dummy", "cells": {}}],
                    "ops": [
                        {"op": "open", "path": str(path), "filter": filter_options}
                    ],
                    "reads": [{"sheet": stem, "range": cells}],
                }
            )
            lines.append(
                {
                    "group": group["name"],
                    "name": name,
                    "bytes": (text if isinstance(text, bytes) else text.encode("utf-8")).hex(),
                    "range": cells,
                    "filter": filter_options,
                    "year": year,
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
