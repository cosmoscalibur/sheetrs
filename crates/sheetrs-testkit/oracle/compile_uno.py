#!/usr/bin/env python3
"""A workbook in the office with some inputs put in and everything calculated again.

`compile_uno.py <book> <inputs.json> <output.tsv> [--hard]` opens a copy of the workbook in a headless
LibreOffice, puts in the cells that `inputs.json` names (an object from `Sheet!A1` or
`'Sheet name'!A1` to a number, a text or `null` for an empty cell) and writes the cells of
`dump_result.py` (the format of its output). The office calculates what the inputs change when the
cells are read, as it does for a person who edits them, on top of what it calculates when it opens the
file; with `--hard` it calculates everything again (`calculateAll`) as well. The input file may be `-`
for no inputs. It prints one line with the milliseconds of loading, of
putting the inputs and calculating, and of dumping, which hold no content of the workbook.
"""

import importlib.util
import json
import shutil
import sys
import tempfile
import time
import uuid
from pathlib import Path


def load(name):
    spec = importlib.util.spec_from_file_location(name, Path(__file__).with_name(f"{name}.py"))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


oracle = load("oracle")
dump = load("dump_result")


def split_reference(text):
    """The sheet name and the address of `Sheet!A1` or `'Sheet name'!A1`."""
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


def apply_inputs(document, inputs):
    for reference, value in inputs.items():
        sheet_name, address = split_reference(reference)
        cell = document.Sheets.getByName(sheet_name).getCellRangeByName(address)
        if value is None:
            # Everything a cell holds: values, texts, dates and formulas.
            cell.clearContents(1 | 2 | 4 | 16)
        elif isinstance(value, str):
            cell.setString(value)
        else:
            cell.setValue(float(value))


def main():
    source, inputs_path, target = Path(sys.argv[1]).resolve(), sys.argv[2], sys.argv[3]
    inputs = {} if inputs_path == "-" else json.loads(Path(inputs_path).read_text())
    pipe = f"sheetrs_compile_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-compile-") as directory:
        work = Path(directory)
        copy = work / source.name
        # The office opens a book of a read-only mount read-only, so it works on a copy.
        shutil.copyfile(source, copy)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            started = time.monotonic()
            document = desktop.loadComponentFromURL(
                copy.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
            )
            loaded = time.monotonic()
            # The cells are put in with the automatic calculation off, so that each one does not
            # calculate what it feeds; turning it on again leaves them for when they are read.
            document.enableAutomaticCalculation(False)
            apply_inputs(document, inputs)
            document.enableAutomaticCalculation(True)
            if "--hard" in sys.argv[4:]:
                document.calculateAll()
            calculated = time.monotonic()
            dumped = [dump.dump_sheet(i, sheet) for i, sheet in enumerate(document.Sheets)]
            dump.mark_volatile(document, dumped)
            with open(target, "w", encoding="utf-8") as out:
                for header, lines, _ in dumped:
                    out.write(header)
                    out.writelines(line[2] for line in lines)
            finished = time.monotonic()
            print(
                f"uno\tload_ms={(loaded - started) * 1000:.0f}"
                f"\tcalculate_ms={(calculated - loaded) * 1000:.0f}"
                f"\tdump_ms={(finished - calculated) * 1000:.0f}"
            )
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
