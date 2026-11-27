#!/usr/bin/env python3
"""The flow of a compiled program through the public UNO API, measured.

`compile_uno.py <label> <book.xlsx> [inputs.json] [--all]` opens the workbook in a headless LibreOffice, puts the
inputs in (the file that `compile_perturb.py` writes: `{"Sheet!A1": value}`) with the automatic
calculation off, calculates what is dirty once (or every formula with `--all`) and reads the values of every sheet, which is what a
compiled program gives back. It prints one tab separated line for each phase on the standard output,
`phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib`, for `start` (the office up and connected, which is not
counted), `load`, `put` (the inputs, one call of the bridge for each run of neighbours: the time of the bridge
and not of the office, so it is not counted either), `calculate` and `read`, then `total` and `status`; and, on the standard error, the line
`label<TAB>wall_ms<TAB>peak_kib<TAB>exit` that `run_measured.py` prints, so that `bench-compile.sh` reads
both the same way. The peak of a phase is the high-water mark of the resident set of the office plus the
one of this script, both reset before the phase, so it is an upper bound of the memory of the pair.
"""

import importlib.util
import json
import shutil
import sys
import tempfile
import time
import uuid
from pathlib import Path

HERE = Path(__file__).parent


def load(name):
    spec = importlib.util.spec_from_file_location(name, HERE / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


oracle = load("oracle")
production = load("production_uno")
find_office_pid = production.find_office_pid
status_kib = production.status_kib
Phases = production.Phases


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


def put_inputs(document, inputs):
    """Writes the inputs, a run of neighbours in a row with one call: every input is a constant, so
    writing its value is what the office does when it is typed, and a call for each of thousands
    would measure the bridge and not the office."""
    sheets = document.Sheets
    places = {}
    for reference, value in inputs.items():
        name, address = split_reference(reference)
        row, column = parse_cell(address)
        places.setdefault(name, {})[(row, column)] = value
    for name, cells in places.items():
        sheet = sheets.getByName(name)
        run = []
        for (row, column), value in sorted(cells.items()):
            if run and (row, column) != (run[-1][0], run[-1][1] + 1):
                write_run(sheet, run)
                run = []
            run.append((row, column, value))
        if run:
            write_run(sheet, run)


def write_run(sheet, run):
    row, first = run[0][0], run[0][1]
    area = sheet.getCellRangeByPosition(first, row, run[-1][1], row)
    try:
        area.setDataArray((tuple(float(value) for _, _, value in run),))
    except Exception:
        # A run that the office does not take as a block (a cell that it protects, for instance) goes one
        # cell at a time.
        for row, column, value in run:
            sheet.getCellByPosition(column, row).setValue(float(value))


def read_values(document):
    cells = 0
    for sheet in document.Sheets:
        cursor = sheet.createCursor()
        cursor.gotoEndOfUsedArea(False)
        last = cursor.RangeAddress
        area = sheet.getCellRangeByPosition(0, 0, last.EndColumn, last.EndRow)
        cells += sum(len(row) for row in area.getDataArray())
    return cells


def main():
    label, source = sys.argv[1], Path(sys.argv[2]).resolve()
    rest = [argument for argument in sys.argv[3:] if argument != "--all"]
    everything = "--all" in sys.argv[3:]
    inputs = json.loads(Path(rest[0]).read_text()) if rest else {}
    pipe = f"sheetrs_compile_{uuid.uuid4().hex}"
    began = time.monotonic()
    phase = "start"
    code = 0
    with tempfile.TemporaryDirectory(prefix="sheetrs-compile-") as directory:
        work = Path(directory)
        # The office opens a book of a read-only mount read-only, and then it takes no block of values,
        # so the book is copied first, before the time starts.
        copy = work / "book.xlsx"
        shutil.copyfile(source, copy)
        source = copy
        office = oracle.start_office(work, pipe)
        phases = Phases(None)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            phases.office_pid = find_office_pid(pipe)
            print(
                f"start\t{(time.monotonic() - began) * 1000:.0f}\t"
                f"{status_kib(phases.office_pid, 'VmHWM') + status_kib(phases.me, 'VmHWM')}\t"
                f"{status_kib(phases.office_pid, 'VmRSS') + status_kib(phases.me, 'VmRSS')}",
                flush=True,
            )
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            phase = "load"
            started = phases.begin()
            document = desktop.loadComponentFromURL(
                source.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
            )
            phases.end("load", started)
            phase = "put"
            started = phases.begin()
            if inputs or everything:
                document.enableAutomaticCalculation(False)
                put_inputs(document, inputs)
            phases.end("put", started, counts=False)
            # The memory of the phase counts for the peak, though its time does not.
            phases.peak = max(
                phases.peak,
                status_kib(phases.office_pid, "VmHWM") + status_kib(phases.me, "VmHWM"),
            )
            phase = "calculate"
            started = phases.begin()
            if everything:
                document.calculateAll()
            elif inputs:
                document.calculate()
            phases.end("calculate", started)
            phase = "read"
            started = phases.begin()
            cells = read_values(document)
            phases.end("read", started)
            print(f"cells\t{cells}")
            print(f"total\t{phases.total:.0f}\t{phases.peak}\t0")
            print("status\tok")
            document.close(True)
            desktop.terminate()
        except (
            Exception
        ) as error:  # the office may die in any phase: that is a measurement
            code = 1
            peak = status_kib(phases.office_pid, "VmHWM") + status_kib(
                phases.me, "VmHWM"
            )
            print(
                f"status\tfailed\t{phase}\telapsed_ms={(time.monotonic() - began) * 1000:.0f}"
                f"\tpeak_kib={peak}\toffice_exit={office.poll()}\terror={type(error).__name__}"
                f"\tmessage={str(error)[:200]!r}\tline={error.__traceback__.tb_lineno}"
            )
            phases.peak = max(phases.peak, peak)
        finally:
            oracle.kill_office(office)
            office.wait()
    print(f"{label}\t{phases.total:.0f}\t{phases.peak}\t{code}", file=sys.stderr)
    sys.exit(code)


main()
