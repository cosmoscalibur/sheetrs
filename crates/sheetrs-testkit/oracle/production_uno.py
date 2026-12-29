#!/usr/bin/env python3
"""The production flow through the public UNO API, measured.

`production_uno.py <input.xlsx> <output.xlsx> <plan.json>` opens the workbook in a headless
LibreOffice, applies the operations of the plan that `bench_production` writes (`PLAN_JSON`) in
order, calculates what is dirty and saves the XLSX. It prints one tab separated line for each
phase, `phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib`, for `start` (the office up and
connected), `load`, `operate` and `save`, then `total` (without `start`), `total_with_start` and a
`status` line. The peak of a phase is the high-water mark of the resident set of the office
(`soffice.bin`) plus the one of this script, both reset before the phase, so it is an upper bound
of the memory of the pair at any instant. An office that dies in a phase (for example killed for
lack of memory) is reported as `status<TAB>failed<TAB>phase<TAB>...` with the time and the peak
reached.

The operations are the ones of the plan of `sheetrs`, by the public API: `delete_columns` and
`delete_rows` remove the lines, `hide_rows` hides every run with one command, and
`to_values` calculates and runs `.uno:ConvertFormulaToValue` on the range, as the oracle of the
other tests does. The plan that `bench_production` writes with `DETAIL=1` has also `find_replace`
(a replacement in the formulas and texts of the used area of the sheet), `copy_paste` (the used
area copied and pasted at its right through the clipboard of the office), `add_name` and
`delete_name` (a name of the workbook) and `rename_sheet`.

With `DETAIL=1` the script also prints, before the line of `operate`, one line
`operation<TAB>kind<TAB>milliseconds<TAB>peak_kib` for each operation of the plan, the calculation
that a `to_values` runs first apart as `calculation`, with the peak reset before each; the line
of `operate` then has the peak of the last operation only.
"""

import importlib.util
import json
import os
import sys
import tempfile
import time
import uuid
from pathlib import Path


spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

XLSX_FILTER = "Calc MS Excel 2007 XML"


def column_name(index):
    name = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        name = chr(65 + rest) + name
    return name


def find_office_pid(pipe):
    """The pid of the `soffice.bin` that serves the pipe."""
    for entry in os.listdir("/proc"):
        if not entry.isdigit():
            continue
        try:
            command = Path(f"/proc/{entry}/cmdline").read_bytes()
        except OSError:
            continue
        if pipe.encode() in command and b"soffice.bin" in command:
            return int(entry)
    return None


def status_kib(pid, field):
    try:
        for line in Path(f"/proc/{pid}/status").read_text().splitlines():
            if line.startswith(field + ":"):
                return int(line.split()[1])
    except OSError:
        pass
    return 0


class Phases:
    def __init__(self, office_pid):
        self.office_pid = office_pid
        self.me = os.getpid()
        self.total = 0.0
        self.peak = 0

    def begin(self):
        for pid in (self.office_pid, self.me):
            if pid:
                try:
                    Path(f"/proc/{pid}/clear_refs").write_text("5")
                except OSError:
                    pass
        return time.monotonic()

    def end(self, name, started, counts=True, prefix=""):
        elapsed = (time.monotonic() - started) * 1000
        peak = status_kib(self.office_pid, "VmHWM") + status_kib(self.me, "VmHWM")
        rss = status_kib(self.office_pid, "VmRSS") + status_kib(self.me, "VmRSS")
        print(f"{prefix}{name}\t{elapsed:.0f}\t{peak}\t{rss}", flush=True)
        if counts:
            self.total += elapsed
            self.peak = max(self.peak, peak)


def used_area(sheet):
    """The used area of the sheet, as a range."""
    cursor = sheet.createCursor()
    cursor.gotoStartOfUsedArea(False)
    cursor.gotoEndOfUsedArea(True)
    return cursor


def apply_plan(document, dispatcher, plan, phases=None):
    sheets = document.Sheets
    for op in plan:
        sheet = sheets.getByName(op["sheet"])
        kind = op["op"]
        if phases is not None and kind == "to_values":
            started = phases.begin()
            document.calculate()
            phases.end("calculation", started, counts=False, prefix="operation\t")
        started = phases.begin() if phases is not None else None
        if kind == "delete_columns":
            sheet.Columns.removeByIndex(op["first"], op["count"])
        elif kind == "delete_rows":
            sheet.Rows.removeByIndex(op["first"], op["count"])
        elif kind == "hide_rows":
            # One command over every run, as the operation is one: a call for each run makes
            # the office redo its work for hidden rows as many times as there are runs.
            ranges = document.createInstance("com.sun.star.sheet.SheetCellRanges")
            ranges.addRangeAddresses(
                tuple(
                    sheet.getCellRangeByPosition(
                        0, first, 0, first + count - 1
                    ).RangeAddress
                    for first, count in op["runs"]
                ),
                False,
            )
            controller = document.CurrentController
            controller.select(ranges)
            dispatcher.executeDispatch(controller.Frame, ".uno:HideRow", "", 0, ())
        elif kind == "to_values":
            document.calculate()
            (r0, c0), (r1, c1) = op["first"], op["last"]
            area = sheet.getCellRangeByName(
                f"{column_name(c0)}{r0 + 1}:{column_name(c1)}{r1 + 1}"
            )
            controller = document.CurrentController
            controller.select(area)
            dispatcher.executeDispatch(
                controller.Frame, ".uno:ConvertFormulaToValue", "", 0, ()
            )
        elif kind == "to_values_ranges":
            # One range after the other, calculating before each, as the conversions it
            # stands for run in the application.
            for r0, c0, r1, c1 in op["ranges"]:
                document.calculate()
                area = sheet.getCellRangeByName(
                    f"{column_name(c0)}{r0 + 1}:{column_name(c1)}{r1 + 1}"
                )
                controller = document.CurrentController
                controller.select(area)
                dispatcher.executeDispatch(
                    controller.Frame, ".uno:ConvertFormulaToValue", "", 0, ()
                )
        elif kind == "find_replace":
            descriptor = sheet.createReplaceDescriptor()
            descriptor.setSearchString(op["search"])
            descriptor.setReplaceString(op["replace"])
            descriptor.SearchCaseSensitive = True
            descriptor.SearchWords = False
            descriptor.SearchType = 0
            used_area(sheet).replaceAll(descriptor)
        elif kind == "copy_paste":
            area = used_area(sheet)
            address = area.RangeAddress
            controller = document.CurrentController
            controller.select(area)
            dispatcher.executeDispatch(controller.Frame, ".uno:Copy", "", 0, ())
            controller.select(
                sheet.getCellByPosition(address.EndColumn + 1, address.StartRow)
            )
            dispatcher.executeDispatch(controller.Frame, ".uno:Paste", "", 0, ())
        elif kind == "add_name":
            origin = oracle.uno.createUnoStruct("com.sun.star.table.CellAddress")
            document.NamedRanges.addNewByName(op["name"], op["expression"], origin, 0)
        elif kind == "delete_name":
            document.NamedRanges.removeByName(op["name"])
        elif kind == "rename_sheet":
            sheet.Name = op["name"]
        else:
            raise ValueError(f"unknown operation {kind}")
        if phases is not None:
            phases.end(kind, started, counts=False, prefix="operation\t")
    document.calculate()


def main():
    source, target = Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve()
    plan = [
        json.loads(line) for line in Path(sys.argv[3]).read_text().splitlines() if line
    ]
    pipe = f"sheetrs_prod_{uuid.uuid4().hex}"
    began = time.monotonic()
    phase = "start"
    with tempfile.TemporaryDirectory(prefix="sheetrs-prod-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        phases = Phases(None)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            phases.office_pid = find_office_pid(pipe)
            # The start is measured from the process launch, not from a reset peak.
            print(
                f"start\t{(time.monotonic() - began) * 1000:.0f}\t"
                f"{status_kib(phases.office_pid, 'VmHWM') + status_kib(phases.me, 'VmHWM')}\t"
                f"{status_kib(phases.office_pid, 'VmRSS') + status_kib(phases.me, 'VmRSS')}",
                flush=True,
            )
            start_ms = (time.monotonic() - began) * 1000
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            dispatcher = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.DispatchHelper", context
            )
            phase = "load"
            started = phases.begin()
            document = desktop.loadComponentFromURL(
                source.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
            )
            phases.end("load", started)
            phase = "operate"
            started = phases.begin()
            detail = Phases(phases.office_pid) if os.environ.get("DETAIL") else None
            apply_plan(document, dispatcher, plan, detail)
            phases.end("operate", started)
            phase = "save"
            started = phases.begin()
            document.storeToURL(
                target.as_uri(), (oracle.property_value("FilterName", XLSX_FILTER),)
            )
            phases.end("save", started)
            print(f"total\t{phases.total:.0f}\t{phases.peak}\t0")
            print(f"total_with_start\t{phases.total + start_ms:.0f}\t{phases.peak}\t0")
            print("status\tok")
            document.close(True)
            desktop.terminate()
        except (
            Exception
        ) as error:  # the office may die in any phase: that is a measurement
            elapsed = (time.monotonic() - began) * 1000
            code = office.poll()
            peak = status_kib(phases.office_pid, "VmHWM") + status_kib(
                phases.me, "VmHWM"
            )
            print(
                f"status\tfailed\t{phase}\telapsed_ms={elapsed:.0f}\tpeak_kib={peak}"
                f"\toffice_exit={code}\terror={type(error).__name__}\tline={error.__traceback__.tb_lineno}"
            )
        finally:
            oracle.kill_office(office)
            office.wait()


if __name__ == "__main__":
    main()
