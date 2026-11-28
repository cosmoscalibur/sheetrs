#!/usr/bin/env python3
"""The calculation of every formula of a workbook through the public UNO API, measured.

`calculate_uno.py <input.xlsx> [repetitions]` opens the workbook in a headless LibreOffice and calls
`calculateAll` on it `repetitions` times (1 by default). It prints one tab separated line for each
phase, `phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib`, for `start`, `load` and each `calculate`
(`calculate1`, `calculate2`...), then a `status` line, in the form of `production_uno.py`, whose
`Phases` measure the office (`soffice.bin`) and this script together.
"""

import importlib.util
import sys
import tempfile
import time
import uuid
from pathlib import Path


def load(name):
    spec = importlib.util.spec_from_file_location(
        name, Path(__file__).with_name(f"{name}.py")
    )
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


oracle = load("oracle")
production = load("production_uno")


def main():
    source = Path(sys.argv[1]).resolve()
    repetitions = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    pipe = f"sheetrs_calc_{uuid.uuid4().hex}"
    began = time.monotonic()
    phase = "start"
    with tempfile.TemporaryDirectory(prefix="sheetrs-calc-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        phases = production.Phases(None)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            phases.office_pid = production.find_office_pid(pipe)
            pid, me = phases.office_pid, phases.me
            print(
                f"start\t{(time.monotonic() - began) * 1000:.0f}\t"
                f"{production.status_kib(pid, 'VmHWM') + production.status_kib(me, 'VmHWM')}\t"
                f"{production.status_kib(pid, 'VmRSS') + production.status_kib(me, 'VmRSS')}",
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
            for number in range(1, repetitions + 1):
                phase = f"calculate{number}"
                started = phases.begin()
                document.calculateAll()
                phases.end(phase, started)
            print("status\tok")
            document.close(True)
            desktop.terminate()
        except (
            Exception
        ) as error:  # the office may die in any phase: that is a measurement
            print(
                f"status\tfailed\t{phase}\terror={type(error).__name__}"
                f"\toffice_exit={office.poll()}"
            )
        finally:
            oracle.kill_office(office)
            office.wait()


if __name__ == "__main__":
    main()
