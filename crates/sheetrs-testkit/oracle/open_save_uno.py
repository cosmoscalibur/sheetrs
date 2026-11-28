#!/usr/bin/env python3
"""Opening a workbook and saving it as XLSX and as ODS through the public UNO API, measured.

`open_save_uno.py <input.xlsx> <directory>` opens the workbook in a headless LibreOffice and stores it
as `saved.xlsx` and `saved.ods` in the directory. It prints one tab separated line for each phase,
`phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib`, for `start`, `load`, `store_xlsx` and `store_ods`,
then a `status` line, in the form of `calculate_uno.py`, whose peaks are those of the office
(`soffice.bin`) and this script together, reset before each phase.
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

FILTERS = (
    ("store_xlsx", "saved.xlsx", "Calc MS Excel 2007 XML"),
    ("store_ods", "saved.ods", "calc8"),
)


def main():
    source = Path(sys.argv[1]).resolve()
    target = Path(sys.argv[2]).resolve()
    pipe = f"sheetrs_open_save_{uuid.uuid4().hex}"
    began = time.monotonic()
    phase = "start"
    with tempfile.TemporaryDirectory(prefix="sheetrs-open-save-") as directory:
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
            for name, file_name, filter_name in FILTERS:
                phase = name
                started = phases.begin()
                document.storeToURL(
                    (target / file_name).as_uri(),
                    (oracle.property_value("FilterName", filter_name),),
                )
                phases.end(name, started)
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
