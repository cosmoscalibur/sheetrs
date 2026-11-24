#!/usr/bin/env python3
"""Observes whether LibreOffice loads a document with many repeated cells and how much memory it
holds at the peak.

`observe_limit.py <output> <document>...` writes one line per document:
`document<TAB>loaded<TAB>seconds<TAB>peak_mib<TAB>detail`, where `loaded` is `yes`, `no` (the load
returned no document) or `killed` (the office exited), and `peak_mib` is the highest resident size of
the office processes that was seen while it loaded.
"""

import importlib.util
import os
import sys
import tempfile
import threading
import time
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle


def resident_mib():
    total = 0
    for entry in os.listdir("/proc"):
        if not entry.isdigit():
            continue
        try:
            with open(f"/proc/{entry}/comm") as comm:
                if not comm.read().startswith("soffice"):
                    continue
            with open(f"/proc/{entry}/status") as status:
                for line in status:
                    if line.startswith("VmRSS:"):
                        total += int(line.split()[1])
        except OSError:
            continue
    return total / 1024


def main():
    output, documents = sys.argv[1], sys.argv[2:]
    work = Path(tempfile.mkdtemp(prefix="limit_", dir=config.WORK))
    with open(output, "w", encoding="utf-8") as out:
        for path in documents:
            pipe = "p" + uuid.uuid4().hex[:8]
            office = oracle.start_office(work, pipe)
            peak = [0.0]
            running = [True]

            def watch():
                while running[0]:
                    peak[0] = max(peak[0], resident_mib())
                    time.sleep(0.2)

            thread = threading.Thread(target=watch, daemon=True)
            thread.start()
            started = time.monotonic()
            loaded, detail = "yes", ""
            try:
                context = oracle.connect(office, pipe, work / "soffice.log")
                desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
                document = desktop.loadComponentFromURL(
                    Path(path).as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
                )
                if document is None:
                    loaded = "no"
                else:
                    sheet = document.Sheets.getByIndex(0)
                    cursor = sheet.createCursor()
                    cursor.gotoEndOfUsedArea(False)
                    detail = f"used_end={cursor.RangeAddress.EndColumn},{cursor.RangeAddress.EndRow}"
                    document.close(True)
            except Exception as error:
                loaded = "killed" if office.poll() is not None else "no"
                detail = f"{type(error).__name__}"
            running[0] = False
            thread.join()
            out.write(
                f"{Path(path).name}\t{loaded}\t{time.monotonic() - started:.1f}\t{peak[0]:.0f}\t{detail}\n"
            )
            out.flush()
            oracle.kill_office(office)


main()
