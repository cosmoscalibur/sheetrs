#!/usr/bin/env python3
"""Observes the settings of the calculation that LibreOffice reads from a file.

`observe_settings.py <cases> <output>`: `cases` has one case per line, `format<TAB>name<TAB>fragment`,
where `format` is `ods` or `xlsx` and `fragment` is the `table:calculation-settings` element (with its
children) of `content.xml`, or the `calcPr` element of `xl/workbook.xml`, or empty. The output has
`format<TAB>name<TAB>ignore_case,match_whole_cell,wildcards,regular_expressions,calc_as_shown,iteration,
count,epsilon,look_up_labels,null_date`.
"""

import importlib.util
import re
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

PROPERTIES = [
    "IgnoreCase", "MatchWholeCell", "Wildcards", "RegularExpressions", "CalcAsShown",
    "IsIterationEnabled", "IterationCount", "IterationEpsilon", "LookUpLabels",
]


def derive(base, out, format_, fragment):
    zin = zipfile.ZipFile(base)
    zout = zipfile.ZipFile(out, "w")
    for item in zin.infolist():
        data = zin.read(item.filename)
        if format_ == "ods" and item.filename == "content.xml":
            text = data.decode()
            replacement = fragment
            text = re.sub(r"<table:calculation-settings[^>]*/>", replacement, text, count=1)
            data = text.encode()
        if format_ == "xlsx" and item.filename == "xl/workbook.xml":
            text = data.decode()
            text = re.sub(r"<calcPr[^>]*/>", fragment, text)
            data = text.encode()
        zout.writestr(item, data)
    zout.close()


def main():
    cases, output = sys.argv[1:3]
    work = Path(tempfile.mkdtemp(prefix="settings_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        bases = {}
        for format_ in ("ods", "xlsx"):
            document = oracle.new_document(desktop)
            document.Sheets.getByIndex(0).getCellRangeByName("A1").setValue(1)
            bases[format_] = work / f"base.{format_}"
            document.storeToURL(
                bases[format_].as_uri(),
                (oracle.property_value("FilterName", oracle.SAVE_FILTERS[format_]),),
            )
            document.close(True)
        with open(output, "w", encoding="utf-8") as out:
            for line in config.read_lines(cases):
                format_, name, *fragment = line.split("\t")
                fragment = fragment[0] if fragment else ""
                path = work / f"{format_}_{name}.{format_}"
                derive(bases[format_], path, format_, fragment)
                document = desktop.loadComponentFromURL(
                    path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),)
                )
                values = [document.getPropertyValue(key) for key in PROPERTIES]
                null = document.getPropertyValue("NullDate")
                rendered = ",".join(
                    str(v).lower() if isinstance(v, bool) else repr(v) for v in values
                )
                out.write(f"{format_}\t{name}\t{rendered},{null.Year}-{null.Month:02d}-{null.Day:02d}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
