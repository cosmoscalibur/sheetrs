#!/usr/bin/env python3
"""Writes the data validation that LibreOffice has for each cell of a workbook after opening it.

`dump_validations.py <workbook> <output> [rows [columns]]` writes one line for each cell of the first
`rows` rows and `columns` columns (30 and 12 when they are not given) of every sheet whose validation
is not one of any value without an input message:
`sheet<TAB>row<TAB>column<TAB>property=value<TAB>...`, with the properties of the validation as the
API gives them (`type`, `operator`, `f1`, `f2`, `alert`, `show_error`, `title`, `message`,
`ignore_blank`, `show_input`, `input_title`, `input_message`, `show_list`). A text is written with
Python's `repr`. The sheet is its place, and row and column count from zero.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "oracle", Path(__file__).with_name("oracle.py")
)
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)


def properties(v):
    return [
        ("type", v.Type.value),
        (
            "operator",
            v.getOperator().value if hasattr(v, "getOperator") else v.Operator.value,
        ),
        ("f1", repr(v.getFormula1())),
        ("f2", repr(v.getFormula2())),
        ("alert", v.ErrorAlertStyle.value),
        ("show_error", v.ShowErrorMessage),
        ("title", repr(v.ErrorTitle)),
        ("message", repr(v.ErrorMessage)),
        ("ignore_blank", v.IgnoreBlankCells),
        ("show_input", v.ShowInputMessage),
        ("input_title", repr(v.InputTitle)),
        ("input_message", repr(v.InputMessage)),
        ("show_list", v.ShowList),
    ]


def main():
    source, target = Path(sys.argv[1]).resolve(), sys.argv[2]
    rows = int(sys.argv[3]) if len(sys.argv) > 3 else 30
    columns = int(sys.argv[4]) if len(sys.argv) > 4 else 12
    pipe = f"sheetrs_validations_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-validations-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            document = desktop.loadComponentFromURL(
                source.as_uri(),
                "_blank",
                0,
                (
                    oracle.property_value("Hidden", True),
                    oracle.property_value("ReadOnly", True),
                ),
            )
            with open(target, "w", encoding="utf-8") as out:
                for index, sheet in enumerate(document.Sheets):
                    for row in range(rows):
                        for column in range(columns):
                            v = sheet.getCellByPosition(column, row).Validation
                            if v.Type.value == "ANY" and not v.ShowInputMessage:
                                continue
                            fields = "\t".join(
                                f"{key}={value}" for key, value in properties(v)
                            )
                            out.write(f"{index}\t{row}\t{column}\t{fields}\n")
            document.close(True)
            desktop.terminate()
        finally:
            oracle.kill_office(office)
            office.wait()


main()
