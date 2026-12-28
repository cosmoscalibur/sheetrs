#!/usr/bin/env python3
"""Observes what an edit of the clipboard does with the number format that the result of a formula
gave a cell.

`observe_result_format_edits.py <output>`: `B1` holds `IF($A$1>0;TODAY();0.5)`, and each edit is
done from the window over it, to `D1` when it has a destination. Each line of the output is
`edit<TAB>the code of the cell after the edit<TAB>the code once A1 is 0`.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

# The commands of each edit, and the cell that is read after it.
EDITS = (
    ("paste", (("Copy", "B1"), ("Paste", "D1")), "D1"),
    ("values", (("Copy", "B1"), ("InsertContents", "D1", "SVD")), "D1"),
    ("formats", (("Copy", "B1"), ("InsertContents", "D1", "T")), "D1"),
    ("cut", (("Cut", "B1"), ("Paste", "D1")), "D1"),
    ("to-values", (("ConvertFormulaToValue", "B1"),), "B1"),
)


def main():
    output = sys.argv[1]
    with tempfile.TemporaryDirectory() as work:
        work = Path(work)
        pipe = f"edits{uuid.uuid4().hex}"
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "log")
            manager = context.ServiceManager
            desktop = manager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
            dispatcher = manager.createInstanceWithContext("com.sun.star.frame.DispatchHelper", context)
            lines = []
            for name, commands, read in EDITS:
                document = oracle.new_document(desktop)
                sheet = document.Sheets.getByIndex(0)
                controller = document.getCurrentController()
                sheet.getCellRangeByName("A1").Value = 1
                sheet.getCellRangeByName("B1").Formula = "=IF($A$1>0;TODAY();0.5)"
                document.calculateAll()
                for command, target, *flags in commands:
                    controller.select(sheet.getCellRangeByName(target))
                    arguments = ()
                    if flags:
                        values = dict(Flags=flags[0], FormulaCommand=0, SkipEmptyCells=False,
                                      Transpose=False, AsLink=False, MoveMode=4)
                        arguments = tuple(oracle.property_value(key, value) for key, value in values.items())
                    dispatcher.executeDispatch(controller.getFrame(), f".uno:{command}", "", 0, arguments)

                def code():
                    document.calculateAll()
                    cell = sheet.getCellRangeByName(read)
                    return document.NumberFormats.getByKey(cell.NumberFormat).FormatString

                after = code()
                sheet.getCellRangeByName("A1").Value = 0
                lines.append(f"{name}\t{after}\t{code()}\n")
                document.close(True)
            Path(output).write_text("".join(lines))
        finally:
            oracle.kill_office(office)


if __name__ == "__main__":
    main()
