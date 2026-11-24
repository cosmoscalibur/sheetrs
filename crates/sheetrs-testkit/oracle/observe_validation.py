#!/usr/bin/env python3
"""Observes how LibreOffice reads a data validation of an XLSX worksheet and what it does when a
value that does not meet it is entered by the API and by the dispatcher of the interface.

`observe_validation.py <output>` writes `observation<TAB>detail` lines: the properties of the
validation of each cell (`type`, `operator`, `formulas`, `alert`, `show_error`, `ignore_blank`), and for
each cell the value held after `setValue(20)` (the API) and after `.uno:EnterString` (the dispatcher),
with whether the cell is reported as invalid.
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

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
# The fragment of the worksheet part that the tests of the readers use too.
VALIDATIONS = (Path(__file__).parent.parent / "data" / "validation_sheet.xml").read_text(encoding="utf-8")
CELLS = ["A1", "A2", "A3", "A4", "A5", "A6", "A7", "A8", "A9", "A10", "A11", "A12", "A13", "C12", "A14", "A15", "A16", "A17", "A18", "A19", "A20", "A21", "B2"]


def package(path):
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/workbook.xml",
            f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        )
        z.writestr(
            "xl/worksheets/sheet1.xml",
            f'<?xml version="1.0"?><worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1"><v>5</v></c></row></sheetData>'
            f"{VALIDATIONS}</worksheet>",
        )


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="validation_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        path = work / "v.xlsx"
        package(path)
        document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
        sheet = document.Sheets.getByIndex(0)
        dispatcher = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.DispatchHelper", context)
        with open(output, "w", encoding="utf-8") as out:
            for name in CELLS:
                cell = sheet.getCellRangeByName(name)
                v = cell.Validation
                out.write(
                    f"read {name}\ttype={v.Type.value}\toperator={v.getOperator().value if hasattr(v, 'getOperator') else v.Operator.value}"
                    f"\tf1={v.getFormula1()}\tf2={v.getFormula2()}\talert={v.ErrorAlertStyle.value}"
                    f"\tshow_error={v.ShowErrorMessage}\ttitle={v.ErrorTitle!r}\tmessage={v.ErrorMessage!r}\tignore_blank={v.IgnoreBlankCells}"
                    f"\tshow_input={v.ShowInputMessage}\tinput_title={v.InputTitle!r}\tinput_message={v.InputMessage!r}\tshow_list={v.ShowList}\n"
                )
            for row in range(7):
                cell = sheet.getCellByPosition(0, row)
                cell.setValue(20)
                out.write(f"api A{row + 1}\tvalue_after_setValue(20)={cell.getValue()}\n")
            controller = document.getCurrentController()
            frame = controller.getFrame() if controller is not None else None
            out.write(f"view\thas_frame={frame is not None}\n")
            if frame is not None:
                for row in range(7):
                    controller.select(sheet.getCellByPosition(0, row))
                    args = (oracle.property_value("StringName", "20"),)
                    dispatcher.executeDispatch(frame, ".uno:EnterString", "", 0, args)
                    out.write(f"enter A{row + 1}\tvalue={sheet.getCellByPosition(0, row).getValue()}\n")
            # The text the office writes for the validations in each format.
            for key in ("xlsx", "ods"):
                saved = work / f"saved.{key}"
                document.storeToURL(saved.as_uri(), (oracle.property_value("FilterName", oracle.SAVE_FILTERS[key]),))
                archive = zipfile.ZipFile(saved)
                if key == "xlsx":
                    text = archive.read("xl/worksheets/sheet1.xml").decode()
                    found = re.findall(r"<dataValidations.*?</dataValidations>", text, flags=re.S)
                else:
                    text = archive.read("content.xml").decode()
                    found = re.findall(r"<table:content-validations>.*?</table:content-validations>", text, flags=re.S)
                    found += re.findall(r"<table:table-cell [^>]*content-validation-name[^>]*>", text)
                for piece in found:
                    out.write(f"saved {key}\t{piece}\n")
        document.close(True)
    finally:
        oracle.kill_office(office)


main()
