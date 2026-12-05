#!/usr/bin/env python3
"""Writes what LibreOffice has, after opening a workbook, of the data that the linter reads.

`dump_lint_data.py <workbook>...` opens each workbook in one office and writes `<workbook>.lint.tsv` beside it, one
line per fact, its fields separated by tabs:

- `calc  automatic=<bool>  iteration=<bool>  links=<LinkUpdateMode>`: the document;
- `created  <YYYY-MM-DDTHH:MM:SS>` or `created  none`: the creation date of the document properties;
- `view  active=<index>  shown=<index,...>`: the sheet the document opens on and the sheets that are shown;
- `sheet  <index>  protected=<bool>  used=<column,row,column,row>`: the protection of each sheet and its used
  area (from zero, first and last cell, where the cursor of the office goes to its start and to its end);
- `merged  <sheet>  <column,row,column,row>`: each merged area whose first cell is in the window;
- `cell  <sheet>  <row>  <column>  locked=<bool>  formula_hidden=<bool>`: each cell of the window whose protection is
  not locked with the formula shown;
- `external  <sheet>  <row>  <column>  <document>...`: each formula of the window that refers to other documents,
  with the names of the documents as its formula shows them;
- `color  <sheet>  <row>  <column>  font=<rrggbb|auto>  back=<rrggbb|none>`: each cell of the window whose text has a
  color that is not the automatic one or whose background is not transparent;
- `format  <sheet>  <ranges>  <entry>...`: each conditional format, its ranges (`column,row,column,row` joined by
  spaces) and its entries, each `type:operator:formula1:formula2`, the type and the operator as the numbers
  that the API gives (the operator and the formulas only for an entry of type 0, a condition);
- `module  <library>  <name>  <code>`: each module of the Basic libraries, sorted, with its source as the office gives
  it, with `\\`, `\\n`, `\\r` and `\\t` for a backslash, a line feed, a carriage return and a tab.

The window is the first 30 rows and 12 columns of every sheet.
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

ROWS = 30
COLUMNS = 12
# The `CharColor` of the automatic color of a text.
AUTOMATIC = -1


def area(address):
    return (
        f"{address.StartColumn},{address.StartRow},{address.EndColumn},{address.EndRow}"
    )


def used_area(sheet):
    cursor = sheet.createCursor()
    cursor.gotoStartOfUsedArea(False)
    start = cursor.RangeAddress
    cursor.gotoEndOfUsedArea(False)
    end = cursor.RangeAddress
    return f"{start.StartColumn},{start.StartRow},{end.EndColumn},{end.EndRow}"


def entry_text(entry):
    if entry.Type != 0:
        return f"{entry.Type}:::"
    return f"{entry.Type}:{entry.Operator}:{entry.Formula1}:{entry.Formula2}"


def created(document):
    date = document.DocumentProperties.CreationDate
    if date.Year == 0:
        return "none"
    return (
        f"{date.Year:04}-{date.Month:02}-{date.Day:02}"
        f"T{date.Hours:02}:{date.Minutes:02}:{date.Seconds:02}"
    )


def external_documents(formula):
    """The documents that a formula refers to, each once in the order of the first reference: the
    texts between single quotes followed by `#`, outside texts between double quotes."""
    found = []
    at = 0
    while at < len(formula):
        quote = formula[at]
        if quote not in "'\"":
            at += 1
            continue
        end = at + 1
        text = []
        while end < len(formula):
            if formula[end] == quote and formula[end + 1 : end + 2] == quote:
                text.append(quote)
                end += 2
            elif formula[end] == quote:
                break
            else:
                text.append(formula[end])
                end += 1
        name = "".join(text)
        if quote == "'" and formula[end + 1 : end + 2] == "#" and name not in found:
            found.append(name)
        at = end + 1
    return found


def sheet_lines(index, sheet):
    lines = [
        f"sheet\t{index}\tprotected={sheet.isProtected()}\tused={used_area(sheet)}"
    ]
    for row in range(ROWS):
        for column in range(COLUMNS):
            cell = sheet.getCellByPosition(column, row)
            cursor = sheet.createCursorByRange(cell)
            cursor.collapseToMergedArea()
            merged = cursor.RangeAddress
            first = (merged.StartColumn, merged.StartRow) == (column, row)
            if first and (merged.EndColumn, merged.EndRow) != (column, row):
                lines.append(f"merged\t{index}\t{area(merged)}")
            protection = cell.CellProtection
            if not protection.IsLocked or protection.IsFormulaHidden:
                lines.append(
                    f"cell\t{index}\t{row}\t{column}\tlocked={protection.IsLocked}"
                    f"\tformula_hidden={protection.IsFormulaHidden}"
                )
            if cell.Type.value == "FORMULA":
                documents = external_documents(cell.Formula)
                if documents:
                    lines.append(
                        "\t".join(
                            ["external", str(index), str(row), str(column), *documents]
                        )
                    )
            font = cell.CharColor
            transparent = cell.IsCellBackgroundTransparent
            if font != AUTOMATIC or not transparent:
                font_text = "auto" if font == AUTOMATIC else f"{font & 0xFFFFFF:06x}"
                back_text = (
                    "none" if transparent else f"{cell.CellBackColor & 0xFFFFFF:06x}"
                )
                lines.append(
                    f"color\t{index}\t{row}\t{column}\tfont={font_text}\tback={back_text}"
                )
    for conditional in sheet.ConditionalFormats.getConditionalFormats():
        ranges = " ".join(area(address) for address in conditional.Range.RangeAddresses)
        entries = [
            entry_text(conditional.getByIndex(i)) for i in range(conditional.getCount())
        ]
        lines.append("\t".join(["format", str(index), ranges, *entries]))
    return lines


def escape(text):
    return (
        text.replace("\\", "\\\\")
        .replace("\n", "\\n")
        .replace("\r", "\\r")
        .replace("\t", "\\t")
    )


def module_lines(document):
    libraries = document.BasicLibraries
    lines = []
    for library in libraries.ElementNames:
        if not libraries.isLibraryLoaded(library):
            libraries.loadLibrary(library)
        container = libraries.getByName(library)
        for module in container.ElementNames:
            lines.append(
                f"module\t{library}\t{module}\t{escape(container.getByName(module))}"
            )
    return sorted(lines)


def document_lines(document):
    settings = document.createInstance("com.sun.star.document.Settings")
    lines = [
        f"calc\tautomatic={document.isAutomaticCalculationEnabled()}"
        f"\titeration={document.IsIterationEnabled}\tlinks={settings.LinkUpdateMode}",
        f"created\t{created(document)}",
    ]
    names = list(document.Sheets.ElementNames)
    active = names.index(document.CurrentController.ActiveSheet.Name)
    shown = ",".join(
        str(index) for index, sheet in enumerate(document.Sheets) if sheet.IsVisible
    )
    lines.append(f"view\tactive={active}\tshown={shown}")
    for index, sheet in enumerate(document.Sheets):
        lines.extend(sheet_lines(index, sheet))
    return lines + module_lines(document)


def main():
    pipe = f"sheetrs_lint_data_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-lint-data-") as directory:
        work = Path(directory)
        office = oracle.start_office(work, pipe)
        try:
            context = oracle.connect(office, pipe, work / "soffice.log")
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            for name in sys.argv[1:]:
                source = Path(name).resolve()
                document = desktop.loadComponentFromURL(
                    source.as_uri(),
                    "_blank",
                    0,
                    (
                        oracle.property_value("Hidden", True),
                        oracle.property_value("ReadOnly", True),
                    ),
                )
                lines = document_lines(document)
                document.close(True)
                Path(f"{source}.lint.tsv").write_text(
                    "\n".join(lines) + "\n", encoding="utf-8"
                )
        finally:
            oracle.kill_office(office)


if __name__ == "__main__":
    main()
