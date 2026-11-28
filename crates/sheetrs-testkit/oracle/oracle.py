#!/usr/bin/env python3
"""Black-box oracle: applies test cases to LibreOffice through its public UNO API.

Reads {"cases": [...]} as JSON on stdin and writes {"office": ..., "results": [...]}
on stdout. One LibreOffice process, started with a fresh user profile, serves
every case of a run. The process and everything it spawned is killed when the
run ends or exceeds RUN_TIMEOUT_SECONDS.
"""

import contextlib
import json
import math
import os
import re
import signal
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.connection import NoConnectException
from com.sun.star.lang import Locale
from com.sun.star.sheet.FilterOperator import GREATER
from com.sun.star.sheet.FormulaResult import STRING as FORMULA_RESULT_STRING
from com.sun.star.table.CellContentType import EMPTY, FORMULA, TEXT, VALUE

CONNECT_TIMEOUT_SECONDS = 90
RUN_TIMEOUT_SECONDS = 300
# The rows and columns whose sizes a case reports, from the first one.
SIZED_LINES = 256
SHUTDOWN_TIMEOUT_SECONDS = 30
LOG_TAIL_BYTES = 2000
SAVE_FILTERS = {
    "xlsx": "Calc MS Excel 2007 XML",
    "ods": "calc8",
    "csv": "Text - txt - csv (StarCalc)",
}
ROW_SPAN = re.compile(r"([0-9]+)(?::([0-9]+))?")
COLUMN_SPAN = re.compile(r"([A-Za-z]{1,3})(?::([A-Za-z]{1,3}))?")
# The rows and columns of the sheet that are looked at for backgrounds.
BACKGROUND_ROWS = 60
BACKGROUND_COLUMNS = 26


def property_value(name, value):
    prop = PropertyValue()
    prop.Name = name
    prop.Value = value
    return prop


LOCALE_PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>{tag}</value></prop></item>
</oor:items>
"""


def start_office(work_dir, pipe):
    # A run can fix the system locale of the office (`SHEETRS_ORACLE_LOCALE`, a tag such as `es-CO`),
    # which the formats of a new document and the reading of texts follow.
    tag = os.environ.get("SHEETRS_ORACLE_LOCALE")
    if tag:
        user = work_dir / "profile" / "user"
        user.mkdir(parents=True, exist_ok=True)
        (user / "registrymodifications.xcu").write_text(LOCALE_PROFILE.format(tag=tag), encoding="utf-8")
    command = [
        "soffice",
        f"-env:UserInstallation={(work_dir / 'profile').as_uri()}",
        "--headless",
        "--norestore",
        "--nologo",
        "--nodefault",
        "--nolockcheck",
        f"--accept=pipe,name={pipe};urp;StarOffice.ComponentContext",
    ]
    with (work_dir / "soffice.log").open("wb") as log:
        # Own session: the whole process group can be killed, including the
        # soffice.bin child that the launcher starts.
        # The locale of the machine decides how booleans and numbers are shown, so the office
        # runs in the one that has no language of its own.
        environment = {
            **os.environ,
            "LC_ALL": "C.UTF-8",
            "LANG": "C.UTF-8",
            "LANGUAGE": "",
        }
        return subprocess.Popen(
            command, stdout=log, stderr=log, start_new_session=True, env=environment
        )


def kill_office(office):
    with contextlib.suppress(ProcessLookupError):
        os.killpg(office.pid, signal.SIGKILL)


def remove_lock_files(cases):
    """Removes the lock files that an office killed with documents open leaves beside them, which
    make the next run fail to open those documents."""
    for case in cases:
        for op in case["ops"]:
            path = op.get("path")
            if path:
                lock = Path(path).with_name(f".~lock.{Path(path).name}#")
                with contextlib.suppress(FileNotFoundError):
                    lock.unlink()


def connect(office, pipe, log_path):
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local
    )
    url = f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext"
    deadline = time.monotonic() + CONNECT_TIMEOUT_SECONDS
    while True:
        try:
            return resolver.resolve(url)
        except NoConnectException:
            if office.poll() is not None:
                tail = log_path.read_bytes()[-LOG_TAIL_BYTES:].decode(errors="replace")
                raise RuntimeError(
                    f"soffice exited with code {office.returncode}: {tail}"
                ) from None
            if time.monotonic() > deadline:
                raise
            time.sleep(0.25)


def office_version(context):
    provider = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.configuration.ConfigurationProvider", context
    )
    node = provider.createInstanceWithArguments(
        "com.sun.star.configuration.ConfigurationAccess",
        (property_value("nodepath", "/org.openoffice.Setup/Product"),),
    )
    return node.getByName("ooSetupVersionAboutBox")


def allow_paste_over_data(context):
    """Turns off the question that a paste over cells that hold data asks, which nobody is there
    to answer: without it the office does not paste."""
    provider = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.configuration.ConfigurationProvider", context
    )
    node = provider.createInstanceWithArguments(
        "com.sun.star.configuration.ConfigurationUpdateAccess",
        (property_value("nodepath", "/org.openoffice.Office.Calc/Input"),),
    )
    node.setPropertyValue("ReplaceCellsWarning", False)
    node.commitChanges()


def new_document(desktop):
    return desktop.loadComponentFromURL(
        "private:factory/scalc", "_blank", 0, (property_value("Hidden", True),)
    )


def populate(document, sheets):
    collection = document.Sheets
    collection.getByIndex(0).Name = sheets[0]["name"]
    for position, spec in enumerate(sheets[1:], start=1):
        collection.insertNewByName(spec["name"], position)
    for spec in sheets:
        sheet = collection.getByName(spec["name"])
        for address, content in spec["cells"].items():
            cell = sheet.getCellRangeByName(address)
            if isinstance(content, str) and content.startswith("="):
                cell.setFormula(content)
            elif isinstance(content, str):
                cell.setString(content)
            else:
                cell.setValue(float(content))
    # Typed cells are calculated on entry in the UI; calculate them all so
    # every cell holds its result before the operations run.
    document.calculateAll()


def row_span(spec):
    match = ROW_SPAN.fullmatch(spec)
    if match is None:
        raise ValueError(f"invalid row span {spec!r}: expected N or N:M")
    start, end = int(match[1]), int(match[2] or match[1])
    if not 1 <= start <= end:
        raise ValueError(
            f"invalid row span {spec!r}: rows are one-based and the span cannot be reversed"
        )
    return start - 1, end - start + 1


def column_span(sheet, spec):
    match = COLUMN_SPAN.fullmatch(spec)
    if match is None:
        raise ValueError(
            f"invalid column span {spec!r}: expected letters as in B or B:C"
        )
    first, last = match[1], match[2] or match[1]
    start = sheet.getCellRangeByName(f"{first}1").RangeAddress.StartColumn
    end = sheet.getCellRangeByName(f"{last}1").RangeAddress.StartColumn
    if end < start:
        raise ValueError(f"invalid column span {spec!r}: the span cannot be reversed")
    return start, end - start + 1


def clipboard_range(sheet, spec):
    """The range a clipboard operation names: rows as 2:3, columns as B:C, cells as A1:C3."""
    if ROW_SPAN.fullmatch(spec):
        start, count = row_span(spec)
        return sheet.getCellRangeByPosition(
            0, start, sheet.Columns.Count - 1, start + count - 1
        )
    if COLUMN_SPAN.fullmatch(spec):
        start, count = column_span(sheet, spec)
        return sheet.getCellRangeByPosition(
            start, 0, start + count - 1, sheet.Rows.Count - 1
        )
    return sheet.getCellRangeByName(spec)


def clipboard_selection(document, sheet, spec):
    """What a clipboard operation selects: one range, or several areas as `A1:A3,C1:C3`."""
    if "," not in spec:
        return clipboard_range(sheet, spec)
    selection = document.createInstance("com.sun.star.sheet.SheetCellRanges")
    for part in spec.split(","):
        selection.addRangeAddress(clipboard_range(sheet, part).RangeAddress, False)
    return selection


def text_filter_options(options):
    """The token string of the text import filter, which names every option explicitly."""
    flag = lambda value: "true" if value else "false"
    tokens = [
        options["separator"],
        options["delimiter"],
        options["charset"],
        1,
        "",
        options["language"],
        flag(options["quoted_fields"] == "text"),
        flag(options["special_numbers"] == "detected"),
        "false",
        "false",
        flag(options["spaces"] == "trimmed"),
        -1,
        flag(options["formula_fields"] == "evaluated"),
    ]
    return ",".join(str(token) for token in tokens)


def copy_sheet(sheets, source, name, position):
    """Copies a sheet. copyByName always names the copy: when the name it is given is not valid or
    is taken it raises, but the copy stays under the name the office gives a copy that is not
    named, which is how a copy without a name is made."""
    if name is not None:
        sheets.copyByName(source, name, position)
        return
    before = set(sheets.ElementNames)
    try:
        sheets.copyByName(source, "/", position)
    except Exception:
        pass
    if len(set(sheets.ElementNames) - before) != 1:
        raise RuntimeError(f"the office did not leave a copy of {source!r}")


def search_descriptor(descriptor, op):
    """Sets the search of `op` on a search or replace descriptor; the escape character of its
    wildcards stays the default, a backslash."""
    descriptor.setSearchString(op["search"])
    descriptor.SearchCaseSensitive = op["case_sensitive"]
    descriptor.SearchWords = op["whole_cell"]
    descriptor.SearchType = 1 if op["values"] else 0
    descriptor.SearchRegularExpression = op.get("syntax") == "regex"
    descriptor.SearchWildcard = op.get("syntax") == "wildcards"
    descriptor.SearchByRow = op.get("by_row", False)
    descriptor.SearchFiltered = op.get("filtered", False)
    return descriptor


def found_cells(document, op):
    """The A1 addresses of the cells that the search of `op` finds, in the order findFirst and
    findNext give them."""
    sheet = document.Sheets.getByName(op["sheet"])
    within = sheet.getCellRangeByName(op["range"])
    descriptor = search_descriptor(sheet.createSearchDescriptor(), op)
    found = []
    cell = within.findFirst(descriptor)
    while cell is not None:
        found.append(cell.AbsoluteName.split(".")[-1].replace("$", ""))
        cell = within.findNext(cell, descriptor)
    return found


def apply_op(desktop, document, dispatcher, op):
    """Applies one operation and returns the document that is current afterwards."""
    kind = op["op"]
    if kind == "open":
        # Loaded as the UI does by default: cached results are trusted, not recalculated.
        properties = [property_value("Hidden", True)]
        text_filter = op.get("filter")
        if text_filter is not None:
            properties += [
                property_value("FilterName", "Text - txt - csv (StarCalc)"),
                property_value("FilterOptions", text_filter_options(text_filter)),
            ]
        loaded = desktop.loadComponentFromURL(
            Path(op["path"]).as_uri(), "_blank", 0, tuple(properties)
        )
        document.close(True)
        return loaded
    if kind == "add_basic_module":
        libraries = document.BasicLibraries
        if not libraries.hasByName(op["library"]):
            libraries.createLibrary(op["library"])
        library = libraries.getByName(op["library"])
        library.insertByName(op["module"], op["source"])
    elif kind == "set_cells":
        sheet = document.Sheets.getByName(op["sheet"])
        for address, content in op["cells"].items():
            cell = sheet.getCellRangeByName(address)
            if isinstance(content, str) and content.startswith("="):
                cell.setFormula(content)
            elif isinstance(content, str):
                cell.setString(content)
            else:
                cell.setValue(float(content))
    elif kind == "recalculate":
        document.calculate()
    elif kind == "recalculate_hard":
        document.calculateAll()
    elif kind == "activate_sheet":
        document.CurrentController.setActiveSheet(
            document.Sheets.getByName(op["sheet"])
        )
    elif kind in ("hide_sheet", "show_sheet"):
        document.Sheets.getByName(op["sheet"]).IsVisible = kind == "show_sheet"
    elif kind == "add_sheet":
        document.Sheets.insertNewByName(op["name"], op["position"])
    elif kind == "duplicate_sheet":
        copy_sheet(document.Sheets, op["sheet"], op.get("name"), op["position"])
    elif kind == "move_sheet":
        document.Sheets.moveByName(op["sheet"], op["position"])
    elif kind == "rename_sheet":
        document.Sheets.getByName(op["sheet"]).Name = op["name"]
    elif kind == "rename_name":
        scope = document.Sheets.getByName(op["sheet"]) if op.get("sheet") else document
        scope.NamedRanges.getByName(op["name"]).setName(op["new_name"])
    elif kind == "delete_sheet":
        document.Sheets.removeByName(op["sheet"])
    elif kind == "clear_named":
        scope = document.Sheets.getByName(op["sheet"]) if op.get("sheet") else document
        cells = scope.NamedRanges.getByName(op["name"]).getReferredCells()
        if cells is None:
            raise ValueError(f"the name {op['name']!r} does not refer to cells")
        # VALUE | DATETIME | STRING | FORMULA: formats and notes stay.
        cells.clearContents(1 | 2 | 4 | 16)
    elif kind in ("add_name", "delete_name"):
        scope = document.Sheets.getByName(op["sheet"]) if op.get("sheet") else document
        names = scope.NamedRanges
        if kind == "delete_name":
            names.removeByName(op["name"])
        else:
            origin = uno.createUnoStruct("com.sun.star.table.CellAddress")
            names.addNewByName(op["name"], op["expression"], origin, 0)
    elif kind == "save_as":
        properties = [property_value("FilterName", SAVE_FILTERS[op["format"]])]
        if op.get("filter_options"):
            properties.append(property_value("FilterOptions", op["filter_options"]))
        document.storeToURL(Path(op["path"]).as_uri(), tuple(properties))
    else:
        sheet = document.Sheets.getByName(op["sheet"])
        if kind == "delete_rows":
            start, count = row_span(op["rows"])
            sheet.Rows.removeByIndex(start, count)
        elif kind == "delete_columns":
            start, count = column_span(sheet, op["columns"])
            sheet.Columns.removeByIndex(start, count)
        elif kind == "add_rows":
            start, count = row_span(op["rows"])
            sheet.Rows.insertByIndex(start, count)
        elif kind == "add_columns":
            start, count = column_span(sheet, op["columns"])
            sheet.Columns.insertByIndex(start, count)
        elif kind == "hide_rows":
            start, count = row_span(op["rows"])
            for index in range(start, start + count):
                sheet.Rows.getByIndex(index).IsVisible = False
        elif kind == "show_rows":
            start, count = row_span(op["rows"])
            for index in range(start, start + count):
                sheet.Rows.getByIndex(index).IsVisible = True
        elif kind == "filter_rows":
            area = sheet.getCellRangeByName(op["range"])
            descriptor = area.createFilterDescriptor(True)
            descriptor.ContainsHeader = True
            field = uno.createUnoStruct("com.sun.star.sheet.TableFilterField")
            field.Field = op["column"]
            field.Operator = GREATER
            field.IsNumeric = True
            field.NumericValue = op["above"]
            descriptor.setFilterFields((field,))
            area.filter(descriptor)
        elif kind in ("hide_columns", "show_columns"):
            start, count = column_span(sheet, op["columns"])
            for index in range(start, start + count):
                sheet.Columns.getByIndex(index).IsVisible = kind == "show_columns"
        elif kind == "set_row_height":
            start, count = row_span(op["rows"])
            for index in range(start, start + count):
                sheet.Rows.getByIndex(index).Height = op["height"]
        elif kind == "set_column_width":
            start, count = column_span(sheet, op["columns"])
            for index in range(start, start + count):
                sheet.Columns.getByIndex(index).Width = op["width"]
        elif kind == "to_values":
            # The UI command converts the cached results, which in the UI are
            # always up to date.
            document.calculate()
            controller = document.CurrentController
            controller.select(sheet.getCellRangeByName(op["range"]))
            dispatcher.executeDispatch(
                controller.Frame, ".uno:ConvertFormulaToValue", "", 0, ()
            )
        elif kind == "find_replace":
            descriptor = search_descriptor(sheet.createReplaceDescriptor(), op)
            descriptor.setReplaceString(op["replace"])
            sheet.getCellRangeByName(op["range"]).replaceAll(descriptor)
        elif kind in ("copy", "cut"):
            # The clipboard of the office, through the commands of the interface.
            controller = document.CurrentController
            controller.select(clipboard_selection(document, sheet, op["range"]))
            dispatcher.executeDispatch(
                controller.Frame,
                ".uno:Copy" if kind == "copy" else ".uno:Cut",
                "",
                0,
                (),
            )
        elif kind == "paste":
            controller = document.CurrentController
            controller.select(sheet.getCellRangeByName(op["cell"]))
            dispatcher.executeDispatch(controller.Frame, ".uno:Paste", "", 0, ())
        elif kind == "set_number_format":
            locale = Locale("en", "US", "")
            formats = document.NumberFormats
            key = formats.queryKey(op["format"], locale, False)
            if key == -1:
                key = formats.addNew(op["format"], locale)
            clipboard_range(sheet, op["range"]).NumberFormat = key
        elif kind == "set_array":
            sheet.getCellRangeByName(op["range"]).setArrayFormula(op["formula"])
        elif kind == "set_background":
            clipboard_range(sheet, op["range"]).CellBackColor = op["color"]
        elif kind == "clear":
            # VALUE | DATETIME | STRING | FORMULA: formats and notes stay.
            sheet.getCellRangeByName(op["range"]).clearContents(1 | 2 | 4 | 16)
        else:
            raise ValueError(f"unknown operation: {kind}")
    return document


def encode_number(value, formula=None):
    """A number as JSON; infinities and NaN have no JSON form, so they get their own type."""
    if math.isnan(value):
        encoded = {"t": "non_finite", "v": "nan"}
    elif math.isinf(value):
        encoded = {"t": "non_finite", "v": "inf" if value > 0 else "-inf"}
    else:
        encoded = {"t": "number", "v": value}
    if formula is not None:
        encoded["formula"] = formula
    return encoded


def encode_cell(cell):
    kind = cell.getType()
    if kind == EMPTY:
        return {"t": "empty"}
    if kind == VALUE:
        return encode_number(cell.getValue())
    if kind == TEXT:
        return {"t": "string", "v": cell.getString()}
    assert kind == FORMULA, kind
    formula = cell.getFormula()
    error = cell.getError()
    if error != 0:
        return {
            "t": "error",
            "code": error,
            "text": cell.getString(),
            "formula": formula,
        }
    if cell.FormulaResultType2 == FORMULA_RESULT_STRING:
        return {"t": "string", "v": cell.getString(), "formula": formula}
    return encode_number(cell.getValue(), formula)


def read_range(document, read):
    area = document.Sheets.getByName(read["sheet"]).getCellRangeByName(read["range"])
    address = area.RangeAddress
    rows = []
    for row in range(address.EndRow - address.StartRow + 1):
        rows.append(
            [
                encode_cell(area.getCellByPosition(col, row))
                for col in range(address.EndColumn - address.StartColumn + 1)
            ]
        )
    return {"sheet": read["sheet"], "range": read["range"], "cells": rows}


def external_links(document):
    """The names (URLs) of the documents that formulas of the workbook refer to."""
    try:
        return sorted(document.ExternalDocLinks.ElementNames)
    except Exception:
        return []


def basic_modules(document):
    """The (library, module) pairs of the Basic code the document holds; a library that cannot
    be loaded holds none."""
    found = []
    try:
        libraries = document.BasicLibraries
        names = list(libraries.ElementNames)
    except Exception:
        return found
    for library in names:
        try:
            if not libraries.isLibraryLoaded(library):
                libraries.loadLibrary(library)
            for module in libraries.getByName(library).ElementNames:
                found.append([library, module])
        except Exception:
            continue
    return sorted(found)


def named_ranges(document):
    """The names of the document: (scope sheet or None, name, content, type flags), sorted."""
    found = []

    def collect(scope, ranges):
        for name in ranges.ElementNames:
            item = ranges.getByName(name)
            found.append([scope, name, item.Content, item.Type])

    collect(None, document.NamedRanges)
    for index in range(document.Sheets.Count):
        sheet = document.Sheets.getByIndex(index)
        collect(sheet.Name, sheet.NamedRanges)
    return sorted(found, key=lambda entry: (entry[0] or "", entry[1]))


def hidden_rows(sheet):
    """The rows of the used area of the sheet that are hidden, from zero.

    A visible-cells query over one visible column returns the visible spans in one call; the
    hidden rows are their complement. Reading ``IsVisible`` row by row takes minutes on sheets
    with a million rows."""
    cursor = sheet.createCursor()
    cursor.gotoEndOfUsedArea(False)
    last = cursor.RangeAddress.EndRow
    probe = next(
        (
            column
            for column in range(cursor.RangeAddress.EndColumn + 1)
            if sheet.Columns.getByIndex(column).IsVisible
        ),
        None,
    )
    if probe is None:
        return [row for row in range(last + 1) if not sheet.Rows.getByIndex(row).IsVisible]
    spans = sorted(
        (address.StartRow, address.EndRow)
        for address in sheet.getCellRangeByPosition(probe, 0, probe, last)
        .queryVisibleCells()
        .RangeAddresses
    )
    hidden = []
    next_row = 0
    for start, end in spans:
        hidden.extend(range(next_row, start))
        next_row = max(next_row, end + 1)
    hidden.extend(range(next_row, last + 1))
    return hidden


def filtered_rows(sheet):
    """The rows of the used area of the sheet that a filter hides, from zero: a filtered row is
    one of the hidden rows."""
    return [row for row in hidden_rows(sheet) if sheet.Rows.getByIndex(row).IsFiltered]


def hidden_columns(sheet):
    """The columns of the used area of the sheet that are hidden, from zero.

    Like :func:`hidden_rows`, the complement of the visible spans of one visible row."""
    cursor = sheet.createCursor()
    cursor.gotoEndOfUsedArea(False)
    last = cursor.RangeAddress.EndColumn
    spans = sorted(
        (address.StartColumn, address.EndColumn)
        for address in sheet.getCellRangeByPosition(0, 0, last, 0)
        .queryVisibleCells()
        .RangeAddresses
    )
    if sheet.Rows.getByIndex(0).IsVisible:
        hidden = []
        next_column = 0
        for start, end in spans:
            hidden.extend(range(next_column, start))
            next_column = max(next_column, end + 1)
        hidden.extend(range(next_column, last + 1))
        return hidden
    return [
        column
        for column in range(last + 1)
        if not sheet.Columns.getByIndex(column).IsVisible
    ]


def active_sheet(document):
    """The name of the sheet the document shows, or None when it has no view."""
    controller = document.CurrentController
    return None if controller is None else controller.ActiveSheet.Name


def row_heights(sheet):
    """The height, in hundredths of a millimeter, of each row of the used area of the sheet, up
    to the first SIZED_LINES rows."""
    cursor = sheet.createCursor()
    cursor.gotoEndOfUsedArea(False)
    last = min(cursor.RangeAddress.EndRow, SIZED_LINES - 1)
    return [sheet.Rows.getByIndex(row).Height for row in range(last + 1)]


def column_widths(sheet):
    """The width, in hundredths of a millimeter, of each column of the used area of the sheet, up
    to the first SIZED_LINES columns."""
    cursor = sheet.createCursor()
    cursor.gotoEndOfUsedArea(False)
    last = min(cursor.RangeAddress.EndColumn, SIZED_LINES - 1)
    return [sheet.Columns.getByIndex(column).Width for column in range(last + 1)]


def column_letters(index):
    letters = ""
    index += 1
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def backgrounds(document):
    """The cells with a background color in the first rows and columns of every sheet."""
    found = []
    for index in range(document.Sheets.Count):
        sheet = document.Sheets.getByIndex(index)
        area = sheet.getCellRangeByPosition(
            0, 0, BACKGROUND_COLUMNS - 1, BACKGROUND_ROWS - 1
        )
        for row in range(BACKGROUND_ROWS):
            for col in range(BACKGROUND_COLUMNS):
                color = area.getCellByPosition(col, row).CellBackColor
                if color != -1:
                    found.append(
                        {
                            "sheet": sheet.Name,
                            "cell": f"{column_letters(col)}{row + 1}",
                            "color": color,
                        }
                    )
    return found


def observe(document, name, reads, with_backgrounds):
    
        return {
        "name": name,
        "active_sheet": active_sheet(document),
        "reads": [read_range(document, read) for read in reads],
        "external_links": external_links(document),
        "basic_modules": basic_modules(document),
        "named_ranges": named_ranges(document),
        "backgrounds": backgrounds(document) if with_backgrounds else [],
        "sheets": [
            {
                "name": sheet.Name,
                "visible": bool(sheet.IsVisible),
                "hidden_rows": hidden_rows(sheet),
                "filtered_rows": filtered_rows(sheet),
                "hidden_columns": hidden_columns(sheet),
                "row_heights": row_heights(sheet),
                "column_widths": column_widths(sheet),
            }
            for sheet in (
                document.Sheets.getByIndex(index)
                for index in range(document.Sheets.Count)
            )
        ],
    }


def run_case(desktop, dispatcher, case):
    """Runs a case on its document and on the second one that an add_document operation opens
    beside it. The operations that follow a use_document apply to the document it names; the
    clipboard of the office is shared by both."""
    documents = [new_document(desktop)]
    current = 0
    other_reads = []
    found = []
    try:
        populate(documents[0], case["sheets"])
        for op in case["ops"]:
            if op["op"] == "add_document":
                second = new_document(desktop)
                documents.append(second)
                populate(second, op["sheets"])
                other_reads = op["reads"]
            elif op["op"] == "use_document":
                current = op["index"]
            elif op["op"] == "find":
                found.append(found_cells(documents[current], op))
            else:
                documents[current] = apply_op(
                    desktop, documents[current], dispatcher, op
                )
        with_backgrounds = any(op["op"] == "set_background" for op in case["ops"])
        result = observe(documents[0], case["name"], case["reads"], with_backgrounds)
        result["found"] = found
        if len(documents) > 1:
            result["other"] = observe(
                documents[1], case["name"], other_reads, with_backgrounds
            )
        return result
    finally:
        # A failed close must not hide the case's own error; terminate() disposes what is left.
        for document in documents:
            with contextlib.suppress(Exception):
                document.close(True)


def main():
    cases = json.load(sys.stdin.buffer)["cases"]
    remove_lock_files(cases)
    pipe = f"sheetrs_oracle_{uuid.uuid4().hex}"
    with tempfile.TemporaryDirectory(prefix="sheetrs-oracle-") as work:
        work_dir = Path(work)
        office = start_office(work_dir, pipe)
        timed_out = threading.Event()

        def expire():
            timed_out.set()
            kill_office(office)

        watchdog = threading.Timer(RUN_TIMEOUT_SECONDS, expire)
        watchdog.daemon = True
        watchdog.start()
        try:
            context = connect(office, pipe, work_dir / "soffice.log")
            version = office_version(context)
            allow_paste_over_data(context)
            services = context.ServiceManager
            desktop = services.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            dispatcher = services.createInstanceWithContext(
                "com.sun.star.frame.DispatchHelper", context
            )
            results = []
            for case in cases:
                try:
                    results.append(run_case(desktop, dispatcher, case))
                except Exception as error:  # reported to the caller per case
                    if timed_out.is_set():
                        raise TimeoutError(
                            f"oracle exceeded {RUN_TIMEOUT_SECONDS}s"
                        ) from error
                    results.append(
                        {
                            "name": case["name"],
                            "error": f"{type(error).__name__}: {error}",
                        }
                    )
            json.dump({"office": version, "results": results}, sys.stdout)
            desktop.terminate()
        finally:
            watchdog.cancel()
            with contextlib.suppress(subprocess.TimeoutExpired):
                office.wait(timeout=SHUTDOWN_TIMEOUT_SECONDS)
            kill_office(office)
            office.wait()
            remove_lock_files(cases)


if __name__ == "__main__":
    main()
