#!/usr/bin/env python3
"""Observes how a name that is not a defined name is read as a label of a row or a column in LibreOffice.

`observe_labels.py <cases> <output>`: each line of `cases` is `name<TAB>flag<TAB>cells to read, separated by commas<TAB>`
and then each cell as `address|kind:content`, where `kind` is `n` for a number, `s` for a text and `f` for a formula
in the grammar of ODS (`of:=` is added). `flag` is `table:automatic-find-labels` of the document, or `xlsx` for a
document of XLSX, whose formulas are written as they are (the cases that use it have no separator of arguments). The sheets are
cells of one document of ODS that the office loads and calculates; each line of the output is
`name<TAB>cell<TAB>value<TAB>formula` for the cells that the case reads, with the value as the office shows it
and the formula as it holds it. A line `edit:case<TAB>step<TAB>address=content<TAB>cells to read` writes `content` in
the cell (`s:text` is a text, a number is a number, nothing clears it) after the cases are read, with no calculation
of everything unless a last field says `all`, and its output lines are those of the `step`.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"


def column_number(letters):
    number = 0
    for letter in letters:
        number = number * 26 + ord(letter) - 64
    return number


def cell_xml(kind, content):
    if kind == "n":
        return f'<table:table-cell office:value-type="float" office:value="{content}"/>'
    if kind == "s":
        return f'<table:table-cell office:value-type="string"><text:p>{escape(content)}</text:p></table:table-cell>'
    return f'<table:table-cell table:formula="of:={escape(content, {chr(34): "&quot;"})}"/>'


def sheet_xml(name, flag, cells):
    placed = {}
    for address, spec_text in cells:
        letters = "".join(c for c in address if c.isalpha())
        kind, content = spec_text.split(":", 1)
        placed[(int(address[len(letters):]), column_number(letters))] = cell_xml(kind, content)
    rows, previous_row = "", 0
    for row in sorted({row for row, _ in placed}):
        if row - previous_row > 1:
            rows += f'<table:table-row table:number-rows-repeated="{row - previous_row - 1}"><table:table-cell/></table:table-row>'
        cells_xml, previous_column = "", 0
        for column in sorted(c for r, c in placed if r == row):
            if column - previous_column > 1:
                cells_xml += f'<table:table-cell table:number-columns-repeated="{column - previous_column - 1}"/>'
            cells_xml += placed[(row, column)]
            previous_column = column
        rows += f"<table:table-row>{cells_xml}</table:table-row>"
        previous_row = row
    return f'<table:table table:name="{name}">{rows}</table:table>'


def xlsx_package(path, cases):
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    names, overrides, relations = "", "", ""
    with zipfile.ZipFile(path, "w") as z:
        for index, (name, _, cells, _) in enumerate(cases, start=1):
            rows = {}
            for address, spec_text in cells:
                letters = "".join(c for c in address if c.isalpha())
                kind, content = spec_text.split(":", 1)
                if kind == "n":
                    xml = f'<c r="{address}"><v>{content}</v></c>'
                elif kind == "s":
                    xml = f'<c r="{address}" t="inlineStr"><is><t>{escape(content)}</t></is></c>'
                else:
                    xml = f'<c r="{address}"><f>{escape(content)}</f></c>'
                rows.setdefault(int(address[len(letters):]), []).append((column_number(letters), xml))
            body = "".join(
                f'<row r="{row}">{"".join(xml for _, xml in sorted(found))}</row>' for row, found in sorted(rows.items())
            )
            z.writestr(f"xl/worksheets/sheet{index}.xml", f'<?xml version="1.0"?><worksheet xmlns="{main}"><sheetData>{body}</sheetData></worksheet>')
            names += f'<sheet name="{name}" sheetId="{index}" r:id="rId{index}"/>'
            overrides += f'<Override PartName="/xl/worksheets/sheet{index}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            relations += f'<Relationship Id="rId{index}" Type="{rels}/worksheet" Target="worksheets/sheet{index}.xml"/>'
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            f"{overrides}</Types>",
        )
        z.writestr(
            "_rels/.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rels}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relations}</Relationships>',
        )
        z.writestr("xl/workbook.xml", f'<?xml version="1.0"?><workbook xmlns="{main}" xmlns:r="{rels}"><sheets>{names}</sheets></workbook>')


def package(path, cases):
    if cases[0][1] == "xlsx":
        xlsx_package(path, cases)
        return
    sheets = "".join(sheet_xml(name, flag, cells) for name, flag, cells, _ in cases)
    flags = {flag for _, flag, _, _ in cases}
    assert len(flags) == 1, "one document has one flag"
    flag = flags.pop()
    content = (
        f'<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="{OFFICE}" xmlns:table="{TABLE}" '
        f'xmlns:text="{TEXT}" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"><office:body>'
        f'<office:spreadsheet><table:calculation-settings table:automatic-find-labels="{flag}"/>{sheets}'
        "</office:spreadsheet></office:body></office:document-content>"
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr(
            "META-INF/manifest.xml",
            '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">'
            '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
            '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>',
        )
        z.writestr("content.xml", content)


def main():
    cases_path, output = sys.argv[1:3]
    cases, edits = [], []
    for line in config.read_lines(cases_path):
        name, flag, reads, *cells = line.split("\t")
        if name.startswith("edit:"):
            edits.append((name[5:], flag, reads, cells[0].split(","), cells[1] if cells[1:] else ""))
            continue
        cases.append((name, flag, [tuple(cell.split("|", 1)) for cell in cells], reads.split(",")))
    work = Path(tempfile.mkdtemp(prefix="labels_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for flag in sorted({flag for _, flag, _, _ in cases}):
                chosen = [(n, f, cells, reads) for n, f, cells, reads in cases if f == flag]
                book = work / f"book_{flag}.{'xlsx' if flag == 'xlsx' else 'ods'}"
                package(book, [(n, f, cells, reads) for n, f, cells, reads in chosen])
                document = desktop.loadComponentFromURL(book.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                document.calculateAll()
                for name, _, _, reads in chosen:
                    sheet = document.Sheets.getByName(name)
                    for address in reads:
                        cell = sheet.getCellRangeByName(address)
                        out.write(f"{name}\t{address}\t{cell.getString()}\t{cell.getFormula()}\n")
                for case, step, edit, reads, calculation in edits:
                    if not any(n == case and f == flag for n, f, _, _ in chosen):
                        continue
                    sheet = document.Sheets.getByName(case)
                    address, content = edit.split("=", 1)
                    cell = sheet.getCellRangeByName(address)
                    if content.startswith("s:"):
                        cell.setString(content[2:])
                    elif content:
                        cell.setValue(float(content))
                    else:
                        cell.clearContents(1 | 2 | 4 | 16)
                    if calculation == "all":
                        document.calculateAll()
                    for address in reads:
                        cell = sheet.getCellRangeByName(address)
                        out.write(f"{step}\t{address}\t{cell.getString()}\t{cell.getFormula()}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
