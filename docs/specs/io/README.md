# Input and output

Pages here describe behaviour common to several formats; the lexical rules they share are in
`sheetrs-io`. Behaviour of one format is in its folder: [`xlsx/`](xlsx/), [`ods/`](ods/) and
[`csv/`](csv/).

Whatever two formats read differently stays in each folder: the same text is a number in one
format and not in another, and a year before 1 counts differently in each.

## Profile

Opening an XLSX book of production and saving it as XLSX and as ODS, against the office doing the same through
UNO, on the two books of `dump` of `scripts/bench-production.sh`. `open_save` (`crates/sheetrs-ops/examples/open_save.rs`)
times `read`, `write_xlsx` and `write_ods` of one process; `open_save_uno.py` (`crates/sheetrs-testkit/oracle`) times
`loadComponentFromURL` and `storeToURL` with the filters `Calc MS Excel 2007 XML` and `calc8` in a headless
LibreOffice 26.8. The peak of a phase is the high-water mark of the resident set, reset before the phase, so it holds
the workbook read or the document loaded; the office's is `soffice.bin` plus the script. Least time of three runs of
sheetrs and two of the office, greatest peak, one machine, in the container of the project (2 CPUs, 4 GiB):

| Book | Read | Office load | Ratio | Write XLSX | Office store XLSX | Ratio | Write ODS | Office store ODS | Ratio | Peak | Office peak | Ratio |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `PT2026` | 2.41 s | 8.34 s | 0.29 | 2.00 s | 11.52 s | 0.17 | 4.28 s | 8.58 s | 0.50 | 130 MiB | 1951 MiB | 0.07 |
| `TC2025` | 3.30 s | 10.61 s | 0.31 | 2.48 s | 15.97 s | 0.16 | 6.16 s | 11.92 s | 0.52 | 188 MiB | 2609 MiB | 0.07 |

Writing ODS takes sheetrs about twice what writing XLSX takes, and is the phase nearest to the office's.

## Decision: defects that need a file from Excel

The maintainer decided on 2026-12-06 that the defects whose only source is a file written by Excel (the conditional
formats of `x14`, XLM macro sheets, protected or signed VBA projects) stay open for version 0.5.0: LibreOffice writes
none of them, and a part written by hand would measure the writer of the test. They are the rows of
[XLSX data for the linter](xlsx/lint-data.md#open-defects) and [XLSX macros](xlsx/macros.md#open-defects) that link
here.

## Decision: the remaining defects of the readers and writers

The maintainer decided on 2026-12-06 that the readers, writers and the model close with their remaining open defects as defects of version 0.5.0: each is
a row with the layer and the version (`XLSX reader (0.5.0)`, `ODS writer (0.5.0)`, `CSV writer (0.5.0)`, `model (0.5.0)`) and what it depends on in the page that owns it.

## Open defects of version 0.5.0

The open defects of version 0.5.0 are the rows of the readers, the writers and the model with the version `(0.5.0)` in the tables of open defects of these pages:

- Files that only Excel writes: [XLSX data for the linter](xlsx/lint-data.md#open-defects) and
  [XLSX macros](xlsx/macros.md#open-defects).
- Styles and content that travels opaque: [opaque content](../model/opaque.md#open-defects),
  [data for the linter](../model/lint-data.md#open-defects), [XLSX number formats](xlsx/styles.md#open-defects),
  [XLSX writing](xlsx/write.md#open-defects), [ODS number formats](ods/styles.md#open-defects) and
  [row and column attributes](../model/lines.md#open-defects).
- Forms of a file not yet compared with the oracle: [XLSX cell placement](xlsx/cells.md#open-defects),
  [XLSX external links](xlsx/external-links.md#open-defects), [XLSX macros](xlsx/macros.md#open-defects),
  [ODS data for the linter](ods/lint-data.md#open-defects), [ODS values](ods/values.md#open-defects),
  [ODS workbook](ods/workbook.md#open-defects) and [validation](../model/validation.md#open-defects).
- Macros: [ODS macros](ods/macros.md#open-defects) and [the inventory](../model/inventory.md#open-defects).
- Delimited text: [CSV writing](csv/write.md#open-defects).

The decisions in force for the readers, writers and model:

- [Defects that need a file from Excel](#decision-defects-that-need-a-file-from-excel) and
  [the remaining defects of the readers and writers](#decision-the-remaining-defects-of-the-readers-and-writers).
- [The inventory of ODS scripts](ods/macros.md#decision-the-inventory-of-scripts).
- [The options of the CSV export](csv/write.md#decision-the-options-of-the-export) and
  [29 February 1900 in delimited text](csv/dates.md#decision-29-february-1900).
- [A silent failure is an explicit error](../model/storage.md#decision-a-silent-failure-is-an-explicit-error).
- [The deliberate differences of sheets](../ops/sheets.md#deliberate-differences), among them the sheet name that XLSX
  cannot hold.

- [Localization](../model/l10n.md#where-a-locale-comes-from): the file fixes no locale of the calculation (measured in
  [the file or the settings](../model/l10n-office.md)); the locale is a parameter of the compiler and `en_US` without it.
  What is left open for 0.5.0 is the names of the functions in other languages and the mark of an `en-US` data style, both in
  the [open defects of localization](../model/l10n.md#open-defects).
- [Macro code](xlsx/macros.md): `Workbook::macro_code` is the code as LibreOffice gives it and `Workbook::macro_stored_code` the one
  stored, which the checks of VBA read.

Waiting for a decision of the maintainer: the [macro warning](../model/inventory.md#macro-warning-state-and-options) and how
the command line takes the [options of the CSV export](csv/write.md#open-defects).
