# XLSX writing

How `LibreOffice` 26.8 writes a workbook.

## Observations

| Behaviour | Test |
| --- | --- |
| XLSX export writes formula results with 15 significant digits: `=0.1+0.2` is stored as `0.3`. | `saved_workbook_reads_back` in `sheetrs-xlsx` |
| A sheet that is very hidden is written as hidden, by `LibreOffice` as well, in XLSX and in ODS. | `very_hidden_sheets_saved_hidden` in `sheetrs-xlsx` |
| Only the first cell of an array formula is written as a formula, with the `ref` of its area; the other cells hold no formula of their own. | `array_first_cell_only_formula` in `sheetrs-xlsx` |
| The formulas of a workbook read from ODS are written as the oracle saves them. | `ods_formulas_written_xlsx` in `sheetrs-xlsx` |
| Numbers are stored with 15 significant digits taken from the shortest decimal that reads back as the number, rounded half up at the sixteenth digit; in full from `1E-4` up to `1E+17` (the 16 integer digits of a number from `1E+15` are not rounded), and as `1.5E+017` or `1E-005` outside. | `stored_numbers_match` in `sheetrs-xlsx` |
| The `<cols>` and the attributes of the rows that the writer writes for a workbook of any origin load with the hidden rows and columns and the sizes that the oracle has. | `hidden_lines_sizes_after_operations` in `sheetrs-ops` (oracle) |
| A row hidden by hand and a filtered row are written as `hidden="1"`; the oracle loads the hidden rows inside the `ref` of the `<autoFilter>` of a package that has one as filtered and the others as hidden by hand (see [row and column attributes](../../model/lines.md)). | `written_files_filtered_rows` and `filtered_package_written_after_operations` in `sheetrs-ops` (oracle) |
| `LibreOffice` loads what the writer produces as the reader reads it: numbers, text with escapes and control characters, booleans, errors and formulas. | `written_workbooks_load` in `sheetrs-xlsx` |
| The error of a reference that a formula holds with the name of a sheet (`S1!#REF!+1`) is written as `#REF!` without it, as `LibreOffice` writes it, and the `#ref!` of a name that is not found stays as it is. | `reference_errors_read_and_written_as_libreoffice` in `sheetrs-xlsx` |
| A cached error that only `LibreOffice` has a code for is written as it writes it: the add-in that is not found (`#ADDIN?`) as `#NAME?`; the codes 517, 518, 523, 533, 536 and 539 as `#N/A`; the others (502, 504, 511, 522, `#SPILL!`) as `#VALUE!`. | `error_codes_written_as_libreoffice` in `sheetrs-xlsx` (oracle) |

The package that the writer builds for a workbook that was not read from XLSX (built in memory or read from ODS or CSV) has Calibri 11 as its default font, whose digit is 111 twips, the same as Arial 10, the default font of a workbook of `LibreOffice`; the widths that go through the writer are the ones `LibreOffice` reads back to the hundredth of a millimeter and writes with the same text (see [row and column attributes](../../model/lines.md)).

The attributes of a row are written again from the model in this order: `ht`, `customHeight`, `hidden`, then the rest as it was read; they are no longer copied byte for byte.

What the writer keeps from the package a workbook was read from is in [opaque content](../../model/opaque.md).

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| Number formats and styles of workbooks that were not read from an XLSX package are not written: the minimal package has one default style. | Not scheduled: needs a decision. | The model holds no styles; they only travel as opaque content. |
| A formula that `LibreOffice` calculates again when it loads is written with the result the workbook holds, which is the cached one: `LibreOffice` writes the one it calculated, which differs from the cached one in the last digit in a small share of the cells of the private sets, and so do the cells that depend on them, directly or not, which `LibreOffice` calculates again too. | M4 | `sheetrs_calc::recalculate` calculates it before the workbook is written; the rounds of the closure compare what the writers write with what the oracle writes. |
