# XLSX writing

How `LibreOffice` 26.8 writes a workbook.

## Observations

| Behaviour | Test |
| --- | --- |
| XLSX export writes formula results with 15 significant digits: `=0.1+0.2` is stored as `0.3`. | `a_saved_workbook_reads_back_over_xlsx` in `sheetrs-xlsx` |
| A sheet that is very hidden is written as hidden, by `LibreOffice` as well, in XLSX and in ODS. | `very_hidden_sheets_are_saved_as_hidden_over_xlsx` in `sheetrs-xlsx` |
| Only the first cell of an array formula is written as a formula, with the `ref` of its area; the other cells hold no formula of their own. | `only_the_first_cell_of_an_array_is_written_as_a_formula_over_xlsx` in `sheetrs-xlsx` |
| The formulas of a workbook read from ODS are written as the oracle saves them. | `formulas_read_from_ods_are_written_to_xlsx_as_the_oracle_saved_them` in `sheetrs-xlsx` |
| Numbers are stored with 15 significant digits taken from the shortest decimal that reads back as the number, rounded half up at the sixteenth digit; in full from `1E-4` up to `1E+17` (the 16 integer digits of a number from `1E+15` are not rounded), and as `1.5E+017` or `1E-005` outside. | `stored_numbers_are_those_of_the_oracle_over_xlsx` in `sheetrs-xlsx` |
| The `<cols>` and the attributes of the rows that the writer writes for a workbook of any origin load with the hidden rows and columns and the sizes that the oracle has. | `hidden_rows_and_columns_and_their_sizes_written_after_the_operations_are_as_the_oracle_has_them` in `sheetrs-ops` (oracle) |
| `LibreOffice` loads what the writer produces as the reader reads it: numbers, text with escapes and control characters, booleans, errors and formulas. | `written_workbooks_load_as_they_read_over_xlsx` in `sheetrs-xlsx` |

The package that the writer builds for a workbook that was not read from XLSX (built in memory or read from ODS or CSV) has Calibri 11 as its default font, where it had Arial 10: the digit that the width of a column counts is that of the font (see [row and column attributes](../../model/lines.md)), and with Calibri 11 the widths that go through the writer are the ones `LibreOffice` reads back to the hundredth of a millimeter. Every such package differs from the one the writer wrote before in `xl/styles.xml`.

The attributes of a row are written again from the model in this order: `ht`, `customHeight`, `hidden`, then the rest as it was read; they are no longer copied byte for byte.

What the writer keeps from the package a workbook was read from is in [opaque content](../../model/opaque.md).

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| Number formats and styles of workbooks that were not read from an XLSX package are not written: the minimal package has one default style. | Not scheduled: needs a decision. | The model holds no styles; they only travel as opaque content. |
| A formula that `LibreOffice` calculates again when it loads is written with the result the workbook holds, which is the cached one: `LibreOffice` writes the one it calculated, which differs from the cached one in the last digit in a small share of the cells of the private sets, and so do the cells that depend on them, directly or not, which `LibreOffice` calculates again too. | M4 | `sheetrs_calc::recalculate` calculates it before the workbook is written; the rounds of the closure compare what the writers write with what the oracle writes. |
