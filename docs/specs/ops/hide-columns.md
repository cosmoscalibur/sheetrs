# Hide and Show Columns

`Operation::Hide` and `Operation::Show` of `sheetrs-ops`, given references to columns, hide and show columns of a
sheet, each run as its first column (from zero) and how many follow. The columns stay in the
sheet. Observed through `sheetrs-testkit` with LibreOffice 26.8 (`IsVisible` of the columns).

The model keeps the hidden state and the width of the columns of every sheet, whatever its
format, as [row and column attributes](../model/lines.md).

## Observations

| Behaviour | Test |
| --- | --- |
| The columns that Hide Columns hides and Show Columns shows are those the oracle hides and shows, runs that overlap included; showing columns that are not hidden changes nothing. | `hidden_columns_follow_columns` in `sheetrs-ops` (oracle) and `showing_visible_columns_changes_nothing` in `sheetrs-ops` |
| A hidden column moves with the columns that an insertion or a deletion moves; a column inserted at a hidden column, or inside a run of them, is hidden, one inserted after the run is shown, and a deletion that cuts a run keeps what is left of it hidden. | `hidden_columns_follow_columns` in `sheetrs-ops` (oracle) and `hidden_columns_follow_insertions_deletions` in `sheetrs-ops` |
| A hidden column changes no result of `SUBTOTAL`, with the codes that skip hidden rows or not, of `AGGREGATE` or of `COLUMNS`; the oracle and the model give the same results. | `hidden_columns_leave_results_unchanged` in `sheetrs-ops` (oracle) |
| Hiding a column marks no formula to calculate: a calculation of the stale formulas leaves the results as they were, and only a calculation of every formula gives `CELL("width")` of a hidden column as 0. In the model the operation changes no cell, formula or mark. | `hiding_column_dirties_no_formula` in `sheetrs-ops` (oracle) and `hiding_columns_changes_no_formula_or_mark` in `sheetrs-ops` |
| `CELL("width")` of a hidden column is 0, and that of a column with a width of its own is its width in whole twips divided by the digit of the font of the default cell style of the document, rounded down (2258 hundredths of a millimeter in Liberation Sans 10 is 11). | `cell_width_follows_the_columns` in `sheetrs-formula`, over the widths set every third hundredth of a millimeter from 3 to 12000, as the office keeps them, in two fonts that `observe_cell_width.py` saw in the oracle (`cell_width_observations.tsv`) |
| A column without a width of its own has the default width of its sheet (`SheetView::default_column_width`, see [row and column attributes](../model/lines.md)), and `CELL("width")` gives it as it gives a width of its own: 8 for an XLSX sheet without `<sheetFormatPr>` (1700 hundredths of a millimeter in a package without a styles part), 8 with `defaultRowHeight` only (1732), 10 with `baseColWidth="10"` (2133), 15 with `defaultColWidth="15"` (3000), and 11 for a sheet of ODS and for a new document (2258). The digit that `CELL` divides by is that of the font of the default cell style: the first font of an XLSX styles part that names the style `Normal`, else that of Liberation Sans 10 (111), whatever font the part names (with Liberation Sans 12 and no `Normal`, `defaultColWidth="60"` is 14076 hundredths and 71). | `columns_without_a_width_have_the_default_width_of_their_sheet` in `sheetrs-ops`, over the cases of `default_width_observations.tsv` that `observe_default_width.py` saw in the oracle (XLSX with each `<sheetFormatPr>` and four styles parts, ODS and a new document) |
| The bench of formulas (`workbook_observations.tsv`), an XLSX sheet without `<sheetFormatPr>` and without a styles part, gives 8 for `CELL("width")` of a column without a width of its own in the container of the oracle, as the same sheet opened alone does, with the formulas calculated on load or by a calculation of every formula. | `workbook_euro_and_color_functions_give_the_values_of_the_oracle` in `sheetrs-formula`, whose sheet has the default width that the reader of XLSX gives such a sheet (`ORACLE_COLUMN_WIDTH` of `sheetrs-testkit`) |
| A hidden column keeps the width and the other attributes it had; the columns that had no attributes get the hidden state alone, and showing a column that only had that leaves it without attributes, so the runs that touch and say the same are one again. | `hiding_keeps_widths_showing_rejoins` in `sheetrs-ops` |
| The columns can be hidden and shown in a workbook built in memory, read from ODS or read from XLSX, and they are written and read again by both formats; no operation on columns is refused for lack of a part to keep them. | `columns_are_hidden_and_shown_in_any_workbook` and `hidden_columns_survive_writing_and_reading_again` in `sheetrs-ops` |
| The columns that hiding hides are those that the oracle has hidden after the file is written as ODS or XLSX and opened, and the widths that were set stay (see [row and column attributes](../model/lines.md)). | `hidden_lines_and_sizes_after_operations_are_those_of_the_oracle` in `sheetrs-ops` (oracle) |
| A column hidden with no attributes of its own has the standard width when the file is opened: the XLSX writer gives it `width="11.53"` and the ODS writer the default width of `LibreOffice`, and the oracle shows it again with the width it has after hiding and showing it in its own document (2258 hundredths of a millimeter). | `hidden_lines_and_sizes_after_operations_are_those_of_the_oracle` in `sheetrs-ops` (oracle), which compares the width of every column |
| A run that goes past the last column is `Error::SpanBeyondSheet` and a sheet that is not there is `Error::NoSuchSheet`; the error leaves the workbook as it was. | `outside_sheet_columns_refused` in `sheetrs-ops` |
| A deletion that removes every column of a run removes the run. | `hidden_columns_follow_insertions_deletions` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| What the readers do with columns that overlap or are not readable, and the other defects of the widths and the units, are listed in [row and column attributes](../model/lines.md). | operations | See there. |
