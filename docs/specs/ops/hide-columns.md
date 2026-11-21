# Hide and Show Columns

`Operation::HideColumns` and `Operation::ShowColumns` of `sheetrs-ops` hide and show columns of a
sheet, each run as its first column (from zero) and how many follow. The columns stay in the
sheet. Observed through `sheetrs-testkit` with LibreOffice 26.8 (`IsVisible` of the columns).

The model keeps the hidden state and the width of the columns of every sheet, whatever its
format, as [row and column attributes](../model/lines.md).

## Observations

| Behaviour | Test |
| --- | --- |
| The columns that Hide Columns hides and Show Columns shows are those the oracle hides and shows, runs that overlap included; showing columns that are not hidden changes nothing. | `hidden_and_shown_columns_are_those_of_the_oracle_and_move_with_the_columns` in `sheetrs-ops` (oracle) and `showing_columns_that_are_not_hidden_changes_nothing` in `sheetrs-ops` |
| A hidden column moves with the columns that an insertion or a deletion moves; a column inserted at a hidden column, or inside a run of them, is hidden, one inserted after the run is shown, and a deletion that cuts a run keeps what is left of it hidden. | `hidden_and_shown_columns_are_those_of_the_oracle_and_move_with_the_columns` in `sheetrs-ops` (oracle) and `hidden_columns_move_and_grow_with_insertions_and_deletions` in `sheetrs-ops` |
| A hidden column changes no result of `SUBTOTAL`, with the codes that skip hidden rows or not, of `AGGREGATE` or of `COLUMNS`; the oracle and the model give the same results. | `hidden_columns_change_no_result_of_the_formulas_that_skip_hidden_rows` in `sheetrs-ops` (oracle) |
| Hiding a column marks no formula to calculate: a calculation of the stale formulas leaves the results as they were, and only a calculation of every formula gives `CELL("width")` of a hidden column as 0. In the model the operation changes no cell, formula or mark. | `hiding_a_column_dirties_no_formula_and_a_hard_calculation_reads_its_width_as_zero` in `sheetrs-ops` (oracle) and `hiding_columns_changes_no_cell_formula_or_calculation_mark_of_the_workbook` in `sheetrs-ops` |
| A hidden column keeps the width and the other attributes it had; the columns that had no attributes get the hidden state alone, and showing a column that only had that leaves it without attributes, so the runs that touch and say the same are one again. | `hiding_keeps_the_width_of_the_columns_and_showing_joins_the_pieces_again` in `sheetrs-ops` |
| The columns can be hidden and shown in a workbook built in memory, read from ODS or read from XLSX, and they are written and read again by both formats; no operation on columns is refused for lack of a part to keep them. | `columns_are_hidden_and_shown_in_a_workbook_of_any_origin` and `hidden_columns_are_written_and_read_again_by_both_formats` in `sheetrs-ops` |
| The columns that hiding hides are those that the oracle has hidden after the file is written as ODS or XLSX and opened, and the widths that were set stay (see [row and column attributes](../model/lines.md)). | `hidden_rows_and_columns_and_their_sizes_written_after_the_operations_are_as_the_oracle_has_them` in `sheetrs-ops` (oracle) |
| A run that goes past the last column is `Error::SpanBeyondSheet` and a sheet that is not there is `Error::NoSuchSheet`; the error leaves the workbook as it was. | `columns_out_of_the_sheet_or_of_a_sheet_that_is_not_there_are_refused_and_change_nothing` in `sheetrs-ops` |
| A deletion that removes every column of a run removes the run. | `hidden_columns_move_and_grow_with_insertions_and_deletions` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A column that is hidden with no attributes of its own has no width in the model: the XLSX writer gives it the `defaultColWidth` of the sheet and the ODS writer the default width of `LibreOffice`; the oracle keeps the width the column had, and only the widths that were set are compared. | M3 | The bench has no case that reads the width of a column that nobody set. |
| `CELL("width")` gives 9 for every column in the model, and 0 for a hidden one in the oracle after a calculation of every formula. | M3 | The calculation engine has no widths of columns. |
| What the readers do with columns that overlap or are not readable, and the other defects of the widths and the units, are listed in [row and column attributes](../model/lines.md). | M3 | See there. |
