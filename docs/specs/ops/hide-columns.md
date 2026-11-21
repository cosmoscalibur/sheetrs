# Hide and Show Columns

`Operation::HideColumns` and `Operation::ShowColumns` of `sheetrs-ops` hide and show columns of a
sheet, each run as its first column (from zero) and how many follow. The columns stay in the
sheet. Observed through `sheetrs-testkit` with LibreOffice 26.8 (`IsVisible` of the columns).

The model keeps the columns of an XLSX sheet in the `<cols>` element of the part around its cells,
which it carries without reading.

## Observations

| Behaviour | Test |
| --- | --- |
| The columns that Hide Columns hides and Show Columns shows are those the oracle hides and shows, runs that overlap included; showing columns that are not hidden changes nothing. | `hidden_and_shown_columns_are_those_of_the_oracle_and_move_with_the_columns` in `sheetrs-ops` (oracle) and `showing_columns_that_are_not_hidden_changes_nothing` in `sheetrs-ops` |
| A hidden column moves with the columns that an insertion or a deletion moves; a column inserted at a hidden column, or inside a run of them, is hidden, one inserted after the run is shown, and a deletion that cuts a run keeps what is left of it hidden. | `hidden_and_shown_columns_are_those_of_the_oracle_and_move_with_the_columns` in `sheetrs-ops` (oracle) and `hidden_columns_move_and_grow_with_insertions_and_deletions` in `sheetrs-ops` |
| A hidden column changes no result of `SUBTOTAL`, with the codes that skip hidden rows or not, of `AGGREGATE` or of `COLUMNS`; the oracle and the model give the same results. | `hidden_columns_change_no_result_of_the_formulas_that_skip_hidden_rows` in `sheetrs-ops` (oracle) |
| Hiding a column marks no formula to calculate: a calculation of the stale formulas leaves the results as they were, and only a calculation of every formula gives `CELL("width")` of a hidden column as 0. In the model the operation changes no cell, formula or mark. | `hiding_a_column_dirties_no_formula_and_a_hard_calculation_reads_its_width_as_zero` in `sheetrs-ops` (oracle) and `hiding_columns_changes_no_cell_formula_or_calculation_mark_of_the_workbook` in `sheetrs-ops` |
| The elements `<col>` are split where a run cuts them and keep their width, style and other attributes; the columns that no element covers get one with the default width of the sheet and `hidden="1"`; elements that touch and have the same attributes become one, so showing what was hidden joins the pieces again. | `an_element_is_split_where_the_range_cuts_it_and_keeps_its_attributes`, `showing_the_columns_that_were_hidden_joins_the_pieces_again` and `hidden_columns_that_touch_and_say_the_same_become_one_element` in `sheetrs-ops`, and `hiding_keeps_the_width_and_style_of_the_columns_and_the_default_width_of_the_sheet` in `sheetrs-ops` |
| The `<cols>` that hiding writes is kept in the part of the sheet that the XLSX writer writes out. | `hidden_columns_are_written_to_the_cols_of_the_sheet_and_shown_again` in `sheetrs-ops` |
| A run that goes past the last column is `Error::OutOfRange` and a sheet that is not there is `Error::NoSuchSheet`; the error leaves the workbook as it was. | `columns_out_of_the_sheet_or_of_a_sheet_that_is_not_there_are_refused_and_change_nothing` in `sheetrs-ops` |
| A `<cols>` whose columns are all deleted is dropped. | `the_cols_whose_columns_are_all_deleted_go` in `sheetrs-ops` |
| Hiding columns of a sheet without the part around its cells is `Error::ColumnsNotKept`, and showing them does nothing. | `a_sheet_without_the_part_around_its_cells_cannot_hide_columns_but_shows_nothing` in `sheetrs-ops` |
| A `<col>` whose `min` or `max` is out of the sheet or reversed is not readable and is `Error::ColumnsNotKept`; an element inside another leaves no overlapping gap. | `a_col_out_of_the_sheet_is_not_readable` and `a_col_inside_another_leaves_no_gap_that_overlaps` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| In ODS the writer writes no `table:table-column`, so columns hidden or shown there are not written, and their widths are not either. | M3 | The writer of ODS reaches parity in M3. |
| Hiding columns of a sheet without the part around its cells (built in memory, read from ODS or CSV, or made by `DuplicateSheet`), or whose `<cols>` has an element that cannot be read (no `min` or `max` that are numbers inside the sheet, or an attribute not quoted with `"`), is `Error::ColumnsNotKept`; showing columns of a sheet without the part does nothing. | M3 | The model keeps the attributes of columns only in the XLSX text; a model of columns for every format comes with the writer of ODS. |
| A column that is hidden with no element `<col>` of its own is given the `defaultColWidth` of the sheet, or 8.43 without one; the oracle keeps the width the column had, and no test compares widths. | M3 | The bench has no case that reads widths. |
| `CELL("width")` gives 9 for every column in the model, and 0 for a hidden one in the oracle after a calculation of every formula. | M3 | The calculation engine has no widths of columns. |
| Only the first `<cols>` of the head is read, and a head that is not text in UTF-8 is `Error::ColumnsNotKept`. | M3 | The schema allows one `<cols>`; no case loads more. |
| Elements `<col>` that overlap, which the schema does not allow, are split and joined as if they did not; the oracle was not compared on them. | M3 | The bench has no case that loads overlapping columns. |
