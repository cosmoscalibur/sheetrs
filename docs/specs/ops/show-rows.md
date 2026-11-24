# Hide and Show Rows

`Operation::Hide` and `Operation::Show` of `sheetrs-ops`, given references to rows, hide rows and undo it. The hidden
state, by hand or by a filter, is kept in the [row and column attributes](../model/lines.md) of
every format, and the formulas that leave hidden rows out of what they add up read it from there
([aggregates](../formulas/values.md#aggregates-and-random-numbers)).

## Observations

| Behaviour | Test |
| --- | --- |
| Show Rows shows the rows of the runs that were hidden and leaves the others as they were, in the rows the oracle shows. | `showing_rows_undoes_hiding_them` in `sheetrs-ops` (oracle) and `showing_rows_keeps_visible_rows` in `sheetrs-ops` |
| The rows that hiding and showing leave hidden are the ones that the oracle has hidden after the workbook, built in memory, read from ODS or read from XLSX, is written as ODS or XLSX and opened, and the heights of the rows stay. | `hidden_lines_sizes_after_operations` in `sheetrs-ops` (oracle) |
| Hiding or showing rows past the last row is `Error::SpanBeyondSheet`, and nothing changes. | `outside_sheet_rows_refused` in `sheetrs-ops` |
| Hiding or showing rows changes what the ODS writer writes: the workbook no longer has the fingerprint it was read with. | `hiding_lines_changes_ods_output` in `sheetrs-ops` |
| `SUBTOTAL` with the codes 101 to 111 and `AGGREGATE` with the options 1, 3, 5 and 7 leave out the rows hidden by hand, and the codes 1 to 11 and the options 0, 2, 4 and 6 do not, for every function of `AGGREGATE` (the ones with a position too); the results are the oracle's after the rows of three sheets are hidden, for references of one piece, of several, of a range of sheets and of the cells that hold `SUBTOTAL` or `AGGREGATE`. | `subtotal_aggregate_skip_hidden_rows` in `sheetrs-ops` (oracle) and `hidden_rows.rs` in `sheetrs-formula` |
| A row that a filter hides is filtered, and not hidden by hand: Show Rows shows it and it is no longer filtered, Hide Rows leaves it as the filter has it, and hiding a row that is shown hides it by hand; a stretch of rows hidden by hand beside filtered rows keeps its own state in the model. The rows hidden by hand and filtered after those operations are the oracle's, also when rows are added before and inside filtered rows and when rows are deleted. | `filtered_rows_leave_subtotal_aggregate` in `sheetrs-ops` (oracle) |
| `SUBTOTAL` with the codes 1 to 11 and 101 to 111 and `AGGREGATE` with the options 1, 3, 5 and 7 leave out the filtered rows, the codes 1 to 11 count the rows hidden by hand, and the options 0, 2, 4 and 6 count both kinds; the results are the oracle's with rows filtered and rows hidden by hand together, and after the rows are shown, hidden, added and deleted. | `filtered_rows_leave_subtotal_aggregate` in `sheetrs-ops` (oracle), `filter_hides_subtotal_codes` and `filter_hides_aggregate_options` in `sheetrs-formula` |
| Hiding or showing rows marks as stale the formulas that call `SUBTOTAL` with a code from 101 to 111 or `AGGREGATE` with an option 1, 3, 5 or 7, whichever the sheet, and the formulas that read them, directly or through others; a code or an option that is not a number written in the call counts as one of these. No other formula is marked, and an operation that leaves the hidden rows as they were marks none. Showing filtered rows marks, in the same way, the formulas that call `SUBTOTAL` with a code from 1 to 11 or from 101 to 111 or `AGGREGATE` with an option 1, 3, 5 or 7, and the formulas that read them; hiding a filtered row by hand marks none, and hiding rows by hand does not mark the `SUBTOTAL` with a code from 1 to 11. | `hiding_rows_marks_only_dependent_formulas`, `hiding_marks_other_sheet_hidden_aware_formula` and `showing_filtered_row_marks_dependents` in `sheetrs-ops`, and `hidden_rows_dependency` and `filtered_rows_dependency` in `sheetrs-formula` |
| A calculation of the stale formulas after hiding and after showing rows, filtered ones included, gives what the oracle gives after its calculation of the formulas it has to calculate again (`calculate`), readers of the formulas that depend on the hidden rows included, and what a calculation of every formula gives. | `hiding_rows_recalculates_same_formulas` and `showing_filtered_row_recalculates` in `sheetrs-ops` (oracle) and `hiding_rows_marks_only_dependent_formulas` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| Hiding or showing rows marks every formula that depends on the hidden rows, in every sheet, also those whose references do not reach the rows that changed; their results do not change. | M7 | Telling which formulas read the rows that changed needs the links of the graph as intervals of rows, which the vectorized core keeps. |
| A formula whose text is not read is not marked when rows are hidden or shown. | M4 | The formulas that are not read are those of the closure of the private books (see [recalculation](../formulas/recalculation.md)). |
