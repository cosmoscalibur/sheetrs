# Hide and Show Rows

`Operation::HideRows` and `Operation::ShowRows` of `sheetrs-ops` hide rows and undo it. The hidden
state is kept in the [row and column attributes](../model/lines.md) of every format, and the
formulas that leave hidden rows out of what they add up read it from there
([aggregates](../formulas/values.md#aggregates-and-random-numbers)).

## Observations

| Behaviour | Test |
| --- | --- |
| Show Rows shows the rows of the runs that were hidden and leaves the others as they were, in the rows the oracle shows. | `showing_rows_undoes_hiding_them` in `sheetrs-ops` (oracle) and `showing_rows_leaves_the_rows_that_were_not_hidden` in `sheetrs-ops` |
| The rows that hiding and showing leave hidden are the ones that the oracle has hidden after the workbook, built in memory, read from ODS or read from XLSX, is written as ODS or XLSX and opened, and the heights of the rows stay. | `hidden_rows_and_columns_and_their_sizes_written_after_the_operations_are_as_the_oracle_has_them` in `sheetrs-ops` (oracle) |
| Hiding or showing rows past the last row is `Error::SpanBeyondSheet`, and nothing changes. | `rows_out_of_the_sheet_are_refused_and_change_nothing_and_a_long_run_is_one_run` in `sheetrs-ops` |
| Hiding or showing rows changes what the ODS writer writes: the workbook no longer has the fingerprint it was read with. | `hiding_rows_and_columns_changes_what_the_writer_of_ods_writes` in `sheetrs-ops` |
| `SUBTOTAL` with the codes 101 to 111 and `AGGREGATE` with the options 1, 3, 5 and 7 leave out the rows hidden by hand, and the codes 1 to 11 and the options 0, 2, 4 and 6 do not, for every function of `AGGREGATE` (the ones with a position too); the results are the oracle's after the rows of three sheets are hidden, for references of one piece, of several, of a range of sheets and of the cells that hold `SUBTOTAL` or `AGGREGATE`. | `subtotal_and_aggregate_leave_out_hidden_rows_as_the_oracle_does` in `sheetrs-ops` (oracle) and `hidden_rows.rs` in `sheetrs-formula` |
| Hiding or showing rows marks as stale the formulas that call `SUBTOTAL` with a code from 101 to 111 or `AGGREGATE` with an option 1, 3, 5 or 7, whichever the sheet, and the formulas that read them, directly or through others; a code or an option that is not a number written in the call counts as one of these. No other formula is marked, and an operation that leaves the hidden rows as they were marks none. | `hiding_and_showing_rows_marks_only_the_formulas_that_depend_on_them_and_their_readers` and `a_formula_of_another_sheet_that_leaves_out_hidden_rows_is_marked_when_rows_are_hidden` in `sheetrs-ops`, and `a_formula_depends_on_the_hidden_rows_when_a_code_or_an_option_may_leave_them_out` in `sheetrs-formula` |
| A calculation of the stale formulas after hiding and after showing rows gives what the oracle gives after its calculation of the formulas it has to calculate again (`calculate`), readers of the formulas that depend on the hidden rows included, and what a calculation of every formula gives. | `hiding_and_showing_rows_makes_the_oracle_and_the_model_calculate_the_same_formulas_again` in `sheetrs-ops` (oracle) and `hiding_and_showing_rows_marks_only_the_formulas_that_depend_on_them_and_their_readers` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The model does not tell the rows that a filter hides from the rows hidden by hand: the ODS reader reads `table:visibility="filter"` as hidden, so `SUBTOTAL` with the codes 1 to 11 counts them as rows hidden by hand, and the oracle leaves out the rows that a filter hides. | M3 | It needs a filtered state in `LineAttrs`, read from the ODS rows and from the automatic filter of an XLSX sheet; the bench has no case with an automatic filter (see [row and column attributes](../model/lines.md)). |
| Hiding or showing rows marks every formula that depends on the hidden rows, in every sheet, also those whose references do not reach the rows that changed; their results do not change. | M7 | Telling which formulas read the rows that changed needs the links of the graph as intervals of rows, which the vectorized core keeps. |
| A formula whose text is not read is not marked when rows are hidden or shown. | M4 | The formulas that are not read are those of the closure of the private books (see [recalculation](../formulas/recalculation.md)). |
