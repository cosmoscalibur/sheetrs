# Show Rows

`Operation::ShowRows` of `sheetrs-ops` undoes `Operation::HideRows`. The hidden state is kept in
the [row and column attributes](../model/lines.md) of every format.

## Observations

| Behaviour | Test |
| --- | --- |
| Show Rows shows the rows of the runs that were hidden and leaves the others as they were, in the rows the oracle shows. | `showing_rows_undoes_hiding_them` in `sheetrs-ops` (oracle) and `showing_rows_leaves_the_rows_that_were_not_hidden` in `sheetrs-ops` |
| The rows that hiding and showing leave hidden are the ones that the oracle has hidden after the workbook, built in memory, read from ODS or read from XLSX, is written as ODS or XLSX and opened, and the heights of the rows stay. | `hidden_rows_and_columns_and_their_sizes_written_after_the_operations_are_as_the_oracle_has_them` in `sheetrs-ops` (oracle) |
| Hiding or showing rows past the last row is `Error::OutOfRange`, and nothing changes. | `rows_out_of_the_sheet_are_refused_and_change_nothing_and_a_long_run_is_one_run` in `sheetrs-ops` |
| Hiding or showing rows changes what the ODS writer writes: the workbook no longer has the fingerprint it was read with. | `hiding_rows_and_columns_changes_what_the_writer_of_ods_writes` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| Showing rows changes the result of `SUBTOTAL` and `AGGREGATE` that skip hidden rows; the formulas are not calculated again. | M3 | It needs the formulas that skip hidden rows marked when rows are hidden or shown. |
