# Show Rows

`Operation::ShowRows` of `sheetrs-ops` undoes `Operation::HideRows`.

## Observations

| Behaviour | Test |
| --- | --- |
| Show Rows shows the rows of the runs that were hidden and leaves the others as they were, in the rows the oracle shows. | `showing_rows_undoes_hiding_them` in `sheetrs-ops` (oracle) and `showing_rows_leaves_the_rows_that_were_not_hidden` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| In ODS the writer keeps no attributes of rows, so rows hidden or shown there are not written. | M3 | The writer of ODS reaches parity in M3. |
| Showing rows changes the result of `SUBTOTAL` and `AGGREGATE` that skip hidden rows; the formulas are not calculated again. | M3 | It needs the formulas that skip hidden rows marked when rows are hidden or shown. |
