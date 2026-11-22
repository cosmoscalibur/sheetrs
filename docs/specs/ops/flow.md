# Production flow

`sheetrs-ops` plans and runs the preparation of the workbook of a production flow: the columns
are found by their headers, the rows are filtered, the formulas of the columns that stay become
values and the columns before them are deleted. The plan is a list of operations on the
coordinates of the workbook as it is read, and the run applies them in order.

## Observations

| Behaviour | Test |
| --- | --- |
| The plan finds the key column and the filter column by the exact text of their headers in the first row, and a missing header stops the plan. | `missing_header_stops_plan` in `sheetrs-ops` |
| Rows whose filter column holds the number of the rules (not a text that reads as it) are hidden, in runs, and are not deleted; the rows of the data keep their order. | `plan_hides_converts_deletes` in `sheetrs-ops` |
| The formulas of the key column and of the columns after the ones that are kept become values; the columns between are not changed. | same |
| The columns from `B` up to the one before the key are deleted when the key is after `B`, and each other sheet loses its columns from `B` up to the one before its first column with data. | same |
| The run calculates the formulas that need it before the first replacement by values, and once more at the end, because the deletions change what some formulas read. | `execute` in `sheetrs-ops` |
| The run keeps what the formulas read through the hiding of rows, the conversions and the calculations, and reads the formulas again after any other operation. The workbook and the selection it leaves are those that applying each operation alone, with every formula read before each calculation, leaves. | `kept_reads_match_stepwise` in `sheetrs-ops` |
| On the production workbook the plan hides the rows of the table whose filter column holds the number of the rules, converts the ranges of the table and deletes the columns before the key of each sheet. | `flow` in `sheetrs-ops`, measured on private workbooks |
| The values of the workbook that the flow writes are those of the workbook that the oracle makes by applying the same operations: all the formula cells of the 51 sheets have the same kind and value, the same rows are hidden and the same number of formulas stay in each sheet, the table included. | `flow` and `apply_plan` over the private workbook |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The oracle writes a range of one cell as the cell (`SUM(A1:A1)` is `SUM(A1)`) in every formula it saves, and the writer keeps the text of the formulas that no operation changed, so the files differ in the text of those formulas. | M3 | The writer has to write the formulas as the oracle does, which is observed with the formulas of the private workbooks. |
| The references that sit in the XML around the cells (merged cells, validations, hyperlinks, filters, conditional formats, the widths of the columns) are moved as the cells are, but only the text of the transformation is tested; they are not compared with the oracle. | M3 | The oracle has to report them for a crafted sheet that has each. |
| The comments of the cells and their drawings, the tables, the pivot tables and the calculation chain are not adjusted when rows or columns are deleted. | M3 | They are in other parts of the package that the model carries without reading. |
| The text of a formula that is written again is added to the arena without freeing the earlier one. | M7 | The vectorized core changes how the sheets are edited. |
