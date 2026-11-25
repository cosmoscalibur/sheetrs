# Production flow

The preparation of the workbook of a production flow is not a function of `sheetrs-ops`: the caller
composes it from [references](references.md) and the library runs the operations. The composition of
the flow of the production books is `crates/sheetrs-ops/examples/support/production_flow.rs`, which
the examples and the tests share. It is written with the methods that return references:

| Step | Composition |
| --- | --- |
| The columns of the headers | `select(Columns, find(header row, header))`: the search is over the row that holds the headers, which the caller gives (`header_row`, from zero), and the column of the cell it finds is the reference. The header has to be in exactly one cell of that row. |
| The rows to hide | `select(Rows, find(cells of the filter column below the header row, hidden_text))`: the rows of the cells whose text is exactly `hidden_text` (`1`), by the same rule as the search of the office. |
| The columns that become values | the key column, and `span(offset(0, 1 + columns_kept, key), select(LastColumn, used_range(table)))`: from the first column after the kept ones to the last column with data. |
| The columns that are deleted | `span(column B, offset(0, -1, key))` in the table, and `span(column B, offset(0, -1, select(FirstColumn, used_range(sheet))))` in each other sheet: from `B` to the column before the key, or before the first column with data. |

The references are resolved on the workbook as it is read, so the operations that come back name
rows, columns and cells, and the planner can fuse them. The flow adds a deletion only when it has
columns to delete (the key, or the first column with data, after `B`), and a conversion of the
columns after the kept ones only when the table reaches them.

The rule of the rows to hide, as the flow applies it. A row of the table below the header row is
hidden when the cell of the filter column shows, to a search of the whole cell, the text
`hidden_text` (`1`): the text that the edit line of the cell shows (see [Find](find.md)), compared
without regard to case. So the number `1`, the number `1` with a format that writes `1.00`, a text
`"1"` and a formula whose result is `1` are hidden; the number `0` or `2`, an empty cell, an error
and a header cell are not, and neither is a cell of a row up to the header row, which the search
does not cover. Rows are hidden, not deleted, so the rows of the data keep their order. A formula is judged by the result it caches, which is out of date when the formula is stale.

## Observations

| Behaviour | Test |
| --- | --- |
| The key column and the filter column are found by the exact text of their headers in the row that holds them, and a header that is missing, or in more than one cell of the row, stops the flow. | `a_missing_header_stops_the_flow` in `sheetrs-ops` |
| Rows whose cell of the filter column below the header row shows the text of the rule, a number or a text, are hidden, and are not deleted; the rows of the data keep their order. | `the_flow_hides_converts_and_deletes` in `sheetrs-ops` |
| The formulas of the key column and of the columns after the ones that are kept become values; the columns between are not changed. | same |
| The columns from `B` up to the one before the key are deleted when the key is after `B`, and each other sheet loses its columns from `B` up to the one before its first column with data. | same |
| The run calculates the formulas that need it before the first replacement by values, and once more at the end, because the deletions change what some formulas read. | `execute` in `sheetrs-ops` |
| The run keeps what the formulas read through the hiding of rows, the conversions and the calculations, and reads the formulas again after any other operation. The workbook it leaves is the one that applying each operation alone, with every formula read before each calculation, leaves. | `kept_reads_match_stepwise` in `sheetrs-ops` |
| On the production workbook the plan hides the rows of the table whose filter column shows the text of the rule, converts the ranges of the table and deletes the columns before the key of each sheet. | `flow` in `sheetrs-ops`, measured on private workbooks |
| The values of the workbook that the flow writes are those of the workbook that the oracle makes by applying the same operations: all the formula cells of the 51 sheets have the same kind and value, the same rows are hidden and the same number of formulas stay in each sheet, the table included. | `flow` and `apply_plan` over the private workbook |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The oracle writes a range of one cell as the cell (`SUM(A1:A1)` is `SUM(A1)`) in every formula it saves, and the writer keeps the text of the formulas that no operation changed, so the files differ in the text of those formulas. | M3 | The writer has to write the formulas as the oracle does, which is observed with the formulas of the private workbooks. |
| The references that sit in the XML around the cells (merged cells, validations, hyperlinks, filters, conditional formats, the widths of the columns) are moved as the cells are, but only the text of the transformation is tested; they are not compared with the oracle. | M3 | The oracle has to report them for a crafted sheet that has each. |
| The comments of the cells and their drawings, the tables, the pivot tables and the calculation chain are not adjusted when rows or columns are deleted. | M3 | They are in other parts of the package that the model carries without reading. |
| The text of a formula that is written again is added to the arena without freeing the earlier one. | M7 | The vectorized core changes how the sheets are edited. |
