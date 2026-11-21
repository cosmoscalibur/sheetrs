# Delete rows and columns

`sheetrs-ops` deletes rows and columns of a sheet as the oracle does: the cells that follow move
up or left, and every formula of the workbook that reads cells of that sheet is written again.
Observed through `sheetrs-testkit`.

## Observations

| Behaviour | Test |
| --- | --- |
| The cells of the deleted lines are removed, those after them move, and so do the attributes of the rows and of the columns (hidden state and sizes, see [row and column attributes](../model/lines.md)), the styles and the formatted texts of the cells. | the `delete_rows` and `delete_columns` oracle tests of `sheetrs-ops` (ignored without LibreOffice) and `the_cells_after_the_deleted_columns_move_and_the_formulas_follow` |
| A reference to a deleted cell is `#REF!`; a range loses the deleted lines and ends where the cells before them end, or at the first deleted line when its end was deleted; a range of only deleted lines is `#REF!`. | `references_after_a_deletion_are_what_the_oracle_writes` in `sheetrs-formula`, 559 cases |
| A range written with its ends the other way is written from its lower to its higher end, a range that keeps the last row or column of the sheet keeps it, and a range that covers a whole axis is written as rows or columns (`A1:XFD1` is `1:1`). | same |
| The formulas of the other sheets that read the sheet change as those of the sheet do; the others are left as they are. | the `delete_rows` oracle test of `sheetrs-ops` |
| The shared formulas of the sheet that changes, and of any sheet where a formula changes, are written out cell by cell with the rewritten text. | `the_shared_formulas_of_another_sheet_are_written_out_with_the_rewritten_text` in `sheetrs-ops` |
| After a deletion of rows or columns that follows hiding some, and written as ODS or XLSX and opened by the oracle, the hidden rows and columns and the sizes that were set are those of the oracle. | `hidden_rows_and_columns_and_their_sizes_written_after_the_operations_are_as_the_oracle_has_them` in `sheetrs-ops` (oracle) |
| A deletion that fails changes nothing: the span, the array formulas and the shared formulas are checked before the first change. | `a_deletion_that_fails_leaves_the_workbook_as_it_was` and `a_span_beyond_the_coordinates_is_refused` in `sheetrs-ops` |
| The formulas of the sheet that loses lines, and those of other sheets that mention it, are calculated again, so a whole-line reference such as `SUM(A:A)` is not left with its old result. | `the_formulas_that_read_a_whole_line_are_calculated_again_after_a_deletion` in `sheetrs-ops` |
| The names of the workbook are written again as the formulas are. | none yet: no test covers names |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A deletion that cuts an array formula is refused with `Error::ArrayFormula`; the oracle's answer is not observed. | M3 | It is observed with the array formulas of the private books. |
| The merged cells, validations, hyperlinks, filters and conditional formats of the sheet that loses lines are adjusted in its XML frame by a scanner checked only with unit tests; those of other sheets that read it, the defined names kept in the package (`_xlnm.Print_Area`, `_FilterDatabase`), comments, drawing anchors and the calculation chain are not adjusted. A list left empty is written with `count="0"`. Attributes in single quotes, a raw `>` inside an attribute and elements with a prefix are not recognized. | M3 | They are compared with the oracle once the writers carry the changes (`docs/specs/model/opaque.md`). |
| A formula or name that cannot be parsed, or an ODS formula without the `of:=` prefix, keeps its text. | M3 | The private workbooks have none. |
| A name with no sheet scope has its references without sheet read as the first sheet's. | M3 | The oracle's answer is not observed. |
| A reference that spans several sheets is not rewritten. | M3 | No workbook of the private sets has one that a deletion touches. |
| The `INDIRECT`, `OFFSET` and names built as text are not rewritten, as in the oracle, and the oracle's rewriting of a name that is a range is not compared. | M3 | The names are compared once the operations run over the private workbooks. |
