# Delete rows and columns

`sheetrs-ops` deletes rows and columns of a sheet as the oracle does: the cells that follow move
up or left, and every formula of the workbook that reads cells of that sheet is written again.
Observed through `sheetrs-testkit`.

## Observations

| Behaviour | Test |
| --- | --- |
| The cells of the deleted lines are removed, those after them move, and so do the attributes of the rows and of the columns (hidden state and sizes, see [row and column attributes](../model/lines.md)), the styles and the formatted texts of the cells. | the `delete_rows` and `delete_columns` oracle tests of `sheetrs-ops` (ignored without LibreOffice) and `deleting_columns_moves_cells_formulas` |
| A reference to a deleted cell is `#REF!`; a range loses the deleted lines and ends where the cells before them end, or at the first deleted line when its end was deleted; a range of only deleted lines is `#REF!`. | `references_after_deletion` in `sheetrs-formula`, 559 cases |
| A range written with its ends the other way is written from its lower to its higher end, a range that keeps the last row or column of the sheet keeps it, and a range that covers a whole axis is written as rows or columns (`A1:XFD1` is `1:1`). | same |
| The formulas of the other sheets that read the sheet change as those of the sheet do; the others are left as they are. | the `delete_rows` oracle test of `sheetrs-ops` |
| The shared formulas of the sheet that changes, and of any sheet where a formula changes, are written out cell by cell with the rewritten text. | `other_sheet_shared_written_out` in `sheetrs-ops` |
| After a deletion of rows or columns that follows hiding some, and written as ODS or XLSX and opened by the oracle, the hidden rows and columns and the sizes that were set are those of the oracle. | `hidden_lines_sizes_after_operations` in `sheetrs-ops` (oracle) |
| A deletion that fails changes nothing: the span, the array formulas and the shared formulas are checked before the first change. | `failed_deletion_leaves_workbook_intact` and `span_beyond_coordinates_refused` in `sheetrs-ops` |
| The formulas of the sheet that loses lines, and those of other sheets that mention it, are calculated again, so a whole-line reference such as `SUM(A:A)` is not left with its old result. | `deletion_recalculates_whole_line_readers` in `sheetrs-ops` |
| The names of the workbook are written again as the formulas are. | none yet: no test covers names |
| A formula that uses a defined name whose cells move or lose lines is flagged stale, whatever sheet it is in, so the next calculation gives it the result of the name as it now reads. | `moved_name_marks_readers_stale` in `sheetrs-ops` |
| `DeleteRowRuns` and `DeleteColumnRuns` delete several runs of lines at once, each as in the lines before the operation, and leave what deleting the runs one by one from the last to the first leaves, writing each formula again once. The runs may come in any order, overlap or touch, and a run of no line is ignored: the lines deleted are their union. A run that ends past the numbers of lines a sheet can have is `Error::SpanBeyondSheet`, and the tables are checked to hold the rewritten formulas before the first one is written, so a deletion that fails changes nothing. | `runs_equal_deletes_one_by_one`, `runs_any_order_overlap_empty_delete_union`, `runs_past_the_lines_change_nothing` in `sheetrs-ops` and `formula_room_checks_tables` in `sheetrs-core` |
| A `#REF!` that a deletion left in a formula is read again by the next deletion as the error of a reference, and not as a name that is not found, so a formula that goes through two deletions reads `#REF!` after both (as one deletion of both leaves it). | `second_delete_keeps_ref_error` in `sheetrs-ops` |
| A formula that reads a cell of a deleted column is `#REF!` once the workbook is calculated (`=B1+1`, `=SUM(B1:B2)`, `=IF(B1>0;1;2)`, and the formulas of the sheet that read those), also in another sheet (`=$S1.B1+1`). | `deleted_columns_leave_ref_results` in `sheetrs-ops` (oracle) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| After a deletion `LibreOffice` calculates again only the formulas that read a deleted cell, by a reference, by a range that loses cells or by a whole line that has them: a reference that only moves, a range that no deleted line touches and `SUM(A:A)` when column B is deleted keep their results (measured with a cache that differs from what the formula gives, in `LibreOffice` 26.8). The engine flags every formula of the sheet that loses lines (`mark_sheet_stale`) and every one that it rewrites, so a cache that `LibreOffice` trusts, such as the text of a formula that the program that saved the file calculated in its own locale, is calculated again and gives another text. | M7 | The flag is set where the lines are deleted (`lines.rs` of `sheetrs-ops`) and needs the references that overlap the deleted lines, which the rewrite of a formula knows. |
| The formulas that read a formula that a deletion flags are not calculated again by `recalculate`: `A2` that reads `A1`, which is `=$S1.B1+1` after the column B of `S1` is deleted, keeps its old result, and `LibreOffice` gives it `#REF!`. | M7 | `recalculate` calculates the formulas flagged stale and the readers of the volatile ones only (`sheetrs-calc`). |
| A deletion that cuts an array formula is refused with `Error::ArrayFormula`; the oracle's answer is not observed. | M3 | It is observed with the array formulas of the private books. |
| The merged cells, validations, hyperlinks, filters and conditional formats of the sheet that loses lines are adjusted in its XML frame by a scanner checked only with unit tests; those of other sheets that read it, the defined names kept in the package (`_xlnm.Print_Area`, `_FilterDatabase`), comments, drawing anchors and the calculation chain are not adjusted. A list left empty is written with `count="0"`. Attributes in single quotes, a raw `>` inside an attribute and elements with a prefix are not recognized. | M3 | They are compared with the oracle once the writers carry the changes (`docs/specs/model/opaque.md`). |
| A formula or name that cannot be parsed, or an ODS formula without the `of:=` prefix, keeps its text. | M3 | The private workbooks have none. |
| A name with no sheet scope has its references without sheet read as the first sheet's. | M3 | The oracle's answer is not observed. |
| A reference that spans several sheets is not rewritten. | M3 | No workbook of the private sets has one that a deletion touches. |
| The `INDIRECT`, `OFFSET` and names built as text are not rewritten, as in the oracle, and the oracle's rewriting of a name that is a range is not compared. | M3 | The names are compared once the operations run over the private workbooks. |
