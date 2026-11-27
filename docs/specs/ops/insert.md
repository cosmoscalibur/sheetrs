# Add rows and columns

`sheetrs-ops` inserts empty rows and columns into a sheet as the oracle does (`insertByIndex`): the
cells from the insertion point move down or right, and every formula and name of the workbook
that reads cells of that sheet is written again. It shares its machinery with
[Delete rows and columns](delete.md). Observed through `sheetrs-testkit`
with LibreOffice 26.8 (`Operation::Insert` of a reference to rows or to columns, which inserts as many lines as it covers
before its first, from zero).

## Observations

Compared with the oracle by a test of the bench:

| Behaviour | Test |
| --- | --- |
| The cells from the insertion point move, the new lines are empty, and the formulas of the sheet and of the other sheets are written again: references from the point move, `SUM(A:A)` and absolute references follow, `SUM(3:3)` becomes `SUM(4:4)`, a reference to another sheet is not changed, and `OFFSET` and `INDIRECT` are not rewritten. The results of the formulas, calculated again, are those of the oracle. | the `adding_rows_...` and `adding_columns_...` oracle tests of `sheetrs-ops` (ignored without LibreOffice), over the spans `3`, `3:4`, `1` and `6` (rows) and `C`, `C:D`, `A` and `F` (columns) |
| A range that has the insertion point inside grows, a range that ends before it stays (inserting after its end does not make it grow) and a range that starts at the point or after it moves. | the same oracle tests (`SUM(A1:A2)` stays when the new row comes after it) |
| A range of the whole axis written with its ends (`A1:A1048576`) stays the whole column when rows are inserted at the first row or inside it, and is written `A:A`. | the `adding_rows_...` oracle test (`SUM(A1:A1048576)`) and `whole_axis_all_sheets_ranges_follow` in `sheetrs-formula` |
| A range of sheets (`$S1.A1:$S3.A5`) grows when rows are added to any sheet of it, the first, a middle one or the last, and formulas of other sheets that hold it follow although they do not name that sheet. | the `sheet_range_grows_inner_rows` oracle test of `sheetrs-ops` |
| A reference to several sheets that starts at the insertion point or after it is not moved by an insertion into one of its sheets (`SUM(S1:S3!A1)` still reads the cell `A1` of each sheet after rows are inserted at the top of `S1`), and `LibreOffice` calculates it again; one that ends before the point keeps its cached result. | `stale_after_structure_edits` (oracle), over its rows and columns inserted first, inside and after a range of three sheets |
| A name of the workbook that is a range is written again as the formulas are. | the `adding_rows_...` and `adding_columns_...` oracle tests, which compare the expression of the name |
| A new row is hidden as the row it displaces is, and the displaced row keeps its own state; a new row at a filtered row is filtered, and one before a shown row below filtered rows is shown. | the `new_row_takes_displaced_visibility` oracle test of `sheetrs-ops` and, for filtered rows, `filtered_rows_leave_subtotal_aggregate` in `sheetrs-ops` (oracle) |
| After the insertions, written as ODS or XLSX and opened by the oracle, the hidden rows and columns and the sizes that were set are those of the oracle, for a workbook built in memory, read from ODS or read from XLSX; a new column has the hidden state and the width of the column it displaces. | `hidden_lines_sizes_after_operations` in `sheetrs-ops` (oracle) |

Fixed by tests of the model alone, which the oracle bench does not compare (see the open defects):

| Behaviour | Test |
| --- | --- |
| A new row has the cell styles and the attributes (height) of the row above, and is hidden as the row it displaces is; a new column has the cell styles of the column on its left, and the run of widths that holds the displaced column grows over it. At the first row there is nothing above to take. | `insertion_keeps_attributes_new_rows_take_above`, `insertion_first_row_takes_nothing`, `inserted_columns_take_left_style` and `hidden_columns_follow_insertions_deletions` in `sheetrs-ops` |
| A merged cell that has the insertion point inside grows; inserting at its first line or before moves it, and after its last line leaves it. | `merge_grows_inside_moves_before` in `sheetrs-ops` |
| After an insertion `LibreOffice` calculates again the formulas whose range the insertion point is inside (`SUM(B1:D1)` and `SUM(A:E)` when a column is inserted before `C`; `SUM(A1:A3)` when a row is inserted before the third), the ranges of whole lines across it (`SUM(1:1)`, `SUM(2:3)` when any column is inserted; `SUM(A:A)` when any row is), the readers of a name whose cells move or grow and a formula that calls `ROW` or `COLUMN` and moves, and the formulas that read those. A reference that only moves, a range that starts at the insertion point (`SUM(C1:E1)` before `C`) or ends before it keeps the result that the file cached, and so does a formula of another sheet that reads such cells. The engine flags the same formulas (`stale_after_structure_edits` is the oracle comparison, to the bit of each result). | `stale_after_structure_edits` (oracle), `insertion_flags_ranges_that_grow` and `insertion_flags_growing_ranges_only` in `sheetrs-ops`, and `insertion_changes_ranges_it_grows` in `sheetrs-formula` |
| The shared formulas of the sheet that changes, and of any sheet where a formula changes, are written out cell by cell with the rewritten text. | `insertion_writes_out_shared_formulas` in `sheetrs-ops` |
| An insertion of no lines is `Error::EmptyInsertion`, one from a line past the last or with no room for the lines is `Error::SpanBeyondSheet`, and one that pushes a cell with a value out of the sheet (data in the last row or column) is `Error::InsertionPushesCellsOut`. Inserting at the last line when it is empty works. An insertion at a line that an array formula covers is `Error::ArrayFormula`, and the arrays after the point move. Nothing changes when the insertion fails. | `oversized_insertion_refused` and `insertion_inside_array_refused` in `sheetrs-ops` |
| An insertion at a line that an array formula covers, its first line included, is refused with `Error::ArrayFormula`, as the oracle raises a `RuntimeException` and changes nothing; one before the array moves it whole and one after it leaves it, and the references of its text follow as for any formula. | `array_formula_edits_are_refused_as_the_office_refuses_them` and `insertion_inside_array_refused` in `sheetrs-ops`, over the cases of `array_edit_observations.tsv` that `observe_array_edits.py` saw in the oracle |
| The row attributes, cell styles and column styles that the insertion pushes past the last row or column are dropped and do not stop the insertion | `attributes_off_sheet_dropped` in `sheetrs-ops` |
| A formula that reads cells near the last row (`A1048576`, `SUM(A1048570:A1048576)`) follows an insertion as the oracle does, a reference to a cell that the insertion pushes out of the sheet and a range that it cuts at the last row included (an empty cell is pushed out; one with a value stops the insertion). A `count` that does not fit the sheet cannot be asked of the oracle, since a rows reference cannot go past the last row. `LibreOffice` itself crashes (the bridge is disposed) on an insertion over `=A1048575`, so that formula is not compared. | `adding_rows_pushes_the_cells_that_are_read_out_of_the_sheet` in `sheetrs-ops` (oracle) |
| A sheet that is not there is `Error::NoSuchSheet`. | `insertion_missing_sheet_reported` in `sheetrs-ops` |
| The notes of the cells follow their cells when rows or columns are deleted or inserted, and the note of a deleted line goes, as the oracle does: the part with the texts (`xl/commentsN.xml`) and the legacy drawing that places them (`xl/drawings/vmlDrawingN.vml`: row, column and anchor) are written again for the sheet that changes. | `notes_follow_the_lines_that_are_inserted_or_deleted_as_the_office_has_them` in `sheetrs-ops`, over the cases of `note_observations.tsv` that `observe_notes.py` saw in the oracle |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The styles of the new lines and the merged cells were measured by a probe that is not in the bench; the bench compares the hidden states, the heights and the widths. | M3 | The bench has to set and read formats. |
| The validations, hyperlinks, filters and conditional formats of the XML frame move with the rule of the merged cells, which is the only one measured; the column styles of the attributes of a column follow its width (the oracle gives the new column the style of the left one), and what the deletion leaves unadjusted stays so: those of other sheets that read the sheet, the defined names kept in the package, drawing anchors and the calculation chain (see [Delete rows and columns](delete.md)). | M3 | They are compared with the oracle once the writers carry the changes (`docs/specs/model/opaque.md`). |
| A range of sheets follows an insertion into any of its sheets, as measured; a deletion still leaves it as it is (see [Delete rows and columns](delete.md)). | M3 | The deletion is not measured for a range of sheets. |
| The names of a sheet's scope and the names that are not a range are not compared with the oracle; only a name of the workbook that is a range is. | M3 | The names are compared once the operations run over the private workbooks. |
