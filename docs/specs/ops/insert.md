# Add rows and columns

`sheetrs-ops` inserts empty rows and columns into a sheet as the oracle does (`insertByIndex`): the
cells from the insertion point move down or right, and every formula and name of the workbook
that reads cells of that sheet is written again. It shares its machinery with
[Delete rows and columns](delete.md). Observed through `sheetrs-testkit`
with LibreOffice 26.8 (`Operation::AddRows`, `Operation::AddColumns`, which insert `count` lines
before `first`, from zero).

## Observations

Compared with the oracle by a test of the bench:

| Behaviour | Test |
| --- | --- |
| The cells from the insertion point move, the new lines are empty, and the formulas of the sheet and of the other sheets are written again: references from the point move, `SUM(A:A)` and absolute references follow, `SUM(3:3)` becomes `SUM(4:4)`, a reference to another sheet is not changed, and `OFFSET` and `INDIRECT` are not rewritten. The results of the formulas, calculated again, are those of the oracle. | the `adding_rows_...` and `adding_columns_...` oracle tests of `sheetrs-ops` (ignored without LibreOffice), over the spans `3`, `3:4`, `1` and `6` (rows) and `C`, `C:D`, `A` and `F` (columns) |
| A range that has the insertion point inside grows, a range that ends before it stays (inserting after its end does not make it grow) and a range that starts at the point or after it moves. | the same oracle tests (`SUM(A1:A2)` stays when the new row comes after it) |
| A range of the whole axis written with its ends (`A1:A1048576`) stays the whole column when rows are inserted at the first row or inside it, and is written `A:A`. | the `adding_rows_...` oracle test (`SUM(A1:A1048576)`) and `a_range_of_the_whole_axis_stays_whole_and_one_of_all_sheets_follows_any_of_them` in `sheetrs-formula` |
| A range of sheets (`$S1.A1:$S3.A5`) grows when rows are added to any sheet of it, the first, a middle one or the last, and formulas of other sheets that hold it follow although they do not name that sheet. | the `a_range_of_sheets_grows_when_rows_are_added_to_a_sheet_inside_it` oracle test of `sheetrs-ops` |
| A name of the workbook that is a range is written again as the formulas are. | the `adding_rows_...` and `adding_columns_...` oracle tests, which compare the expression of the name |
| A new row is hidden as the row it displaces is, and the displaced row keeps its own state. | the `a_new_row_is_hidden_as_the_row_it_displaces_is` oracle test of `sheetrs-ops` |
| After the insertions, written as ODS or XLSX and opened by the oracle, the hidden rows and columns and the sizes that were set are those of the oracle, for a workbook built in memory, read from ODS or read from XLSX; a new column has the hidden state and the width of the column it displaces. | `hidden_rows_and_columns_and_their_sizes_written_after_the_operations_are_as_the_oracle_has_them` in `sheetrs-ops` (oracle) |

Fixed by tests of the model alone (the rule comes from a probe run by hand against the oracle, which is not part of the bench):

| Behaviour | Test |
| --- | --- |
| A new row has the cell styles and the attributes (height) of the row above, and is hidden as the row it displaces is; a new column has the cell styles of the column on its left, and the run of widths that holds the displaced column grows over it. At the first row there is nothing above to take. | `the_rows_and_cells_after_an_insertion_keep_their_attributes_and_the_new_ones_take_the_row_above`, `rows_inserted_at_the_first_row_have_nothing_above_to_take_and_the_others_move`, `columns_inserted_take_the_style_on_their_left_and_the_cells_after_them_move` and `the_run_of_columns_at_the_insertion_point_grows` in `sheetrs-ops` |
| A merged cell that has the insertion point inside grows; inserting at its first line or before moves it, and after its last line leaves it. | `a_merged_cell_with_the_insertion_point_inside_grows_and_one_before_it_moves` in `sheetrs-ops` |
| The formulas of the sheet, and those of other sheets that mention it, are marked to be calculated again. | `the_formulas_of_the_sheet_are_calculated_again_after_an_insertion` and `an_insertion_rewrites_the_formulas_of_other_sheets_and_the_names` in `sheetrs-ops` |
| The shared formulas of the sheet that changes, and of any sheet where a formula changes, are written out cell by cell with the rewritten text. | `an_insertion_writes_out_the_shared_formulas_with_the_rewritten_text` in `sheetrs-ops` |
| An insertion of no lines is `Error::EmptyInsertion`, one from a line past the last or with no room for the lines is `Error::SpanBeyondSheet`, and one that pushes a cell with a value out of the sheet (data in the last row or column) is `Error::InsertionPushesCellsOut`; the oracle raises an exception in each of them. Inserting at the last line when it is empty works. An insertion inside an array formula is `Error::ArrayFormula`, and the arrays at or after the point move. Nothing changes when the insertion fails. | `an_insertion_that_does_not_fit_is_refused_and_changes_nothing` and `an_insertion_inside_an_array_formula_is_refused_and_the_others_move` in `sheetrs-ops` |
| The row attributes, cell styles and column styles that the insertion pushes past the last row or column are dropped and do not stop the insertion; the oracle does the same (measured by hand with a last row that has only a format, a height or a hidden state). | `the_attributes_that_fall_off_the_sheet_are_dropped_and_do_not_stop_the_insertion` in `sheetrs-ops` |
| A sheet that is not there is `Error::NoSuchSheet`. | `an_insertion_into_a_sheet_that_is_not_there_is_reported` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The oracle calculates again only the formulas whose range grows and the volatile ones; those that only move keep their cached result, and over an XLSX with obsolete results `calculate()` does not refresh the rest. The model marks all the formulas of the sheet, and those of other sheets that mention it, as calculated again, so it calculates more than the oracle (the results are the same, measured). | M7 | It needs the dependency graph to mark only the formulas whose range grows (see the same defect in [Clear](clear.md)). |
| A formula of another sheet that holds a whole-line reference to a range of sheets without naming the target keeps its text after an insertion and is not marked to be calculated again; a reference that names the target is. | M3 | It needs the formula read as a reference to know whether the range of sheets takes in the target. |
| The selection of `Select` and `Find` does not follow the cells that an insertion moves (it does after a deletion). | M3 | It needs the same shift that `after_deletion` does, for insertions. |
| An insertion inside an array formula is refused with `Error::ArrayFormula`; the oracle's answer is not observed. | M3 | It is observed with the array formulas of the private books. |
| A reference to a cell that the insertion pushes out of the sheet is `#REF!`, and a range that is pushed out only in part is cut at the last line; the oracle is not measured for either. | M3 | No workbook of the private sets has cells in the last rows or columns. |
| The styles of the new lines and the merged cells were measured by a probe that is not in the bench; the bench compares the hidden states, the heights and the widths. | M3 | The bench has to set and read formats. |
| The validations, hyperlinks, filters and conditional formats of the XML frame move with the rule of the merged cells, which is the only one measured; the column styles of the attributes of a column follow its width (the oracle gives the new column the style of the left one), and what the deletion leaves unadjusted stays so: those of other sheets that read the sheet, the defined names kept in the package, comments, drawing anchors and the calculation chain (see [Delete rows and columns](delete.md)). | M3 | They are compared with the oracle once the writers carry the changes (`docs/specs/model/opaque.md`). |
| A range of sheets follows an insertion into any of its sheets, as measured; a deletion still leaves it as it is (see [Delete rows and columns](delete.md)). | M3 | The deletion is not measured for a range of sheets. |
| The `count` that does not fit the sheet is refused even when no cell is pushed out; the oracle is measured for a start past the last line and for data in the last line, not for a count that is too large with nothing in the way. | M3 | It needs a probe with a count past the end of the sheet. |
| The names of a sheet's scope and the names that are not a range are not compared with the oracle; only a name of the workbook that is a range is. | M3 | The names are compared once the operations run over the private workbooks. |
