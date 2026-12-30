# Planner

`execute` runs every list of operations through one planner,
`sheetrs_ops::optimize`, which turns it into another list that leaves the same workbook. There is
no second way of running: applying the operations one after the other (`execute_unplanned`) is
the definition of what a run leaves, and the tests compare the planned run with it. A rule exists
only where the planner can show, from the operations and the dependencies of the formulas, that
the fused operation leaves what applying them in order leaves; everywhere else the order is kept.

An operation that no rule moves is a boundary of the pipeline: nothing fuses across it. The run
calculates only where an operation needs the results (a conversion to values, `FindReplace`, any
operation whose [references](references.md) come from a `find`) and at the end, and a calculation is skipped when nothing marked a formula stale
since the last one.

## What a run takes and gives

`execute` takes the workbook, the operations, the moment that `TODAY` and `NOW` give and the
[clipboard](clipboard.md). It gives `Stats`: the counts of what it did and, in `unchanged`, the
operations (by their place in the list) that the office ignores without an error and that therefore
changed nothing: a `Clear`, `ToValues`, `Cut` or `Paste` whose rectangle cuts an array formula, a
paste of an empty clipboard, a rename to a sheet name that is not valid or is taken, hiding the only sheet
shown. A replacement that matches nothing is not one of them.

## Run

| Behaviour | Test |
| --- | --- |
| A run names the operations that the office ignores, by their place among those given. | `the_operations_that_change_nothing_are_named`, `a_command_that_cuts_an_array_is_named_among_fused_operations` and `a_hide_that_changes_something_is_not_named` in `sheetrs-ops` |
| The operations of a list are named by the lines as the operations before them left them, as a person names them in the application. | `a_short_plan_gives_what_the_operations_in_order_give` |
| The references of an operation are what its expression gives when the operation runs: a literal reference and a part of one need nothing of the workbook, so the planner reads what they name; a `find` reads the calculated cells of the workbook where the operation stands. | `a_part_of_a_literal_fuses_with_the_lines_it_names`, `a_search_is_a_boundary_of_the_plan` |
| An error of a run names the first operation of the list that was given which the failing step stands for. | `a_failure_names_the_operation_in_the_order_it_was_written` |
| A conversion to values that turns no formula into a value marks no formula stale, so the next conversion does not calculate again. | `a_plan_leaves_what_calculating_before_each_operation_leaves` |

## Rules

Each rule is checked by comparing, on random plans, the workbook and whether the run
failed, between the plan applied in order and the planned run. `proptest` generates the plans over
three sheets with formulas of the kinds that read cells, whole rows and columns, other sheets,
ranges of sheets, a defined name, `SUBTOTAL`, `ROW`, `INDIRECT` and `IF`, among them formulas whose
result is a text that comes from another sheet or depends on hidden rows
(`IF(S2!A1>1,"x","y")`, `IF(SUBTOTAL(103,A1:A8)>3,"x","y")`, `IF(INDIRECT("A1")>1,"x","y")`),
with hidden rows and with caches that are fresh, stale or wrong, and shortens a failing plan.
Plans in which a formula reads itself are not compared: what such a formula holds depends on how
many times it was calculated. `SHEETRS_PLAN_SEEDS` sets how many plans each test tries, which
reaches the container through `scripts/run.sh env NAME=value cargo test`.

| Behaviour | Test |
| --- | --- |
| Deletions of rows (or of columns) of the same sheet that follow each other fuse into one operation: the lines they delete, found in the workbook as it was read, are joined and written once. | `same_sheet_deletes_fuse`, `a_plan_of_deletions_only_gives_what_the_operations_in_order_give` |
| Deletions fuse in a sheet with array formulas unless the lines of the two deletions together cover an array formula that neither covers alone: in order, a deletion that reaches an array formula either covers it whole or fails, and the fused one would succeed. A deletion that misses every array formula, or covers one whole, fuses. | `deletes_fuse_beside_an_array_formula`, `deletes_cutting_an_array_formula_keep_order` |
| Deletions of a sheet that has drawings do not fuse: where their anchors go after two deletions is not where they go after one of the lines of both. | `deletions_of_a_sheet_with_drawings_keep_their_order` |
| Deletions of lines on the same axis of two sheets keep their order when some formula or name may read a range of sheets (`S1:S3!A1`), because a deletion in a sheet of the range rewrites it by which sheet loses the lines (see [Delete rows and columns](delete.md)); in XLSX the test is exact on the name before a `!`, in ODS it reads more than there is. | `deletions_of_two_sheets_keep_their_order_when_a_range_of_sheets_is_read`, `a_plan_of_deletions_only_gives_what_the_operations_in_order_give` |
| Deletions of other sheets and hiding of columns are passed by the fusion, and so is `Clear` of other sheets. | `deletes_fuse_past_other_sheet`, `a_long_plan_gives_what_the_operations_in_order_give` |
| An operation whose references come from a `find` and a `FindReplace` are the boundaries of a plan: whatever sheet or axis they name, no operation crosses them and the operations on both sides do not fuse. | `a_selection_blocks_the_moving_of_deletions`, `find_blocks_delete_moves`, `find_blocks_hiding_moves` |
| Deletions of lines of a sheet fuse across `AddSheet` of another name, `MoveSheet`, `RenameName` and hiding or showing whole sheets, which pass them; across `AddSheet` and `MoveSheet` only when no formula or name may read a range of sheets and no global name has references without a sheet. Hiding and showing columns passes them too. | `deletions_fuse_past_an_added_sheet`, `deletions_fuse_past_a_moved_sheet`, `deletions_fuse_past_a_renamed_name`, `deletions_keep_their_order_around_a_new_sheet_when_a_range_of_sheets_is_read`, `deletions_fuse_past_a_hidden_sheet`, `deletions_fuse_past_a_shown_sheet`, `a_plan_of_deletions_among_sheet_and_name_operations_gives_what_in_order_gives` |
| Sheet names are compared without regard to case where the rules compare them, and an operation that names a sheet in another case is of no rule, so it stops the fusion. | `a_clear_of_the_same_unicode_sheet_name_keeps_order` and `a_clear_of_a_unicode_sheet_name_in_another_case_keeps_order` |
| A `Find` that reads the sheet that loses lines, or hides rows that its formulas depend on, keeps its order. | `find_keeps_order_past_read_sheet_delete`, `find_keeps_order_past_hiding_it_reads`, `find_keeps_order_past_hiding_through_indirect` |
| Runs of lines that do not touch fuse into one deletion of several references to rows (or to columns), which rewrites each formula once and leaves what deleting the runs one by one from the last to the first leaves. | `disjoint_deletes_make_runs`, `runs_equal_deletes_one_by_one` |
| An insertion of lines, a `Find` that reads the sheet that loses lines and any operation that the rules do not name stop a fusion: the order is kept. | `insertion_stops_fusion`, `consecutive_column_insertions_keep_their_order`, `find_keeps_order_with_deleted_sheet` |
| Hiding and showing of the same lines of a sheet fuse into the operations that leave the last state of each line. Hiding and showing of rows, which mark stale the formulas that depend on hidden rows whenever the hidden rows change, fuse in opposite directions, and pass deletions and insertions of lines and other hiding of rows, only when no formula of the workbook depends on hidden rows. | `hidden_runs_fuse`, `hidden_columns_fuse`, `hiding_keeps_order_when_formulas_read_it` |
| A `Calculate` followed by a `Calculate` or a `CalculateAll` is dropped, unless the workbook iterates circular formulas: then each pass starts from the values the last one left, and every calculation is kept. A `Calculate` that ends the plan stays, since it carries its own clock, which can differ from the one the final calculation of the run uses. | `calculations_fuse`, `calculations_kept_when_iterating` |
| Conversions to values of rectangles of the same sheet that follow each other fuse into one `ToValues` with a reference for each rectangle, which converts every rectangle as the workbook is before the operation, when no formula of a later rectangle depends, directly or through other formulas, on the cells of an earlier one: running in order calculates between them the formulas that read the first rectangle, which changes nothing in cells that do not read it. The rectangles stay apart, since converting a rectangle marks stale the readers of any of its cells only when one of its own formulas became a value. | `conversions_fuse_into_one_operation`, `conversions_apart_fuse_too`, `a_long_plan_gives_what_the_operations_in_order_give` |
| The conversions keep their order when a formula of the later one reads the cells of the earlier one, when an array formula lies in either rectangle, when the plan wrote formulas, names or sheets before them, and when the workbook iterates. | `conversion_of_a_reader_keeps_order`, `conversions_with_a_boundary_between_keep_order` |

## Measured

The examples `bench_production` (the production flow phase by phase; `ORDER=1` applies it one
operation after the other and `DETAIL=1` prints each operation and each calculation) and
`fusion_metrics` (a number of deletions of one sheet as one operation, one by one in order and one
by one planned) run the planner on a workbook of the caller; `scripts/bench-production.sh` runs the
production flow on the private workbooks, in the container. The times depend on the machine and
the workbooks, so the performance artifacts of the work keep them. The counts a run
reports (`Stats`) are the ones that do not: on the production workbook `TC2025` the flow is 7
operations, 4 rewrites and 2 calculations, and the 10 deletions of one sheet that a person writes
one at a time are 1 operation and 1 rewrite once planned.

## Open defects

| Defect | Stage | Depends on |
| --- | --- | --- |
| `Copy`, `Cut`, `Paste`, `PasteSpecial`, `AddName`, `DuplicateSheet`, `RenameSheet`, and `Delete` given a sheet have no rule: they keep their order and stop every rule that would pass them. A `DuplicateSheet` stops all rules for the rest of the plan because the name of its copy is not known without running it. | operations | Each one reads or writes the text of formulas or changes the names that the rules compare, and a rule needs a proof of the same kind as the one for deletions. |
| The planner takes the formulas of the workbook as it was read: conversions fuse only when the operations before them are deletions, hiding, showing, conversions, `Clear` and calculations. | operations | Any operation that writes formulas, names or sheets would need the dependencies of the workbook at that place, which the planner does not build. |
