# Lazy planner

`sheetrs_ops::optimize` turns a list of operations into another one that leaves the same workbook,
and `execute_planned` runs it. Running the list in order (`execute`, one operation after the other)
is the reference: a rule exists only where the planner can show, from the operations and the
dependencies of the formulas, that the other order or the fused operation leaves what running in
order leaves; everywhere else the order is kept.

## Frames

| Behaviour | Test |
| --- | --- |
| In `Frame::Sequential` each operation names lines as the operations before it left them. | `short_plans_match_order` |
| In `Frame::Original` each operation names lines of the workbook as it was read: row 3 deleted twice deletes the row once, and rows 3 and 4 deleted by two operations in the sequential frame are rows 3 and 4 in one operation. The planner maps each axis of each sheet to the lines of the workbook as it was read (`AxisMap`) and writes the plan in the sequential frame. | `original_frame_numbers_first_book`, `deleting_twice_removes_originals` |
| The deletions, insertions, hiding and showing of lines, the conversions to values, `Clear` and `Select` of the original frame give the workbook that the same operations written in the sequential frame give. | `original_frame_matches_sequential` |
| `Find`, `FindReplace`, `Copy`, `Cut` and `Paste` with cells, rows or columns as target have no meaning in the original frame: they are refused with `Error::FrameUnsupported` and the number of the operation. | `original_frame_refuses_cell_find` |
| An error of a planned run names the first operation of the list that was given which the failing step stands for. | `failure_names_written_operation` |

## Rules

Each rule is checked by comparing, on random plans, the workbook, the selection and whether the run
failed, between the plan in order and the planned one. The plans are drawn from a seeded generator
over three sheets with formulas of the kinds that read cells, whole rows and columns, other
sheets, ranges of sheets, a defined name, `SUBTOTAL`, `ROW`, `INDIRECT` and `IF`, with hidden rows
and with caches that are fresh, stale or wrong; a failing plan is shortened by dropping operations
until it no longer fails. Plans in which a formula reads itself are not compared: what such a
formula holds depends on how many times it was calculated.

| Behaviour | Test |
| --- | --- |
| Deletions of rows (or of columns) of the same sheet that follow each other fuse into one operation: the lines they delete, found in the workbook as it was read, are joined and written once. | `same_sheet_deletes_fuse`, `deletions_only_match_order` |
| Deletions of other sheets, hiding of other lines, `Select`, a `Find` with a fixed text of other sheets and `Clear` of other sheets are passed by the fusion. | `deletes_fuse_past_other_sheet`, `selection_passes_other_sheet_delete`, `long_plans_match_order` |
| Runs of lines that do not touch fuse into one deletion of several runs (`DeleteRowRuns`, `DeleteColumnRuns`), which rewrites each formula once and leaves what deleting the runs one by one from the last to the first leaves. | `disjoint_deletes_make_runs`, `runs_equal_deletes_one_by_one` |
| An insertion of lines, a `Find` that reads the sheet that loses lines and any operation that the rules do not name stop a fusion: the order is kept. | `insertion_stops_fusion`, `find_keeps_order_with_deleted_sheet` |
| Hiding and showing of the same lines of a sheet fuse into the operations that leave the last state of each line. | `hidden_runs_fuse` |
| A `Calculate` followed by a `Calculate` or a `CalculateAll` is dropped, and so is a `Calculate` that ends the plan, which `execute` follows with its own calculation. | `calculations_fuse_and_trailing_goes` |
| Conversions to values of rectangles that overlap or touch with the same rows or columns fuse into one. | `conversions_fuse` |
| A conversion to values that ends the plan goes before the deletions when no formula it converts, nor any formula those read, reads a line that a deletion removes or depends on the place of cells (`ROW`, `COLUMN`, `INDIRECT`, `OFFSET`, `SHEET`, volatile functions, unread formulas) or on the hidden rows, and the rectangle is in one piece before the deletion. The cells it converts are then not written again by the deletions. | `conversion_goes_before_deletion`, `rules_fire_on_random_plans`, `long_plans_match_order` |
| It stays where it is when a deletion removes a line that the formulas it converts read. | `conversion_stays_after_read_deleted` |
| It goes before the deletions only when no formula is stale and the cached results are the calculated ones; `Caches::Verified` calculates a copy of the workbook to check it and `Caches::Trusted` takes the caller's word. With stale formulas or wrong caches the order is kept. | `conversion_stays_with_stale_caches` |

## Measured

`cargo run --release -p sheetrs-ops --example lazy_metrics` runs the same operations in order and
planned, over three sheets of 20 000 rows with two formula columns each (`Caches::Trusted`), and
checks that both leave the same workbook. Counts are the operations applied, the passes over the
formulas that deletions make (`rewrites`), the calculations, and the formulas calculated.

| Plan | In order | Planned |
| --- | --- | --- |
| three deletions of columns of one sheet, 40 deletions of one row in turn in the three sheets, one conversion of two columns | 44 operations, 43 rewrites, 119 920 formulas calculated, 2.2 s | 5 operations, 4 rewrites, 119 920 formulas calculated, 0.45 s |
| three deletions of columns, one conversion of the two formula columns, which read only columns that are kept | 4 operations, 3 rewrites, 40 000 formulas calculated, 0.27 s | 2 operations, 1 rewrite, none calculated, 0.20 s |
| the production flow of `examples/production.rs` over the private workbook, which `plan` writes with the conversions before the deletions | 7 operations, 4 rewrites, 914 582 formulas calculated, 16.2 s | the same plan, 16.3 s |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| `Copy`, `Cut`, `Paste`, `FindReplace`, the operations on names and the operations on sheets (`AddSheet`, `DuplicateSheet`, `RenameSheet`, `DeleteSheet`, `MoveSheet`, `HideSheet`, `ShowSheet`) have no rule: they keep their order and stop every rule that would pass them. A `DuplicateSheet` stops all rules for the rest of the plan because the name of its copy is not known without running it. | M7 | Each one reads or writes the text of formulas, the names or the order of sheets, and a rule needs a proof of the same kind as the one for deletions; none is written. |
| A rule moves a conversion to values only past deletions that end the plan with nothing that makes formulas stale before or after them. Running in order calculates the formulas that the deletions leave stale in one pass before the conversion; a calculation that runs in another place splits that work, and formulas that read a stale one are not calculated again by a later pass, so the results differ (observed: `D1+D2` over a cell that a later deletion rewrote keeps its first result). | M4 | It is how `sheetrs-calc` treats formulas that read stale ones; the calculation that `LibreOffice` runs for them is not measured. |
| `Caches::Verified` costs two calculations of a copy of the workbook, which is more than the conversion saves in a workbook with many formulas. | M7 | The check has to be cheaper than a calculation to pay; the cone of the converted formulas is not enough to prove the caches fresh. |
| The planner takes the formulas of the workbook as it was read: a conversion moves only when the operations before it are deletions, hiding, showing, selections, searches, conversions, `Clear` and calculations. | M7 | Any operation that writes formulas, names or sheets would need the dependencies of the workbook at that place, which the planner does not build. |
