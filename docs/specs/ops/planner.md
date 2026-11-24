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
| `Find`, `FindReplace`, `Copy`, `Cut`, `Paste` and `PasteSpecial` with cells, rows or columns as target have no meaning in the original frame: they are refused with `Error::FrameUnsupported` and the number of the operation. So is an `AddName` that comes after a deletion or insertion of lines (its expression holds coordinates that the planner does not translate), and any operation whose lines or cells, once translated, do not fit the numbers of rows and columns of an operation. | `original_frame_refuses_cell_find`, `original_frame_refuses_what_it_cannot_translate`, `original_frame_refuses_numbers_past_u32` |
| An error of a planned run names the first operation of the list that was given which the failing step stands for. | `failure_names_written_operation` |

## Rules

Each rule is checked by comparing, on random plans, the workbook, the selection and whether the run
failed, between the plan in order and the planned one. The plans are drawn from a seeded generator
over three sheets with formulas of the kinds that read cells, whole rows and columns, other
sheets, ranges of sheets, a defined name, `SUBTOTAL`, `ROW`, `INDIRECT` and `IF`, among them
formulas whose result is a text that comes from another sheet or depends on hidden rows
(`IF(S2!A1>1,"x","y")`, `IF(SUBTOTAL(103,A1:A8)>3,"x","y")`, `IF(INDIRECT("A1")>1,"x","y")`),
with hidden rows and with caches that are fresh, stale or wrong; a failing plan is shortened by
dropping operations until it no longer fails. Plans in which a formula reads itself are not
compared: what such a formula holds depends on how many times it was calculated. The search is
longer with `SHEETRS_LAZY_SEEDS` (how many seeds) and `SHEETRS_LAZY_FROM` (the first one, to run a
failing seed again), which reach the container through `scripts/run.sh env NAME=value cargo test`.

| Behaviour | Test |
| --- | --- |
| Deletions of rows (or of columns) of the same sheet that follow each other fuse into one operation: the lines they delete, found in the workbook as it was read, are joined and written once. | `same_sheet_deletes_fuse`, `deletions_only_match_order` |
| Deletions of other sheets and hiding of columns are passed by the fusion, and so is `Clear` of other sheets. | `deletes_fuse_past_other_sheet`, `long_plans_match_order` |
| A selection is valid only for the operation that follows it, so nothing crosses a `Select` or a `Find`, whatever sheet or axis it names: the operations on both sides keep their place and do not fuse. | `select_blocks_delete_moves`, `find_blocks_delete_moves`, `find_blocks_hiding_moves` |
| Sheet names are compared without regard to case where the rules compare them, and an operation that names a sheet in another case is of no rule, so it stops the fusion. | `unicode_sheet_names_keep_order` |
| A `Find` that reads the sheet that loses lines, or hides rows that its formulas depend on, keeps its order. | `find_keeps_order_past_read_sheet_delete`, `find_keeps_order_past_hiding_it_reads`, `find_keeps_order_past_hiding_through_indirect` |
| Runs of lines that do not touch fuse into one deletion of several runs (`DeleteRowRuns`, `DeleteColumnRuns`), which rewrites each formula once and leaves what deleting the runs one by one from the last to the first leaves. | `disjoint_deletes_make_runs`, `runs_equal_deletes_one_by_one` |
| An insertion of lines, a `Find` that reads the sheet that loses lines and any operation that the rules do not name stop a fusion: the order is kept. | `insertion_stops_fusion`, `find_keeps_order_with_deleted_sheet` |
| Hiding and showing of the same lines of a sheet fuse into the operations that leave the last state of each line. Hiding and showing of rows, which mark stale the formulas that depend on hidden rows whenever the hidden rows change, fuse in opposite directions, and pass deletions and insertions of lines and other hiding of rows, only when no formula of the workbook depends on hidden rows. | `hidden_runs_fuse`, `hiding_keeps_order_when_formulas_read_it` |
| A `Calculate` followed by a `Calculate` or a `CalculateAll` is dropped, and so is a `Calculate` that ends the plan, which `execute` follows with its own calculation, unless the workbook iterates circular formulas: then each pass starts from the values the last one left, and every calculation is kept. | `calculations_fuse_and_trailing_goes`, `calculations_kept_when_iterating` |
| Conversions to values of rectangles that overlap or touch with the same rows or columns fuse into one, only when the cached results are the calculated ones: running in order calculates between them the formulas that read the first rectangle, which the second then converts, so with results that are wrong the fused conversion would leave other values. | `conversions_fuse` and `long_plans_match_order` |
| A conversion to values that ends the plan goes before the deletions when no formula it converts, nor any formula those read, reads a line that a deletion removes or depends on the place of cells (`ROW`, `COLUMN`, `INDIRECT`, `OFFSET`, `SHEET`, volatile functions, unread formulas) or on the hidden rows, and the rectangle is in one piece before the deletion. The cells it converts are then not written again by the deletions. | `conversion_goes_before_deletion`, `rules_fire_on_random_plans`, `long_plans_match_order` |
| It stays where it is when a deletion removes a line that the formulas it converts read. | `conversion_stays_after_read_deleted` |
| It goes before the deletions only when no formula is stale and the cached results are the calculated ones; `Caches::Verified` refuses at once when a formula is stale and otherwise calculates a copy of the workbook, incrementally and completely, and compares every cell of the copy with the original (value to the bit, formula and stale mark); `Caches::Trusted` takes the caller's word. With stale formulas or wrong caches the order is kept. | `conversion_stays_with_stale_caches` |

## Measured

`cargo run --release -p sheetrs-ops --example lazy_metrics` runs the same operations in order and
planned, over three sheets of 20 000 rows with two formula columns each (`Caches::Trusted`), and
checks that both leave the same workbook. It prints the operations applied, the passes over the
formulas that deletions make (`rewrites`), the calculations, the formulas calculated and the time;
the counts below are the ones it prints, and the time depends on the machine.

| Plan | In order | Planned |
| --- | --- | --- |
| three deletions of columns of one sheet, 40 deletions of one row in turn in the three sheets, one conversion of two columns | 44 operations, 43 rewrites, 119 920 formulas calculated | 5 operations, 4 rewrites, 119 920 formulas calculated |
| three deletions of columns, one conversion of the two formula columns, which read only columns that are kept | 4 operations, 3 rewrites, 40 000 formulas calculated | 2 operations, 1 rewrite, none calculated |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| `Copy`, `Cut`, `Paste`, `FindReplace`, the operations on names and the operations on sheets (`AddSheet`, `DuplicateSheet`, `RenameSheet`, `DeleteSheet`, `MoveSheet`, `HideSheet`, `ShowSheet`) have no rule: they keep their order and stop every rule that would pass them. A `DuplicateSheet` stops all rules for the rest of the plan because the name of its copy is not known without running it. | M7 | Each one reads or writes the text of formulas, the names or the order of sheets, and a rule needs a proof of the same kind as the one for deletions; none is written. |
| A rule moves a conversion to values only past deletions that end the plan with nothing that makes formulas stale before or after them. The formulas that read a stale one are calculated by the same pass, so a calculation in another place splits that work only for formulas that read what the conversion rewrites; the fusion of calculations leans on the second pass finding nothing stale, which the random plans show and no rule proves. | M3 | The random plans of `short_plans_match_order` and `long_plans_match_order` (30 000 seeds each, `SHEETRS_LAZY_SEEDS`) agree with running in order; a proof of the rules over the conversions needs the dependencies at each place, which the planner does not build. |
| `Caches::Verified` costs two calculations of a copy of the workbook and holds the workbook twice in memory, which is more than the conversion saves in a workbook with many formulas and can pass the memory of the process in a large one (`Caches::Trusted` avoids both). | M7 | `sheetrs_calc::recalculate` writes the results into the workbook it is given and the model cannot share its tables between two workbooks, so a copy is the only way to calculate without changing the original; the cone of the converted formulas is not enough to prove the caches fresh. |
| The planner takes the formulas of the workbook as it was read: a conversion moves only when the operations before it are deletions, hiding, showing, conversions, `Clear` and calculations. | M7 | Any operation that writes formulas, names or sheets would need the dependencies of the workbook at that place, which the planner does not build. |
