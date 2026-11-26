# Copy, Cut and Paste

`Operation::Copy` and `Operation::Cut` of `sheetrs-ops` take the references that an expression gives,
and `Operation::Paste` starts at the first cell of the one reference that its expression gives (any other
number is `Error::NotOneReference`). A sheet and a defined name are taken as [references](references.md)
says: `Cut` does not take a literal name; the cells that a name points at, reached through `select` or
`offset`, are cells. Observed through
`sheetrs-testkit` with LibreOffice 26.8 (`.uno:Copy`, `.uno:Cut` and `.uno:Paste`), in one document
and, with two documents open, from one to the other.

## The clipboard

`Clipboard` is a handle to a clipboard. `Clipboard::global()` is a handle to the one of the process,
which every workbook, thread and plan shares, and `Clipboard::new()` is one that no other handle
reaches (tests and independent plans). A clone of a handle is another handle to the same clipboard.
`apply` and `execute` use the global one; `apply_in` and `execute_with` take the handle to use.
Tests and plans that run at the same time use `execute_with` or `apply_in` with `Clipboard::new()`,
or they overwrite each other's snapshot.

What `Copy` and `Cut` put on the clipboard is a snapshot that holds what a paste reads and nothing of
the workbook it came from: the values, formulas as text, styles, formatted texts and array formulas
of the cells, the names of the sheets of the workbook and of its defined names as text, and the
grammar of its formulas. A paste in another workbook, or of a copy, reads only the snapshot, so the
workbook it came from can change or be gone (tests: `source_edit_after_copy_keeps_paste`).
A cut also keeps `Workbook::structure_fingerprint` of its workbook right after the cells were
emptied; it covers the names and order of the sheets, the places and texts of the formulas, array
areas and defined names, and not the values the cells hold nor the cells without a formula, so a
calculation, or a value written or emptied, does not change it. A paste in that workbook rewrites the formulas that read the cells only while the fingerprint
is still the one of the workbook. Otherwise (rows inserted or deleted, a sheet moved, a formula
replaced, any other change of that structure between the `Cut` and the `Paste`) it writes the
block with the styles, formatted texts and arrays it had, the references that cover only cells of
the block following them and every other reference reading what it read, and rewrites no formula of
the workbook. It never fails for a reference or a name (tests:
`cut_after_rows_change_arrives_intact`,
`cut_after_change_keeps_outside_reads_styles`,
`cut_keeps_reading_outside_after_change` and
`plan_cut_follows_after_calculation_or_find`).
The next `Copy` or `Cut`, in any workbook, replaces the snapshot; a paste does not empty it.

- `Copy { target }` and `Cut { target }` put the cells that `target` covers on the clipboard: values,
  formulas, styles, formatted texts and array formulas.
- `Paste { target }` writes the clipboard with its first cell at the first cell of `target`, in any
  sheet of any workbook. For a row (or a column) it is the first cell of the row (or column).
- What `Paste` writes replaces what it covers: the cells that the clipboard holds empty empty the
  cells they cover, and the styles are those of the clipboard when the workbook is the one the cells
  come from (a copy, or a cut whether or not the workbook changed since); in another workbook the
  styles are not written.
- Pasting in the workbook the cells come from is as described in the first rows of the table below.
  Pasting in another workbook (`Workbook::identity` tells them apart; a clone is another workbook)
  is described in the rows that start with "In another workbook".

## What can make a paste fail

The clipboard keeps its snapshot after a refused paste, and a cut keeps waiting for its paste. The
cells that a `Cut` emptied stay empty: a refused paste does not undo the cut. The errors that are
found before anything is written leave the workbook that is pasted into as it was; the two found
while writing are marked below.

| Error | When | What the workbook holds |
| --- | --- | --- |
| `PasteOutOfRange` | The cells do not fit the sheet from the first cell of `target`. | Unchanged. |
| `ArrayFormula` | The rectangle the cells would cover cuts an array formula of the destination. | Unchanged. |
| `NoSuchSheet` | The sheet of `target` is not in the workbook. | Unchanged. |
| `UnsupportedReference` | `target` is a defined name. | Unchanged. |
| `NotOneReference` | `target` gives no reference or several. | Unchanged. |
| `SharedFormula` | A shared formula that the paste has to read (the formulas that follow a cut) cannot be read; found before writing. | Unchanged. |
| `SharedFormula` | The shared formulas of a sheet that the paste writes in cannot be written out; found while writing. | A paste that makes the formulas follow a cut puts back a copy of the workbook taken before writing; any other paste may have written some shared formulas out as the text they stand for, which keeps the content. No test reaches it. |
| `UnsupportedPaste` | A special paste that is not modelled: see the open defects. | Unchanged. |
| `ExternalReference` | Only in another workbook: a formula reads a sheet other than the one the cells came from, or that sheet outside the block, or a defined name that the destination does not define. Never in the workbook the cells come from. | Unchanged. |
| `Limit` | A text does not fit the tables of the workbook (the capacities that `sheetrs_core::LimitError` names); found while writing. | As for the second `SharedFormula`. No test reaches it. |

A paste refused after a `Cut` leaves the snapshot on the clipboard, so the cells that the cut emptied
can be pasted again elsewhere, in the workbook they came from or in another one.

The other errors are tested in `ops.rs`: `oversized_paste_refused`,
`missing_target_refused_clipboard_kept`, the two array tests,
and `another_workbook_refuses_sheet_or_name_reads` (which
also shows that the cut stays pending). The refusals of `UnsupportedPaste` are tested in `paste_special.rs`, which also checks that the workbook is unchanged. The failures of `SharedFormula` and `Limit` have no test.

## Observations

| Behaviour | Test |
| --- | --- |
| A copy pastes its formulas as they read from the new place: relative references move with the cells, absolute ones stay, and the sheet of a reference is kept. | `copy_formulas_read_new_place` (scenario `copy_same_sheet`) in `sheetrs-ops` (oracle) and `copy_formulas_read_new_place` in `sheetrs-ops` |
| Pasted in another sheet, a reference that names no sheet reads the cell of the sheet it is pasted in; one that names a sheet keeps it and moves with the cells. | scenario `copy_other_sheet` of the same oracle test, and `copy_other_sheet_reads_sheet` in `sheetrs-ops` |
| A copy that overlaps its own source pastes the cells as they were copied; the clipboard stays after a paste, so it pastes again, in any sheet. | scenarios `copy_overlap` and `copy_twice` of the same oracle test |
| A copy keeps the source as it was and what reads it. | `copy_formulas_read_new_place` in `sheetrs-ops` |
| A cut empties its cells at once, with their styles and formatted texts; the formulas that read them keep their text until the paste, and every formula of the workbook is marked to calculate again. | scenario `cut_same_sheet` of `cut_empties_cells_readers_follow_paste` in `sheetrs-ops` (oracle) and `cut_empties_cells_readers_follow_paste` in `sheetrs-ops` |
| At the paste of a cut, the references that cover only cells of the cut follow them, absolute ones included, in the formulas of every sheet and in the defined names; one that covers other cells too, or a range of sheets, stays. | same oracle test (scenarios `cut_same_sheet`, `cut_one_cell`, `cut_a_range_of_sheets`, `cut_a_cell_inside_a_range_of_sheets`) |
| The cells that were cut keep their references to cells outside the cut; the references they have to cells of the cut follow the cells. | scenario `cut_same_sheet` of the same oracle test |
| Cut to another sheet, the references that follow name the sheet the cells go to, and a formula that moves to another sheet names the sheet it was in where its reference named none. | scenarios `cut_other_sheet` and `cut_a_formula_to_another_sheet` of the same oracle test, and `cut_other_sheet_names_sheet` and `cut_formula_other_sheet_keeps_reading` in `sheetrs-ops` |
| A second paste of what was cut is a copy of the cells as they were cut, with their formulas as they were then; what reads the cells followed them once. | scenario `cut_same_sheet` (paste at `A12`) of the same oracle test, and `second_cut_paste_copies` in `sheetrs-ops` |
| Cutting onto the same place changes nothing; a destination that overlaps the source moves the cells. | scenarios `cut_in_place` and `cut_overlapping` of the same oracle test |
| A formula that reads a cell that a paste overwrites keeps reading it. | scenario `cut_over_a_cell_that_is_read` of the same oracle test |
| A paste replaces the cells it covers, the ones that the clipboard holds empty included, and their styles; a source without a style takes the style off what it covers; a cut moves the styles. | `paste_replaces_cells_moves_styles` in `sheetrs-ops` (oracle) and `paste_replaces_cells_styles` in `sheetrs-ops` |
| Rows and columns copied or cut are pasted whole from the first cell of the line; a paste that does not fit the sheet from where it starts is refused as `Error::PasteOutOfRange`, the oracle does nothing, and the workbook stays as it was. | `whole_rows_columns_paste_first_cell` in `sheetrs-ops` (oracle, with scenario `paste_beyond_the_sheet` in `paste_leaves_hidden_rows_unchanged`) and `whole_lines_paste_first_cell` and `oversized_paste_refused` in `sheetrs-ops` |
| A cut of whole rows or columns makes the references to whole lines that lie inside them follow, and the ones to other lines stay. | scenarios `cut_a_column`, `cut_a_row` and `cut_cells_that_read_whole_lines` of the same oracle test |
| The hidden rows of the source are copied and cut with the rest, and no row of the destination is hidden or shown by a paste. | scenarios `copy_over_hidden_rows` and `cut_hidden_rows` of `paste_leaves_hidden_rows_unchanged` in `sheetrs-ops` (oracle) |
| A whole array formula is copied or cut with its area; a paste over a whole array replaces it, and one over a part of it is refused (`Error::ArrayFormula`, the oracle does nothing). | `sheet_ranges_arrays_copy_cut` in `sheetrs-ops` (oracle) and the two array tests of `sheetrs-ops` |
| A copy shifts the relative references of a range of sheets as it does the others, and a cut leaves them as they are. | scenarios `copy_a_range_of_sheets` and `cut_a_range_of_sheets` of the same oracle test |
| The shared formulas that are copied or cut are read as the formulas they stand for; the sheet that a cut empties or that a paste writes is written out without shared groups. | `shared_formulas_copy_cut_expanded` in `sheetrs-ops` |
| A reference that leaves the sheet when copied is `#REF!`. | `reference_leaving_sheet_errors` in `sheetrs-ops` |
| A paste with an empty clipboard, and a copy of a reference that covers no cell, change nothing; a reference to a sheet that is not there, or a defined name, is refused and the clipboard keeps what it held. | `empty_clipboard_pastes_nothing` and `missing_target_refused_clipboard_kept` in `sheetrs-ops` |
| `execute` calculates before a replacement by values that follows a paste, and `Cut` and `Paste` make the next replacement calculate again. | `plan_calculates_paste_before_values` in `sheetrs-ops` |
| In another workbook, a copy and a cut write the formulas as they read from the new place: the references to cells outside the block move as in a copy (relative ones with the cells, absolute ones stay), a reference that covers only cells of the block follows them, absolute ones included, and a reference that names a sheet and covers only cells of the block names the sheet the cells are pasted in. | scenarios `copy_to_another_document`, `cut_to_another_document`, `copy_what_reads_outside_the_block` and `a_sheet_of_the_block_in_the_other_document` of `copy_or_cut_into_another_document` and `block_sheet_name_becomes_paste_sheet` in `sheetrs-ops` (oracle), and `copy_into_another_workbook_rereads_references` and `block_sheet_name_becomes_paste_sheet` in `sheetrs-ops` |
| In another workbook, a formula that reads a defined name keeps reading the name of that workbook when it has one. | scenario `a_name_that_the_other_document_has` of the same oracle test, and `another_workbook_refuses_sheet_or_name_reads` in `sheetrs-ops` |
| A cut pasted in another workbook leaves the cells it was taken from empty and every formula that read them as it was, which keeps reading the empty cells; what was cut is then a copy, so a paste in the workbook it came from changes no formula that read the cells. | scenarios `cut_to_another_document` and `paste_back_in_the_source_after_a_cut_to_another_document` of the same oracle test, and `cut_into_another_workbook_leaves_source` in `sheetrs-ops` |
| A cut pasted first in its own workbook makes the formulas that read the cells follow them, and a later paste in another workbook writes the cells as they were cut. | scenario `paste_in_another_document_after_a_cut_pasted_in_the_source` of the same oracle test |
| What happens to the workbook the cells come from after the `Copy` does not change what is pasted, and the workbook may be dropped. | `source_edit_after_copy_keeps_paste` in `sheetrs-ops` |
| A sheet renamed between the `Cut` or `Copy` and the `Paste` does not stop the formulas from following a cut, and a copy and a cut name the sheet by its new name; the snapshot of the clipboard, and the structural fingerprint that tells whether the workbook is as the cut left it, follow the rename of a sheet of the workbook the cells come from (see [Rename](rename.md)). | `copied_block_follows_sheet_rename` in `sheetrs-ops` (oracle) and `cut_follows_after_sheet_rename` in `sheetrs-ops` |
| A cut pasted in its own workbook, left as the cut left it, makes the formulas follow; after rows were inserted or deleted, or a sheet moved, the paste rewrites no formula and writes the block with its styles and the references it had. A calculation, or a `Find` in a plan, between the cut and the paste does not stop the formulas from following. | `cut_left_workbook_still_follows` and `cut_after_rows_change_arrives_intact`, `cut_after_change_keeps_outside_reads_styles`, `cut_keeps_reading_outside_after_change` and `plan_cut_follows_after_calculation_or_find` in `sheetrs-ops` (not compared with the oracle) |
| In another workbook, a formula that names a sheet the cells did not have in their workbook is `#REF!`; the oracle gives `#REF!` as the result (its text, `''#$''.A10`, has no form in the model), and does not read the sheet of that name that the other workbook has. | `unknown_sheet_errors_other_workbook` in `sheetrs-ops`; the oracle result is read with a probe, not by a test |
| Sheet names are compared without regard to case. | `sheet_names_compare_ignoring_case` in `sheetrs-ops` |
| Every handle of the global clipboard reaches the same snapshot, a new clipboard is its own, and two workbooks of two threads can paste the same clipboard. | `global_clipboard_handles_share_contents` and `two_workbooks_share_clipboard` in `sheetrs-ops` |
| `Workbook::identity` is the same for a workbook while it is edited and put back, and different for each workbook and clone. | `restore_keeps_identity_clone_new` in `sheetrs-core` |
| `Workbook::write_block` replaces a rectangle by a block of cells, styles, formatted texts and arrays, and changes nothing when the rectangle cuts an array or the block holds a shared formula. | `crates/sheetrs-core/tests/blocks.rs` |
| `relocate` rewrites the references that follow a rectangle that moves. | `relocate::tests` in `sheetrs-formula` |
| Several references are one selection, as a selection of several areas is in `LibreOffice` (`.uno:Copy` over a `SheetCellRanges`): the cells they cover together, so a cell covered twice counts once and references that touch or overlap are one area, which is an ordinary copy that keeps the formulas, and a cut of it follows the cells as any other. The order in which the references are given does not matter. | `references_that_touch_or_overlap_are_one_area_that_keeps_its_formulas` and `several_areas_are_copied_and_not_cut` in `sheetrs-ops`; scenarios `areas_touching`, `areas_overlapping`, `areas_reversed` and `cut_touching_areas` of `several_areas_make_one_block` |
| Areas that cover the same rows go side by side, in the order of their columns, and areas that cover the same columns go one under the other, in the order of their rows, as one block that is pasted from its first cell. The block holds the values of the formulas and of the array formulas (an error stays an error), the styles and the number formats of the cells; a paste into another workbook writes the same. | `areas_that_cover_the_same_rows_go_side_by_side_as_values`, `areas_that_cover_the_same_columns_go_one_under_the_other`, `whole_columns_that_are_apart_go_side_by_side` and `the_block_of_several_areas_is_pasted_in_another_workbook` in `sheetrs-ops`; scenarios `areas_beside` and `areas_below` of `several_areas_make_one_block` |
| Areas that neither cover the same rows nor the same columns (two of other heights or widths, two apart in both directions, an L shape) are `Error::ClipboardAreas`, as are areas of more than one sheet, and the clipboard keeps what it held, as in the oracle, which does not take them. Several areas are copied and not cut: a cut of them is `Error::ClipboardAreas` and the cells stay. A formula of several areas that has no calculated result is `Error::NotCalculated`. | `areas_that_are_not_one_block_are_refused_and_the_clipboard_stays`, `areas_of_two_sheets_are_refused`, `several_areas_are_copied_and_not_cut` and `a_formula_without_a_result_cannot_be_copied_with_other_areas` in `sheetrs-ops`; scenarios `areas_misaligned`, `areas_of_other_heights` and `cut_several_areas` of `several_areas_make_one_block` |
| A special paste of the block of several areas with `transpose` or with an operation works on the block as one block; with `skip_empty`, which in the oracle gives `#VALUE!` in every cell, or with `shift`, which is not measured, it is `Error::UnsupportedPaste`. | `the_block_of_several_areas_is_pasted_special_as_one_block` and `skipping_empty_cells_and_shifting_are_refused_for_several_areas` in `sheetrs-ops` |
| A copy of no reference, or of references that cover no cell, changes nothing. | `nothing_to_copy_leaves_the_clipboard_as_it_was` in `sheetrs-ops` |
| `PasteSpecial` with the flags of strings, numbers, formulas and formats, and with `skip_empty`, leaves what the oracle leaves (`.uno:InsertContents` with `Flags` and `SkipEmptyCells`): the cells the flags do not take keep what they hold; a formula whose value is taken and whose formula is not becomes its value; the empty cells of the clipboard empty the cells they cover when numbers are taken and they are not skipped; formats alone change no value. | `everything_pastes_all`, `values_drop_formulas`, `values_formulas_both`, `formulas_only_keep_constants`, `text_only`, `numbers_only_empty_cells`, `dates_alone_paste_nothing`, `formats_only_keep_values`, `values_formats`, `skip_empty_keeps_cells` and `skip_empty_values` in `sheetrs-ops` |
| `PasteSpecial` with an operation (`Add`, `Subtract`, `Multiply`, `Divide`) combines each cell of the clipboard with the cell it covers: two numbers give the number; a number over an empty cell counts the empty cell as 0; an empty cell of the clipboard over a number counts as 0; a text of the clipboard leaves a number, a formula or a text as it was, and is written over an empty cell; a number or a formula of the clipboard leaves a text as it was; an empty cell over an empty one, a formula or a text changes nothing. | `add_numbers_wraps_formulas`, `subtract_numbers_wraps_formulas`, `multiply_numbers_wraps_formulas`, `divide_numbers_wraps_formulas`, `add_everything`, `kinds_add`, `kinds_subtract`, `kinds_multiply`, `kinds_divide`, `kinds_two_add`, `kinds_two_subtract`, `kinds_two_multiply` and `kinds_two_divide` in `sheetrs-ops` |
| A formula of the clipboard, or a formula that the cell holds, makes the cell a formula written with the operator: `7+(A6+B6)` for a number under a formula, `(SUM(A6:A7))+0` for an empty cell, `(1/0)+2` for a number over a formula and `(A1+1)+(1/0)` for two formulas; each formula is in parentheses and a number is not. | same |
| The operation over two numbers is the plain operation of two doubles, with no rounding of a result that is almost zero or almost a round number: `0.1` plus `0.2` is `0.30000000000000004`, `0.30000000000000004` minus `0.3` is `5.551115123125783e-17`, `1.0000000000000002` minus `1` is `2.220446049250313e-16`, `0.3` divided by `0.1` is `2.9999999999999996`. | `plain_float_add`, `plain_float_subtract`, `plain_float_multiply` and `plain_float_divide` in `sheetrs-ops` |
| A division of two numbers by zero, an empty cell of the clipboard included, is the error `#VALUE!`; a formula divided by zero is `#DIV/0!`. | `kinds_divide`, `kinds_two_divide` and `numbers_in_formulas_divide` in `sheetrs-ops` |
| A number written in a formula keeps its sign (`(2+3)+-2.5`, `(2+3)--2.5`), has no exponent and keeps its decimals (`0.0000001`). The oracle writes `1E+021` for 1e21; the model refuses the numbers it cannot write the same (more than fifteen significant digits, a magnitude of 1e15 or more or below 1e-7 and not zero) with `Error::UnsupportedPaste`. | `numbers_in_formulas_add`, `numbers_in_formulas_subtract`, `numbers_in_formulas_divide` and `huge_number_in_formula_refused` in `sheetrs-ops` |
| `skip_empty` changes nothing when there is an operation. | `add_ignores_skip_empty` in `sheetrs-ops` |
| `PasteSpecial` with `transpose` writes the block with its rows and columns exchanged. The references of a formula keep the distance to the cell with rows and columns exchanged when both coordinates are relative, ranges included (`A1+B1` becomes `A6+A7`, `SUM(A1:A2)` becomes `SUM(A6:B6)`, `Z1*A1` read from `C2` is `A31*A6` from `B8`); with one coordinate absolute the absolute one stays and the relative one keeps its distance along its own axis (`$B1` becomes `$B5`, `Z$9` becomes `AB$9`); with both absolute the reference stays. | `transpose_all`, `transpose_values`, `transpose_formulas_exchange_distances`, `transpose_values_of_reads`, `mixed_references_keep_axis`, `transpose_rectangle`, `add_transposed` and `transpose_rectangle_adds` in `sheetrs-ops` |
| Without `transpose` the same formulas move as in a copy. | `copy_keeps_reads` and `mixed_references_copy` in `sheetrs-ops` |
| `PasteSpecial` with `shift` pushes away the cells that the paste covers instead of replacing them: with `Down` the cells of the columns of the paste, from its first row, move down by its height (the other columns stay); with `Right` the cells of the rows of the paste, from its first column, move right by its width. A transposed paste pushes by the exchanged size. The flags, `skip_empty` and an operation then act over empty cells. | `shift_down_makes_room`, `shift_right_makes_room`, `shift_down_values_only`, `shift_right_formulas_only`, `shift_down_skip_empty`, `shift_down_transposed`, `shift_down_by_rows_copied`, `shift_right_by_columns_copied`, `shift_down_by_columns_transposed`, `shift_right_by_rows_transposed`, `shift_down_from_inner_column`, `shift_right_from_inner_column` and `shift_then_operation_over_empty_cells` in `sheetrs-ops` |
| A shift is made only while no formula of the workbook is in the cells that move or reads any of them, and the workbook defines no name; any other case is `Error::UnsupportedPaste`. A cell that would leave the sheet is `Error::PasteOutOfRange`. | `shift_refuses_formulas_that_read_moved_cells`, `shift_refuses_defined_names`, `shift_keeps_formulas_that_read_other_cells` and `shift_past_sheet_refused` in `sheetrs-ops` |
| An operation, a transposition or a shift over a cut, or over a copy of another workbook, is `Error::UnsupportedPaste`; so is an operation that does not take strings, numbers and formulas, one over a boolean or an error, and a transposed formula that reads a sheet, whole lines or a range with an absolute coordinate. | `cut_and_other_workbooks_refuse_new_options`, `operation_needs_all_kinds`, `operation_refuses_boolean_and_error` and `transpose_refuses_unmeasured_reads` in `sheetrs-ops` |
| A copy takes the whole of an array formula whose first cell the rectangle holds, so that the block is as large as the array, and leaves out the cells of an array whose first cell it does not hold; a cut that covers only a part of an array is `Error::ArrayFormula` and the clipboard stays as it was. | `sheet_ranges_arrays_copy_cut` in `sheetrs-ops` (oracle) and `array_copy_cut_take_whole_area` in `sheetrs-ops` |
| A copy or a cut of whole columns gives the columns where it is pasted the widths of the ones copied, and one of whole rows the heights, a line without a size of its own giving the default size; a copy of cells carries none and a cut leaves the sizes of its source where they were. A special paste carries none; it is not measured. | `copying_whole_lines_carries_their_sizes` in `sheetrs-ops` (oracle) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| Dates are not told from numbers by the flags of a special paste (they need number formats). | M4 | The model has no number formats to tell them. |
| The results of an operation over only values, only texts or only formulas are recorded (`kinds_add_values`, `kinds_add_text` and `kinds_add_formulas` in `paste_special_observations.tsv`) and are odd, with cells that change although nothing was pasted over them; they are not modelled. | M4 | The rule is not known. |
| An operation, a transposition or a shift over a cut or over a copy of another workbook, a transposed formula that reads a sheet, whole lines or a range with an absolute coordinate, a shift in a workbook that has names, formulas in the cells that move or formulas that read them, and an operation over a boolean or an error are `Error::UnsupportedPaste`. | M4 | They were not measured; the oracle rewrites the references of a shift as it does for an insertion of cells. |
| The values of `MoveMode` that insert whole rows or columns with the paste, or shift nothing, are not modelled. | M4 | Only the shift of cells down and right is a choice of the dialog of the command. |
| A special paste over or of an array formula is `Error::UnsupportedPaste`. | M4 | It needs a probe of what the oracle leaves of a partly pasted array. |
| The references that the model carries without reading (conditional formats, data validations and what else the part of the sheet around its cells holds) do not follow a cut. | M3 | They need `relocate` over the formulas of that text, as `frame::adjust` does for insertions and deletions. |
| A relative reference that leaves the sheet when pasted is `#REF!` in the model; the oracle writes the error for each coordinate of the reference, and no test compares that text. | M3 | The printer has no form for a reference with one coordinate lost. |
| A target that is a range larger than the clipboard is read only at its first cell; no test measures what the oracle does with it. | M3 | It needs a probe of the repeat of the clipboard over a selection and a decision on how a plan names it. |
| Notes, merged cells, conditional formats and validations of the cells copied or cut are outside the model, so they are not copied or moved. | M3 | The model has no counterpart for them. |
| The formulas of every sheet are marked to calculate after a cut or a paste, where the oracle calculates only the dependents of the cells. | M3 | `Clear` and `ToValues` already flag only the readers of the cells they change (`sheetrs_calc::formulas_that_read`); a cut and a paste also move formulas and rewrite what reads them, and the rule of the oracle for those has no scenario with results that no formula gives (as `stale_after_structure_edits` has for lines, sheets, clears and conversions). |
| A paste whose text does not fit the tables of the workbook (`Error::Limit`) leaves the workbook with the content it had, as the table of errors says (a paste that makes no formula follow may leave the shared formulas of the sheet written out as text); no test makes the limit fail. | M3 | The capacities are those that `sheetrs_core::LimitError` names, fixed by the types of the store; no workbook a test can build reaches them, and making them configurable for a test would add a setting that nothing else needs. |
| What the oracle does with a paste after operations between the `Cut` or `Copy` and the `Paste` (rows inserted or deleted, sheets moved or deleted) is not measured; the model pastes the snapshot and, for a cut whose workbook changed, rewrites no formula. A deletion of a sheet has no operation yet, so only insertions, deletions and a sheet move are tested; a rename of a sheet is measured (see below). | M3 | The probe has to run the operations between the two commands, and the plan needs an operation that deletes sheets. |
| In another workbook the styles of the cells are not written, where the oracle writes them (a background of the copied cells is on the pasted ones). | M3 | The styles are numbers of the package they come from; carrying them needs the definitions of those styles added to the styles of the package that is pasted into. |
| A paste of a cut in its own workbook after a change of the structure does not examine the defined names the formulas read: a name that was scoped to the sheet the cells came from, or deleted since the cut, is read as it is by the text of the formula in the sheet pasted into. | M3 | No test builds a name scoped to a sheet, or deletes one, between the two commands, and the oracle has not been probed for them. |
| `Workbook::structure_fingerprint` is a pass over every cell, run by each `Cut` and by each paste of a cut in its own workbook. | M7 | The vectorized core can keep a counter of the changes that move coordinates, which a pass over the cells does not need; the cost has not been measured on the production workbook. |
| In another workbook a formula that reads another sheet, or its own sheet outside the block, or a defined name that the workbook lacks, is `Error::ExternalReference`: the oracle pastes it, writing the reference as one to a document with no name (`''#$'S2'.A10`, whether the other workbook has a sheet `S2` or not) and creating the name in the other document, over the cells of the block when it reads them. | M3 | The formula tree has no reference to another document, and a name created in the other workbook needs the same rule for the names that read cells outside the block, which no test measures. |
| A reference that covers only cells of the block and has one absolute axis (`$A1`) is made to follow them in another workbook; no test measures it. | M3 | The probe has to read a reference with one absolute axis. |
| Cells pasted between a workbook in XLSX grammar and one in ODS grammar are translated by reading and printing each formula; no test pastes between the two. | M3 | The bench needs a workbook loaded from ODS in the pair. |
| A formula text that cannot be read (not parsed, or an ODS text without `of:=`) stays as it is in a cut or a copy, without an error. | M3 | It needs a decision on whether such texts exist in a loaded workbook. |
| A paste of a cut moves the names it rewrites to the end of the list of names, and reads the references without sheet of a name of the workbook as of the first sheet; the oracle is not compared on either. | M3 | The bench has no case with names that read cells of the cut block without a sheet. |
| No test cuts cells into or from a sheet whose name needs quotes (`My Sheet`, `O'Brien`). | M3 | The filter of the formulas that follow depends on the quoted text, and no case builds one. |
