# Clear

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`Operation::Clear`, on the references of an expression, see [references](references.md)).

## Observations

| Behaviour | Test |
| --- | --- |
| Clear empties the numbers, texts and formulas of the cells a reference covers, as `clearContents` with the value, date, text and formula flags does, and moves nothing. | `clearing_range_empties_cells` in `sheetrs-ops` (oracle) |
| Clear empties numbers, texts and formulas of the range and leaves the cell in place with its style. | `clearing_a_range_empties_its_values_and_formulas`, `clearing_a_range_calculates_again_the_formula_that_read_it`, `clearing_a_range_keeps_the_style_of_its_cells`, `clearing_a_range_leaves_the_cells_outside_it` in `sheetrs-ops` |
| With `notes`, clear also removes the notes of the cells of the rectangle, as the flag `ANNOTATION` of `clearContents` does; without it they stay. | `clearing_cells_with_their_notes_removes_the_notes`, `clearing_cells_without_their_notes_keeps_the_notes` in `sheetrs-ops` |
| The formulas that read a cell of the rectangle, whatever sheet they are in and whether the cell held something, are calculated again, with those that read them, and so are the ones that only use the place of the reference (`ROW(A1)`, `ROWS(A1:B2)`); the rest keep the result that the file cached. | `clearing_marks_other_sheets_stale` in `sheetrs-ops` and `formulas_are_stale_after_structure_edits_as_in_the_oracle` (oracle, the clears of formulas, of an empty cell, of numbers and of another sheet, with results that no formula gives) |
| The cells outside the range keep their values. | `clearing_a_range_empties_its_values_and_formulas`, `clearing_a_range_calculates_again_the_formula_that_read_it`, `clearing_a_range_keeps_the_style_of_its_cells`, `clearing_a_range_leaves_the_cells_outside_it` in `sheetrs-ops` |
| A rectangle that cuts an array formula is refused and nothing changes; one that covers it whole removes it. | `clearing_part_of_an_array_is_refused`, `clearing_a_whole_array_removes_it` in `sheetrs-ops` |
| A reference that covers cells on a sheet that is not there is `Error::NoSuchSheet`; a reference of no columns or rows covers none and changes nothing. | `clearing_a_missing_sheet_is_reported`, `clearing_cells_of_a_missing_sheet_is_reported` in `sheetrs-ops` |
| A defined name stands for the range it points at, which is one reference to cells of any sheet, with its corners in either order; a run of sheets stands for its first sheet and a reference without sheet is in the first sheet. | `clearing_name_empties_range` in `sheetrs-ops` (oracle, through `XNamedRange.getReferredCells`) and `a_run_of_sheets_takes_a_bare_reference_in_the_first_sheet` and `clearing_a_name_of_another_sheet_empties_its_range` in `sheetrs-ops` |
| A name is looked up in its own scope only: `NameRef::sheet` set is the name of that sheet, even when the workbook has the same name, and `None` is the name of the workbook; a name that the scope does not have is `Error::NoSuchName`. | `clearing_name_empties_range` and `the_oracle_refuses_to_clear_a_name_that_is_not_a_range`, `the_model_refuses_to_clear_a_name_that_is_not_a_range` in `sheetrs-ops` (oracle) and `name_lookup_own_scope_only` in `sheetrs-ops` |
| A name that is not exactly one reference to cells that are in the workbook (several areas, a formula, a constant, `#REF!`, a sheet that is not there, another name) is `Error::NotARange`, as the oracle gives no cells for it; the workbook stays as it was. | `the_oracle_refuses_to_clear_a_name_that_is_not_a_range`, `the_model_refuses_to_clear_a_name_that_is_not_a_range` in `sheetrs-ops` (oracle) and `non_reference_name_refused` and `a_selection_with_a_name_that_is_not_a_range_is_refused_before_clearing`, `a_selection_clears_the_range_of_a_name` in `sheetrs-ops` |

## Deliberate differences

The maintainer decided on 2026-11-26 to keep these differences from the oracle: what the oracle does leads to an invalid workbook or to a change that nobody asked for.

| Difference | Why |
| --- | --- |
| A rectangle that reaches part of an array formula is `Error::ArrayFormula` and nothing changes; `clearContents` raises nothing in the oracle and leaves the array as it was (`clear_middle_cell` and `clear_whole_array` in `array_edit_observations.tsv`). | The workbook is the same, and the error tells the caller that nothing was cleared (`clearing_part_of_an_array_is_refused`, `clearing_a_whole_array_removes_it` in `sheetrs-ops`). |

## Open defects

None known.
