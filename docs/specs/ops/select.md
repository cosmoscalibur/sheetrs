# Select

`Operation::Selected` of `sheetrs-ops` is one step: the references that its `sources` build, in the
order given, and the action done to every one of them (`SelectedAction::Clear` or
`SelectedAction::ToValues`). A source is `Source::References`, which the caller names, or
`Source::Find`, which adds one reference per cell that [Find](find.md) finds. Nothing can come
between the references and the action, because they are the same operation: what a selection names
is read when the action runs, so it cannot name places that another operation moved.

## Observations

| Behaviour | Test |
| --- | --- |
| The references of the sources add up in the order given, and the action is done to all of them. | `sources_add_up_in_one_step` in `sheetrs-ops` (`tests/selection.rs`) and `sources_of_a_selection_add_up` in `sheetrs-ops` (`tests/ops.rs`) |
| `Source::Find` adds the cells it finds, and the action acts on them. | `find_feeds_selection` in `sheetrs-ops` (checks the references and the cells cleared) and `find_source_adds_the_cells_it_finds` |
| `SelectedAction::ToValues` turns the formulas of the references into values and leaves the others. | `selection_converts_formulas_values` in `sheetrs-ops` |
| A selection with no source changes nothing. | `empty_selection_changes_nothing` in `sheetrs-ops` |
| Every reference is checked before anything changes: a reference to a sheet that is not there, or a defined name that is not defined or not one range, leaves the workbook as it was. | `a_source_that_fails_leaves_the_workbook_as_it_was`, `selection_refuses_missing_sheet_before_acting`, `unclearable_selection_changes_nothing` and `unconvertible_selection_changes_nothing` in `sheetrs-ops` |
| A defined name is read when the action runs: `Clear` empties the range it points at, and a name that is not defined or not one range is `Error::NoSuchName` or `Error::NotARange`. | `selection_name_range_checked_first` in `sheetrs-ops` |
| `execute` calculates before a selection, as it does before `ToValues`, since a `Find` reads the calculated results and the action converts them. | `plan_calculates_before_values_conversion` in `sheetrs-ops` |
| In a plan, the selection reads the sheet as the operations before it left it, and the error of a step that fails comes as `Error::Operation` with the place of that step. | `selection_in_a_plan_reads_the_sheet_after_the_deletions_before_it` and `the_step_that_fails_is_named_in_a_plan` in `sheetrs-ops` |
| The planner moves no operation across a selection, so the step stays between the operations that were before and after it. | `selection_blocks_delete_moves`, `find_blocks_delete_moves` and `find_blocks_hiding_moves` in `sheetrs-ops` |

## Open defects

| Stage | Depends on | Why it is open |
| --- | --- | --- |
| M3 operations | the clipboard operations, which name their own target | The actions on a selection are `Clear` and `ToValues`. Deleting or hiding lines, `Copy`, `Cut`, `Paste` and `PasteSpecial` take their own coordinates and cannot act on a selection. |
| M3 operations | `plan` | `plan` finds the headers by itself and does not build `Operation::Selected` steps. |
