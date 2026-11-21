# Select

`Operation::Select` and `Operation::Find` of `sheetrs-ops` fill a `Selection` that the
operations on a selection (`ClearSelected`, `ToValuesSelected`) act on. `Select` and `Find` do not
change the workbook.

## Observations

| Behaviour | Test |
| --- | --- |
| `Select` adds its references after the ones already selected, in the order given. | `the_selection_collects_references_in_order_and_refuses_a_missing_sheet` in `sheetrs-ops` |
| `Select` of a reference to a sheet that is not there is `Error::NoSuchSheet` and the selection stays as it was. | same |
| `Find` adds one reference per cell it finds, in the order of the visit, and the operations on the selection act on them. | `find_feeds_the_selection_that_the_operations_on_a_selection_act_on` in `sheetrs-ops` |
| `ToValuesSelected` turns the formulas of the selected references into values and leaves the others. | `the_selection_turns_its_formulas_into_values` in `sheetrs-ops` |
| `execute` keeps one selection for the whole plan and calculates before `ToValuesSelected`, as it does before `ToValues`, and before `Find`, which reads the calculated results. | `a_plan_calculates_before_it_turns_the_selection_into_values` in `sheetrs-ops` |
| A deletion moves the references of the selection that follow the deleted lines, cuts the ones that lose some and drops the ones that lose all of them. This is a decision of SheetRS: the oracle has no selection that outlives an operation. | `a_selection_follows_the_cells_that_a_deletion_moves` in `sheetrs-ops` |
| `ClearSelected` and `ToValuesSelected` check every reference before they change anything: a reference that fails leaves the workbook as it was. | `a_selection_that_cannot_be_emptied_changes_nothing` and `a_selection_that_cannot_be_turned_into_values_changes_nothing` in `sheetrs-ops` |
| A defined name is read when an operation acts on the selection, not when it is selected: `Select` does not check it, `ClearSelected` empties the range it points at, and a name that is not defined or not one range is `Error::NoSuchName` or `Error::NotARange` with every reference checked before anything changes. | `a_selection_acts_on_the_range_that_a_name_points_at_and_checks_every_reference_first`, `a_selection_that_cannot_be_emptied_changes_nothing` and `a_selection_that_cannot_be_turned_into_values_changes_nothing` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The deletions and `HideRows` take their own coordinates and cannot act on the selection; `HideRows` does not move cells, so it leaves the selection as it is. | M3 | The shape of the operations on a selection is open in the discussion of M3. |
| The selection is only kept inside `execute` and `apply_in`; the planner does not yet build plans from `Find`. | M3 | `plan` still finds the headers by itself. |
