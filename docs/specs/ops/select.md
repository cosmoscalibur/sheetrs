# Select

`Operation::Select` and `Operation::Find` of `sheetrs-ops` fill a `Selection` that the
operations on a selection (`ClearSelected`, `ToValuesSelected`) act on. `Select` and `Find` do not
change the workbook.

## Observations

| Behaviour | Test |
| --- | --- |
| `Select` adds its references after the ones already selected, in the order given. | `selection_collects_ordered_refuses_missing` in `sheetrs-ops` |
| `Select` of a reference to a sheet that is not there is `Error::NoSuchSheet` and the selection stays as it was. | same |
| `Find` adds one reference per cell it finds, in the order of the visit, and the operations on the selection act on them. | `find_feeds_selection` in `sheetrs-ops` (checks the references and the cells cleared) |
| `ToValuesSelected` turns the formulas of the selected references into values and leaves the others. | `selection_converts_formulas_values` in `sheetrs-ops` |
| `execute` keeps one selection for the whole plan and calculates before `ToValuesSelected`, as it does before `ToValues`, and before `Find`, which reads the calculated results. | `plan_calculates_before_values_conversion` in `sheetrs-ops` |
| A selection is never adjusted to what other operations do. It is valid only for the operation that follows it: another `Select` or `Find` that adds to it, or an action on it (`ClearSelected`, `ToValuesSelected`), which consumes it. This is a decision of SheetRS: the oracle has no selection that outlives an operation. | `select_acts_once` and `selections_extend_each_other` in `sheetrs-ops` |
| Any other operation between makes the selection stale, whatever sheet or axis it names (deleting or inserting lines, hiding, conversion, `Clear`, copy, paste, calculation, sheets), even one that touches nothing selected. | `any_operation_between_stales`, `whole_sheet_and_distant_cells_stale_too`, `plan_direct_operations_stale`, `delete_stales_selection`, `rename_sheet_stales_selection` and `delete_sheet_stales_selection` in `sheetrs-ops` |
| A paste special that shifts cells makes a selection of the covered cells stale: `Select`, `Copy`, `PasteSpecial` with `shift` and `ClearSelected` is `Error::StaleSelection` at the last step. | `paste_shift_stales_selection` in `sheetrs-ops` |
| A selection with no reference is never stale. | `empty_selection_stays_fresh` in `sheetrs-ops` |
| A stale selection refuses `Select`, `Find`, `ClearSelected`, `ToValuesSelected` and `Selection::extend` with `Error::StaleSelection`: the workbook is not changed and the references stay as they were. In a plan the error comes as `Error::Operation` with the place of the operation that refused it. | `stale_selection_changes_nothing`, `extend_adds_while_fresh`, `plan_stale_selection_names_step` and `paste_shift_stales_selection` in `sheetrs-ops` |
| The planner moves no operation across a `Select` or a `Find`, so that the operation that follows a selection stays the one that follows it. | `select_blocks_delete_moves` and `find_blocks_delete_moves` in `sheetrs-ops` |
| `ClearSelected` and `ToValuesSelected` check every reference before they change anything: a reference that fails leaves the workbook as it was. | `unclearable_selection_changes_nothing` and `unconvertible_selection_changes_nothing` in `sheetrs-ops` |
| A defined name is read when an operation acts on the selection, not when it is selected: `Select` does not check it, `ClearSelected` empties the range it points at, and a name that is not defined or not one range is `Error::NoSuchName` or `Error::NotARange` with every reference checked before anything changes. | `selection_name_range_checked_first`, `unclearable_selection_changes_nothing` and `unconvertible_selection_changes_nothing` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The deletions and `HideRows` take their own coordinates and cannot act on the selection; `HideRows` does not move cells, so it leaves the selection as it is. | M3 | The shape of the operations on a selection is open in the discussion of M3. |
| The selection is only kept inside `execute` and `apply_in`; the planner does not yet build plans from `Find`. | M3 | `plan` still finds the headers by itself. |
| No operation empties a stale selection, so a plan that has to act on cells after an operation in between must select them again in a plan of its own, or act on the selection before the operation. | M3 | The shape of the operations on a selection is open in the discussion of M3. |
