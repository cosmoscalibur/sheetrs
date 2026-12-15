# Delete Name

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`Operation::Delete` of a reference to a name, see [references](references.md)).

## Observations

| Behaviour | Test |
| --- | --- |
| Delete Name removes the name, not the cells it points at, and the formulas that used it keep their text and are calculated again, and both give `#NAME?`, for a name of the workbook and for one of a sheet. | `deleting_name_errors_users` in `sheetrs-ops` (oracle) |
| After the deletion the formulas that read any defined name, the deleted one included, in every sheet, are calculated again, with what reads them, and no other: the oracle leaves the result that the file cached in every formula that reads no name, and calculates `N_moves+1` when `N_left` is deleted. | `formulas_are_stale_after_structure_edits_as_in_the_oracle` in `sheetrs-ops` (oracle, scenarios `delete_name` and `delete_chained_name`) and `deleting_a_name_of_a_sheet_keeps_the_one_of_the_workbook`, `deleting_a_name_of_the_workbook_keeps_the_one_of_a_sheet`, `deleting_a_name_calculates_again_only_the_formulas_that_read_it` in `sheetrs-ops` |
| The name is found, as the names of the model are compared, without regard to case, in the scope that the reference names, a sheet or the workbook; the name of the other scope stays, whichever of the two is deleted first. The oracle is measured for the exact case only. | `deleting_a_name_of_a_sheet_keeps_the_one_of_the_workbook`, `deleting_a_name_of_the_workbook_keeps_the_one_of_a_sheet`, `deleting_a_name_calculates_again_only_the_formulas_that_read_it` in `sheetrs-ops` |
| A name that the scope does not have is `Error::NoSuchName`, and a sheet that is not there is `Error::NoSuchSheet`, and the workbook does not change. | `deleting_a_missing_name_is_reported`, `deleting_a_name_of_a_missing_sheet_is_reported`, `a_refused_name_deletion_changes_nothing` in `sheetrs-ops` |
| The formulas that used the name are written again with the name, and any name that is not defined, in lower case (`MyName+1` is `myname+1`), as the oracle writes them; a name that another scope still defines keeps its text. Measured with a probe of the oracle on a name of the workbook. | `deleting_a_name_writes_it_in_lower_case_in_the_formulas_that_used_it` in `sheetrs-ops` |
| `INDIRECT` over a defined name gives what the name stands for, `#REF!` when the name is not defined (also after it was deleted or renamed), and a local name that hides a global one is read first: deleting the local makes `INDIRECT` and the formulas read the global. | `names_read_through_indirect_and_hidden_by_a_local_name` in `sheetrs-ops` (oracle) |

## Open defects

None.
