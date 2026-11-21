# Delete Name

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`Operation::DeleteName`).

## Observations

| Behaviour | Test |
| --- | --- |
| Delete Name removes the name, not the cells it points at, and the formulas that used it keep their text and are calculated again, and both give `#NAME?`, for a name of the workbook and for one of a sheet. | `deleting_a_name_leaves_the_formulas_that_used_it_with_the_error_of_a_name_not_defined` in `sheetrs-ops` (oracle) |
| The name is found, as the names of the model are compared, without regard to case, in the scope that the reference names, a sheet or the workbook; the name of the other scope stays, whichever of the two is deleted first. The oracle is measured for the exact case only. | `deleting_a_name_removes_the_one_of_its_scope_and_marks_the_formulas_to_calculate` in `sheetrs-ops` |
| A name that the scope does not have is `Error::NoSuchName`, and a sheet that is not there is `Error::NoSuchSheet`, and the workbook does not change; the oracle raises an exception for a name that does not exist (measured by hand, no oracle test). | `deleting_a_name_that_is_not_there_or_in_a_missing_sheet_is_reported` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The oracle writes the text of the formulas that used the name in lower case (`g+1`); the formulas here keep the case they had, and the test compares them without case. | M3 | The text of those formulas has to be rewritten with the lower case name. |
| Sheet names are compared exactly, as in the other operations; the oracle ignores case when it finds the sheet. | M3 | It changes every operation at once. |
| `INDIRECT` of the deleted name gives `#REF!` in the oracle; the evaluation of that case is not compared. | M3 | It needs a case with `INDIRECT` calculated on both sides. |
| A local name that hides a global one: deleting the local makes the formulas read the global in the oracle; only the removal is tested here. | M3 | It needs a calculated case on both sides. |
| The formulas of every sheet are marked to calculate; the oracle calculates all of them too (measured with a stale XLSX), so no difference is known. | M3 | None until a case shows one. |
