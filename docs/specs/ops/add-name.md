# Add Name

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`Operation::AddName`).

## Observations

| Behaviour | Test |
| --- | --- |
| Add Name defines the name for the expression, in the workbook or in a sheet, and the formulas that used the name before it was defined are calculated again and give the value, as in the oracle. | `adding_name_values_users` in `sheetrs-ops` (oracle) |
| The same name in the scope of a sheet and in the workbook are two names; the scope that already has the name, without regard to case, refuses it with `Error::NameExists`. | `adding_name_marks_formulas` and `existing_invalid_name_refused` in `sheetrs-ops` |
| A name that is empty, has a character other than letters, digits, `_` and `?`, starts with an ASCII digit or reads as a cell reference in A1 or R1C1 is `Error::InvalidName`, whose `fault` (`NameFault::Empty`, `StartsWithDigit`, `Character` or `ReadsAsReference`) tells which; `_x`, `ZZZ1`, `TRUE`, `SUM`, `ñandú`, `a?b`, `A1048577` and `XFE1` are accepted. | `existing_invalid_name_refused`, `invalid_taken_name_gives_cause` and `names_that_look_like_other_things_accepted` in `sheetrs-ops` |
| The expression is not validated: `SUM(`, `1+`, `#REF!` and an empty text are stored as they are given. | `expression_stored_unvalidated` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The refusals of the oracle (an existing name, an invalid one) are not compared by a test of the bench. | M3 | The oracle script stops on the exception, so the bench needs a way to observe that an operation fails. |
| The oracle rewrites an expression that cannot be read when it saves (`SUM(` as `SUM(0)` in XLSX); the model keeps the text. | M3 | It belongs with the decision on names that cannot be read. |
| The length of a name and a first character that is `?` or other punctuation have no limit here and none was measured in the oracle. | M3 | They need more probes. |
