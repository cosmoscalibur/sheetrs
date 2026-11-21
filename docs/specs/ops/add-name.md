# Add Name

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`Operation::AddName`).

## Observations

| Behaviour | Test |
| --- | --- |
| Add Name defines the name for the expression, in the workbook or in a sheet, and the formulas that used the name before it was defined are calculated again and give the value, as in the oracle. | `adding_a_name_gives_a_value_to_the_formulas_that_used_it_before` in `sheetrs-ops` (oracle) |
| The same name in the scope of a sheet and in the workbook are two names; the scope that already has the name, without regard to case, refuses it with `Error::NameExists`. | `adding_a_name_defines_it_and_marks_the_formulas_that_may_use_it_to_calculate` and `a_name_that_exists_or_is_not_valid_is_refused_and_nothing_changes` in `sheetrs-ops` |
| A name that is empty, has a character other than letters, digits, `_` and `?`, starts with an ASCII digit or reads as a cell reference in A1 or R1C1 is `Error::InvalidName`, whose `fault` (`NameFault::Empty`, `StartsWithDigit`, `Character` or `ReadsAsReference`) tells which; `_x`, `ZZZ1`, `TRUE`, `SUM`, `ñandú`, `a?b`, `A1048577` and `XFE1` are accepted, as the oracle accepts them (measured by hand: it also accepts a first character that is a Unicode digit, and rejects `a\\b`, `a!b`, `a,b`, `a/b`, `a(b` and a letter with a combining mark). | `a_name_that_exists_or_is_not_valid_is_refused_and_nothing_changes` and `a_name_that_is_not_valid_or_taken_is_refused_with_its_cause` in `sheetrs-ops` |
| The expression is not validated: the oracle takes `SUM(`, `1+`, `#REF!` and an empty text, measured by hand; the model stores any text it is given. | none |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The refusals of the oracle (an existing name, an invalid one) were measured by hand, not by an oracle test, because the oracle script stops on the exception. | M3 | The bench needs a way to observe that an operation fails. |
| The oracle rewrites an expression that cannot be read when it saves (`SUM(` as `SUM(0)` in XLSX); the model keeps the text. | M3 | It belongs with the decision on names that cannot be read. |
| A name of 256 characters is accepted by the oracle (measured by hand) and here; the first character `?` and other punctuation were not measured. | M3 | They need more probes. |
