# Add Name

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`Operation::AddName`).

## Observations

| Behaviour | Test |
| --- | --- |
| Add Name defines the name for the expression, in the workbook or in a sheet, and the formulas that used the name before it was defined are calculated again and give the value, as in the oracle. | `adding_name_values_users` in `sheetrs-ops` (oracle) |
| The formulas that read the new name or any other defined name, in every sheet, are calculated again, with what reads them, and no other: the oracle leaves the result that the file cached in every formula that reads no name. | `formulas_are_stale_after_structure_edits_as_in_the_oracle` in `sheetrs-ops` (oracle, scenario `add_name`) |
| The same name in the scope of a sheet and in the workbook are two names; the scope that already has the name, without regard to case, refuses it with `Error::NameExists`. | `adding_a_name_stores_its_expression`, `adding_a_name_calculates_again_only_the_formulas_that_read_it`, `the_same_name_in_the_scope_of_a_sheet_is_another_name` and `a_name_that_exists_is_refused_and_the_names_stay`, `an_invalid_name_is_refused_and_the_names_stay`, `a_name_of_a_missing_sheet_is_refused_and_the_names_stay` in `sheetrs-ops` |
| A name that is empty, has a character other than letters, digits, `_` and `?`, starts with an ASCII digit or `?`, is a cell reference in A1 (`A1`, `A01`, `XFD1`) or starts with one in R1C1 is `Error::InvalidName`, whose `fault` (`NameFault::Empty`, `Start`, `Character` or `ReadsAsReference`) tells which. A start in R1C1 is an `R` with the number of a row and, when a `C` follows, the number of a column or none, or a `C` with the number of a column, whatever comes after (`R1x`, `RC1x`, `R1Cx`, `C2abc`, `C1R1`); the letters alone (`R`, `C`, `RC`) only as the whole name; a number out of the sheet, zero among them, is no reference (`R0C1`, `R1C0x`, `C16385x`, `R1048577`). A reference in A1 counts only as the whole name (`A1x` and `A1B2` are accepted). `_x`, `ZZZ1`, `TRUE`, `SUM`, `ñandú`, `a?b`, `A1048577`, `XFE1`, `RCx`, `cR1x`, `R_1` and a name that starts with a digit that is not ASCII (`٣abc`, `²a`) are accepted. The oracle refuses and accepts each of them, and a name already taken, as the model does. | `name_refusals_match_oracle` in `sheetrs-ops` (oracle); `a_name_that_exists_is_refused_and_the_names_stay`, `an_invalid_name_is_refused_and_the_names_stay`, `a_name_of_a_missing_sheet_is_refused_and_the_names_stay`, `an_invalid_name_gives_its_fault`, `a_taken_name_is_refused_whatever_its_case`, `names_starting_with_r1c1_refused` and `names_that_look_like_other_things_accepted` in `sheetrs-ops` |
| A name has no limit of length: the oracle accepts names of 255, 256 and 300 characters, and so does the model. | `name_refusals_match_oracle` in `sheetrs-ops` (oracle) |
| A name spelled as a truth value (`TRUE`, `FALSE`) is defined, but a formula still reads that text as the constant, with or without the name: adding it calculates no formula again, and a full calculation gives the constant (`TRUE+1` is 2 with `TRUE` naming a cell that holds 0), as in the oracle. | `adding_a_name_that_reads_as_a_constant` in `sheetrs-ops` (oracle) |
| The expression is not validated: `SUM(`, `1+`, `#REF!` and an empty text are stored as they are given. | `an_expression_is_stored_without_validation` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A formula whose text cannot be read is not marked when a name is added; the oracle is not measured on it. | operations | It belongs with the decision on formulas that cannot be read. |
| The oracle rewrites an expression that cannot be read when it saves (`SUM(` as `SUM(0)` in XLSX); the model keeps the text. | operations | It belongs with the decision on names that cannot be read. |
