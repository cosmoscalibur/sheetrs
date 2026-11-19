# Values of formulas

What the oracle calculates for the formulas of `formula_inputs.txt`; the rows of
`formula_observations.tsv` hold the value as `n:` a number, `s:` a text, or `e:` the code and the text
of an error. They are checked by `the_table_of_formula_observations_is_current_over_the_oracle`
in `sheetrs-testkit`.

## Observations

| Behaviour | Example |
| --- | --- |
| A text that is a number is a number in arithmetic; any other text is `#VALUE!`. | `1+"2"` = 3, `"a"+1` = `#VALUE!`, `-"1"` = -1 |
| A boolean is the number 1 or 0 in arithmetic and in comparisons, and a number is not equal to the text of that number. | `TRUE+1` = 2, `1=TRUE` is true, `1="1"` is false |
| Texts compare without regard to case and as texts; a number is less than any text. | `"abc"="ABC"` is true, `"10"<"9"` is true, `10<"9"` is true |
| An empty cell is equal to `""` and to 0. | `C1=""` and `C1=0` are true |
| `ROUND` rounds half away from zero on the decimal value that was written. | `ROUND(2.5,0)` = 3, `ROUND(-2.5,0)` = -3, `ROUND(1.005,2)` = 1.01, `ROUND(2.675,2)` = 2.68 |
| A result that cancels to nothing is 0. | `0.1+0.2-0.3` = 0, `SUM(1E16,1,-1E16)` = 0 |
| Errors have codes: 519 `#VALUE!`, 524 `#REF!`, 525 `#NAME?`, 532 `#DIV/0!`, 503 `#NUM!` for an overflow, 32767 `#N/A`, 521 `#NULL!`, 502 `Err:502` for an invalid argument, 511 for a missing variable, 508 for a parenthesis, 509 for a missing operator and 520 for an invalid token. | `1/0`, `SQRT(-1)`, `AND()` |
| An error in the condition of `IF` is the result; an error in a branch that is not taken is not. | `IF(1/0,1,2)` = `#DIV/0!`, `IF(TRUE,1,1/0)` = 1 |
| A lookup that finds nothing is `#N/A` and an index past the range is `#REF!`. | `VLOOKUP(9,A1:B3,2,FALSE)`, `INDEX(A1:A3,5)` |
| A function that does not exist is `#NAME?`; with arguments that are constants inside `IFERROR` it is a missing operator. | `NOSUCH(A1)`, `IFERROR(NOSUCH(1),"e")` = `Err:509` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The engine that calculates does not exist: no formula of the table is evaluated by sheetrs. | M2.3 and M2.4 | They are the stages that calculate these values and read this table as their contract. |
| The texts of `TEXT` and `DOLLAR` and the comparison of texts follow the locale of the oracle (`C.UTF-8`). | M4 | See [localization](../model/l10n.md). |
| The order in which `SUM` adds and the rounding that makes `0.1+0.2-0.3` zero are observed in a few cases only. | M2.4 | The algorithm is measured with the function that uses it, with cases that separate the candidates, before `SUM` is written. |
