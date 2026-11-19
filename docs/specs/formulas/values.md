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

## Operators

The values are the same whichever format the workbook is loaded from: the formulas of the table
give the same result when the oracle loads them from the ODS file it saved
(`operators_calculate_alike_when_the_workbook_is_loaded_from_ods`), except where the text saved
differs: ODS keeps a number literal with 15 digits (`123456789.123456789-123456789`), writes a
name that is a cell address with an underscore (`N1`), and reads `A1:#REF!` as `#REF!`. The interpreter
reads the same formulas in both grammars, with the same results (`operators_calculate_as_the_oracle_does`
runs each input in XLSX and ODS).

Rows of `eval_observations.tsv` (inputs in `eval_inputs.txt`, read by
`operators_calculate_as_the_oracle_does` in `sheetrs-formula`). The value column is the one the
interpreter of `sheetrs-formula` reproduces.

| Behaviour | Example |
| --- | --- |
| `^` is left associative and a unary minus binds tighter than it; unary `+` leaves the operand as it is; `%` divides by 100 and may be repeated. | `2^3^2` = 64, `-2^2` = 4, `+"3"` = `"3"`, `5%%` = 0.0005 |
| A text is a number when it is a decimal with optional sign, fraction and exponent, around spaces, or ends in one `%` without an exponent, or is `TRUE` or `FALSE` without regard to case; a huge exponent gives the largest number. | `" 1"+1` = 2, `"12%"+1` = 1.12, `"TRUE"+1` = 2, `"1e400"+1` = 1.79769313486232E+308, `"1e5%"+1` = `#VALUE!`, `"5%%"+1` = `#VALUE!` |
| An addition or subtraction whose result is under `2^-48` of its operands is zero, and so is the difference of two numbers that compare as equal; `=`, `<` and the others call two numbers equal under the same limit, and a number is never equal to zero but zero. | `0.1+0.2-0.3` = 0, `0.1+0.2=0.3` is true, `1E-20=0` is false |
| Booleans are numbers, so a number or a boolean is less than any text; an empty cell is 0 against a number or a boolean and `""` against a text. | `1<"a"` is true, `TRUE>"a"` is false, `C1<"a"` and `C1<-1` are true and false |
| A concatenation writes a number with 15 digits, in full from `1E-14` to below 2^53 and with a three-digit exponent outside; a boolean is `1` or `0`, and a negative zero is `0`. | `1E15&""` = `1000000000000000`, `1E16&""` = `1E+016`, `TRUE&""` = `1` |
| A product, sum or quotient that overflows is `#NUM!`; one that underflows is 0; a division by zero, `0/0` included, is `#DIV/0!`. | `1E308*10` = `#NUM!`, `1E-200*1E-200` = 0, `0/0` = `#DIV/0!` |
| A power of zero to a negative number is `#NUM!`; a negative base with a fractional exponent is a number only when the exponent is the reciprocal of an odd integer; a result that is zero or subnormal is `#NUM!`. | `0^-1` = `#NUM!`, `(-8)^(1/3)` = -2, `(-8)^(2/3)` = `#NUM!`, `2^-1074` = `#NUM!` |
| The first error of the operands, from the left, is the result. | `#N/A+#DIV/0!` = `#N/A`, `#DIV/0!+#N/A` = `#DIV/0!` |
| `IF` tests a number or a text that is a number; an error in the condition or in the chosen branch is the result; a branch that is left out is `FALSE`, one that is empty is 0; no arguments is `Err:511` and more than three is `Err:504`. | `IF("1",1,2)` = 1, `IF("a",1,2)` = `#VALUE!`, `IF(0,2)` is false, `IF(1,,2)` = 0, `IF(1,2,3,4)` = `Err:504` |
| A union in an operation is `Err:504` and a union alone is `#VALUE!`; a constant array gives its first item; a name gives what its expression gives. | `(A1,A2)+1`, `(A1,A2)`, `{1,2;3,4}&""` = `1`, `N1+1` = 7 |
| A rectangle where a value is wanted gives the cell of its row or column that is in the row or column of the formula, and `#VALUE!` when there is none; the intersection of two ranges is `#NULL!` when they do not meet. | `A1:A2+1` = `#VALUE!` from a row outside, `A1 A2` = `#NULL!`, `A1:A2 A2:A3` = `A2` |

## The evaluator

`compile` turns the tree of a formula into closures once, resolving its references then, and
`Compiled::evaluate` runs them for each calculation in a cell; `evaluate` compiles and runs once.
Closures are the form that stays: they are what each calculation runs, so every function of the
catalog is written once, as a node. `operators_calculate_as_the_oracle_does` checks the value of
every input of the table that is read, and `examples/eval_speed.rs` times one formula (indicative
only). The expression of a name is compiled each time the name is read.

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The names are looked up, parsed and compiled at each calculation. | M2.5 | The recalculation holds what each name stands for between calculations. |
| The operators are calculated; the functions are not, apart from `IF`, and no formula of `formula_observations.tsv` that calls another one is evaluated. | M2.4 | They are the stage that calculates functions and reads that table as its contract. |
| A difference between one and two times `2^-48` of the operand is zero for operands near a power of ten (`1+4E-15-1`, `1+4E-15=1`) and is kept for others (`2+...`, `1.5+...`); the interpreter keeps it for all. | M2.4 | The rule is measured with the algorithm of `SUM`, which uses the same limit, before it is fitted to both cases. |
| A text read as a number does not take dates, times, currency, thousands separators or accounting negatives (`"1/2"`, `"1:30"`, `"$1"`, `"1,000"`, `"(1)"`), and the order of texts with accents is not the one of the collation of the locale. | M4 | They depend on the locale and the date system; see [localization](../model/l10n.md). |
| The expression of a defined name is read in the grammar of the workbook and evaluated where the formula is; its relative references are not moved from the base cell. | M2.5 | Names are calculated with the graph of cells that depend on them. |
| The spaces around a text that is a number are every space of Unicode (a tab, a no-break space), the intersection, union and range of an error operand give `#VALUE!` and a name whose expression cannot be read gives `#NAME?`; the oracle is not observed on them. | M2.4 | They are measured with the functions that take texts and ranges. |
| A formula that cannot be parsed has the error of the oracle (`Err:520`, `Err:510`, `Err:508`, `Err:509`) and is not evaluated. | M2.6 | The codes depend on where the parser stops, which the closure of the private books measures. |
| The texts of `TEXT` and `DOLLAR` and the comparison of texts follow the locale of the oracle (`C.UTF-8`). | M4 | See [localization](../model/l10n.md). |
| The order in which `SUM` adds and the rounding that makes `0.1+0.2-0.3` zero are observed in a few cases only. | M2.4 | The algorithm is measured with the function that uses it, with cases that separate the candidates, before `SUM` is written. |
