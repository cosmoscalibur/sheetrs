# Values of formulas

What the oracle calculates for the formulas of `formula_inputs.txt`; the rows of
`formula_observations.tsv` hold the value as `n:` a number, `s:` a text, or `e:` the code and the text
of an error. They are checked by `observation_tables_current`
in `sheetrs-testkit`.

## Observations

| Behaviour | Example |
| --- | --- |
| A text that is a number is a number in arithmetic; any other text is `#VALUE!`. | `1+"2"` = 3, `"a"+1` = `#VALUE!`, `-"1"` = -1 |
| A boolean is the number 1 or 0 in arithmetic and in comparisons, and a number is not equal to the text of that number. | `TRUE+1` = 2, `1=TRUE` is true, `1="1"` is false |
| Texts compare without regard to case in a workbook of XLSX (and with it in one of ODS or CSV whose settings say so, see [settings](../model/settings.md)), in the order of the collation described in [localization](../model/l10n.md); a number is less than any text. | `"abc"="ABC"` is true, `"10"<"9"` is true, `10<"9"` is true, `"ñ"<"o"` is true |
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
(`operators_calculate_alike_ods`), except where the text saved
differs: ODS keeps a number literal with 15 digits (`123456789.123456789-123456789`), writes a
name that is a cell address with an underscore (`N1`), and reads `A1:#REF!` as `#REF!`. The interpreter
reads the same formulas in both grammars, with the same results (`operators_calculate`
runs each input in XLSX and ODS).

Rows of `eval_observations.tsv` (inputs in `eval_inputs.txt`, read by
`operators_calculate` in `sheetrs-formula`). The value column is the one the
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
| The first error of the operands, from the left, is the result when the operands are errors written in the formula or calculated by it. | `#N/A+#DIV/0!` = `#N/A`, `#DIV/0!+#N/A` = `#DIV/0!` |
| When the operands are cells that hold errors, the error of the last cell is the result, because the oracle reads the cells when the operator takes its operands off the stack, the last one first: `A1+A2` with `#N/A` in `A1` and `#DIV/0!` in `A2` is `#DIV/0!`. The same holds for the functions `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `POWER`, `ATAN2`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `REPLACE`, `SUBSTITUTE`, `REPT`, `EXACT`, `DATE`, `TIME`, `INDEX`, `SUMPRODUCT`, `VLOOKUP`, `HLOOKUP`, `COMBIN`, `PERMUT`, `TRUNC`, `LOG`, `DOLLAR`, `QUOTIENT`, `GCD`, `LCM`, `EDATE`, `EOMONTH`, `DATEDIF`, `NETWORKDAYS`, `WORKDAY`, `YEARFRAC`, `PV`, `FV`, `PMT`, `DELTA`, `RANK`, `NORMDIST`, `BINOMDIST`, `CONVERT`, `SUMIFS` and `BITAND`; the other functions tried (`MOD`, `IF`, `IFERROR`, `AND`, `OR`, `MAX`, `MIN`, `SUM`, `PRODUCT`, `AVERAGE`, `TEXT`, `MATCH`, `XLOOKUP`, `CONCATENATE`, `CHOOSE`, `SWITCH`, `FIXED`, `IFNA`, `NPV`, among others) give the error of the first one, or the one that their own order of reading gives (`SUM` reads its last argument first, see above). | `error_precedence_by_family` and `error_precedence_other_functions` (oracle, 49 pairs of errors in 40 forms and 36 pairs in 49 forms), `sum_error_order` |
| The exponent of a format with an exponent is a multiple of the number of places before the point (`00E+0` writes `12E+2` for 1234.5 and `01E+6` for 1234567.891, `##0.0E+0` writes `1.2E+3`); a number that rounds up to the next power of ten moves to the next exponent that fits (`TEXT(999.99,"000E+0")` is `001E+3`). | `locale_calculates` tests (`en_us_calculates` and the others, 121 inputs of `ex_inputs`) in `sheetrs-formula` |
| The characters of a format are read with the separators of the locale: where the locale writes the decimal point as `,` and the thousands as `.` (`es_CO`, `es_ES`, `es_MX`) `,` is the decimal point and `.` the separator of thousands, except for the codes the oracle takes as standard whatever the locale (`0`, `0.00`, `#,##0`, `#,##0.00`, `0%`, `0.00%`, `0.00E+00`, `# ?/?`, `# ??/??`, `General`), which are read in English notation (`TEXT(1234.5,"0.0")` is `1.235` and `TEXT(1234.5,"0.00")` is `1234,50` in `es_CO`); a `.` with no place before it is the decimal point; a separator of thousands between places groups the whole part wherever it is, and the places without a digit take part in the grouping (`0,000` writes `0,001` for 0.5). The number is written with the separators of the locale. | `en_us_calculates`, `es_co_calculates`, `es_es_calculates` and `es_mx_calculates` in `sheetrs-formula` (575 formats and numbers, `locale_inputs.txt`) |
| `MULTIPLE.OPERATIONS(formula; cell; replacement [; cell; replacement])` (`TABLE` in XLSX, which is how a data table is written: the oracle turns each cell of a data table into one call, `datatable_observations.tsv`) is the value of the formula cell when each `cell` stands for the value of its `replacement` cell. Each argument is a reference to one cell and there are 3 or 5 of them, else `Err:504` (a literal, an expression, a range, a missing argument). The replacement reaches through every formula between the formula cell and the cell (a chain, `INDIRECT`, `OFFSET`); the first pair that names a cell decides and a call inside the formula chain does not override the one that holds it; a replacement that reads the cell it replaces is `Err:522`; the formula cell that is itself replaced gives its own value; the replacement cell is read as it is (an error is an error, an empty cell is 0, a text is a text) and the result of an empty formula cell is the empty text. A range of more than one cell read while a call is calculated is `Err:504` when it holds a cell that the call replaces, and when it holds the first cell of the first sheet in a call of one pair (the oracle keeps that cell as the second cell to replace), so `SUM`, `AVERAGE`, `MIN`, `VLOOKUP` and the rest of the functions that read a range are `Err:504`, `COUNT` is 0 and `COUNTA` 1 for it. | `table_operation` in `sheetrs-calc` and `table_operation_follows_oracle` (60 calls over 40 cells against the oracle) |
| The functions of numbers (`ROUND`, `ROUNDUP`, `ROUNDDOWN`, `POWER`, `ATAN2`, `COMBIN`, `PERMUT`, `TRUNC`, `LOG`, `CEILING`, `FLOOR`, `QUOTIENT`, `MROUND`) take their arguments from the last: the error of the last argument that is a cell that holds an error, or a text that is not a number, is the result, and a range in an argument is read where it meets the cell of the formula (`#VALUE!` when it does not). `LEFT`, `RIGHT`, `MID`, `REPT`, `FIND`, `SEARCH`, `EXACT`, `SUBSTITUTE` and `REPLACE` do the same for cells and ranges. `LOOKUP` gives the error of its vector when the vector is one cell that is an error, `#N/A` when it is one empty cell, and then the error of the searched value when that is a cell that holds one. | `argument_error_order` in `sheetrs-calc` (2 and 3 arguments of cells with errors, numbers, text, booleans and empty cells, and ranges) |
| `IF` tests a number or a text that is a number; an error in the condition or in the chosen branch is the result; a branch that is left out is `FALSE`, one that is empty is 0; no arguments is `Err:511` and more than three is `Err:504`. | `IF("1",1,2)` = 1, `IF("a",1,2)` = `#VALUE!`, `IF(0,2)` is false, `IF(1,,2)` = 0, `IF(1,2,3,4)` = `Err:504` |
| A union in an operation is `Err:504` and a union alone is `#VALUE!`; a constant array gives its first item; a name gives what its expression gives. | `(A1,A2)+1`, `(A1,A2)`, `{1,2;3,4}&""` = `1`, `N1+1` = 7 |
| A rectangle where a value is wanted gives the cell of its row or column that is in the row or column of the formula, and `#VALUE!` when there is none; the intersection of two ranges is `#NULL!` when they do not meet. | `A1:A2+1` = `#VALUE!` from a row outside, `A1 A2` = `#NULL!`, `A1:A2 A2:A3` = `A2` |

## Conversion of a text read as a number

A text that an operator (`+ - * / ^ %`, unary minus) or a condition (`IF`, `NOT`) reads as a number is
converted as the application is set to (`sheetrs_formula::set_text_conversion`, a value of the process as it is in the
office, where it is `Syntax/StringConversion` and `Syntax/EmptyStringAsZero` of the configuration and in no document).
`VALUE` and `DATEVALUE` read the text themselves and do not follow it; a text of a range is left out by `SUM` and
`COUNT` and a text written as an argument is `#VALUE!`, in every setting. The table
`conversion_observations.tsv` holds what the oracle gives for 68 texts and 6 formulas in each of the eight settings
(`observe_conversion.py`, `conversion_observations_are_current`), and `text_conversion_follows_the_setting` calculates
the same cells by the engine.

| Setting | What a text is | Test |
| --- | --- | --- |
| Generate `#VALUE!` (`StringConversion` 0) | `#VALUE!` always. | `text_conversion_follows_the_setting` |
| Treat as zero (1) | 0 always; `IF` takes it as false. | the same |
| Convert only if unambiguous (2) | A whole number with an optional sign and exponent (`+5`, `005`, `1e3`, `5e+3`; not `5.`, `1.5`, `.5`, `1.5e3`, `1,000`, `5%`, `TRUE`), with a space or a tab before and spaces after; `NaN` and `INF` written like that; a date `Y-M-D` of the Gregorian calendar even before 1582 (a year of up to five digits, a month and a day of one or two, a day that exists), alone or followed by `T` or one space and a time with an hour under 24; a time `H:M`, `H:M:S` or `H:M:S.f` with minutes and seconds under 60 and any hours. A number past the range of a double is infinity, which makes the result `#NUM!` in an operator and is true in a condition. | the same |
| Convert also what depends on the locale (3, the default) | Everything of the previous row and what the locale reads (`1,5` in a locale with that decimal separator, groups, `50%`, `$5`, accounting negatives, `TRUE`, dates in the order of the locale), as [l10n](../model/l10n.md) describes. | the same |
| Empty text as zero | An empty text or one of blanks is 0 instead of `#VALUE!` in settings 2 and 3; it changes nothing in settings 0 and 1. | the same |

A unary minus or a percent sign over an infinite or non-numeric result is `#NUM!`, as every operator is.

| Open difference | Measured | Why it is open |
| --- | --- | --- |
| `25:00` read under setting 2 and added to `1` is one unit of the last place under what the engine gives (`4000555555555555` against `4000555555555556`); `25:00*1` agrees, and so does setting 3. Measured over 12 times (`observe_long_times.py`): the text added to a number gives the same bits as the engine's sum for `49:30`, `100:00`, `24:00`, `10:30` and `1000:00`; it differs for `25:00` (the sum is the lower of the two doubles that the tie of `1.0416666666666667+1` leaves), for `26:00` and `27:30` (the upper) and for `23:59` (the lower), where the sum of the same number written as `A1*1+1` is the engine's. The text that is added reads as the double `h*3600+m*60+s` over 86400 in `*1` and `+0`, and no form of arithmetic on the hours, minutes and seconds (`h/24+m/1440+s/86400`, products by `1/24`, `1/1440` and `1/86400`, in any order, the sum of 2 exact terms) gives the operand that explains the sums. | 1 unit | The oracle's order of operations for a time text added to a number is not found after those 18 forms. |

## Functions

Rows of `call_observations.tsv` (inputs in `call_inputs.txt`, read by
`functions_calculate` in `sheetrs-formula`, which also reads each input in the
grammar of ODS). The workbook of the oracle has numbers in `A1:B3`, a text, a text that is a
number and a boolean in `F1:F3`, and an error, a number and a negative number in `G1:G3`.

| Behaviour | Example |
| --- | --- |
| A call with too few arguments is `Err:511`; one with too many is `Err:508` when the function takes one argument and `Err:504` when it takes more. | `ABS()`, `ABS(1,2)`, `ROUND(1,2,3)` |
| `SUM`, `AVERAGE`, `MIN` and `MAX` take the numbers and booleans of the cells and of an array and ignore their texts and empty cells; a missing argument is 0; a text written in the call is `#VALUE!` (`Err:504` for `MIN` and `MAX`); the result of an addition that cancels is 0 as in an operator. | `SUM(F1:F3)` = 1, `SUM("1")` = `#VALUE!`, `SUM(,1)` = 1, `MIN("1")` = `Err:504`, `SUM(0.1,0.2,-0.3)` = 0 |
| `MIN` and `MAX` of nothing is 0, `AVERAGE` of nothing is `#DIV/0!`, and the later of two equal numbers is the result. | `MIN(C1:C3)` = 0, `MAX(0,-0)` = -0 |
| `COUNT` counts numbers, booleans, missing arguments and a text written in the call that is a number; it does not count errors. | `COUNT("1")` = 1, `COUNT(,)` = 2, `COUNT(G1:G3)` = 2 |
| `AND` and `OR` take numbers and booleans, ignore texts and empty cells of a range, give `#VALUE!` for a text written in the call or when there is no logical value, and give the last error of their arguments. | `AND(F1:F3)`, `AND(C1:C3)` = `#VALUE!`, `AND(#DIV/0!,#N/A)` = `#N/A` |
| `IFERROR` gives the first argument unless it is an error, then the second; a missing second one is 0 and a missing first one is `Err:518`. | `IFERROR(1/0,)` = 0, `IFERROR(,1)` = `Err:518` |
| `ISNUMBER` is true for a boolean; `ISBLANK` is true for an empty cell, stored or not, and false for a text of no characters. | `ISNUMBER(TRUE)`, `ISBLANK(C1)`, `ISBLANK("")` |
| `INT`, `TRUNC`, `ROUNDUP` and `ROUNDDOWN` take a number as the 15 digits it is written with before they cut it; `ROUND` rounds half away from zero when the scaled number is equal to a half within `2^-48`, and keeps ties as a double holds them otherwise. | `INT(2.9999999999999996)` = 3, `TRUNC(1E15+0.5)` = `1E15`, `ROUND(1.005,2)` = 1.01, `ROUND(2^52+0.5,0)` = `2^52` |
| The digits of a rounding are cut to a whole number; a scale that overflows leaves the number as it is for positive digits and gives 0 for negative ones. | `ROUND(1.5,0.9)` = 2, `ROUND(123.456,400)` = 123.456, `ROUND(123.456,-400)` = 0, `ROUNDUP(5,-308)` = `1E308` |
| The error of two that is given depends on the function: the first argument's for `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `SUM`, `MIN` and `AVERAGE` and the last argument's for `MOD`, `AND` and `OR`. | `ROUND(#DIV/0!,#VALUE!)` = `#DIV/0!`, `MOD(#DIV/0!,#VALUE!)` = `#VALUE!` |
| An argument that is empty because a branch of `IF` left it so is 0 in `SUM`, `AVERAGE`, `MIN`, `MAX` and `AND`, and is counted by `COUNT`; a reference to an empty cell is none of them. | `SUM(IF(1,,2))` = 0, `COUNT(IF(1,,2))` = 1, `AND(IF(1,C1,2))` = `#VALUE!` |
| `COUNT` counts a text written in the call when it reads as a number, whatever form (`"TRUE"`, `" 1"`, `"5%"`, `"1e2"`), and no text of an array. | `COUNT("5%")` = 1, `COUNT({"1"})` = 0 |
| `TRUE` and `FALSE` take no argument: `TRUE(1)` is `Err:508`. | `TRUE(,)` = `Err:508` |
| `MOD` has the sign of the divisor, is `+0` for a zero remainder, is 0 for a remainder that is a divisor within `2^-48` and when the dividend or the quotient is `2^53` or more, and `#DIV/0!` for a divisor of 0. | `MOD(-5,3)` = 1, `MOD(0.3,0.1)` = 0, `MOD(2^53,3)` = 0, `MOD(5,0)` = `#DIV/0!` |

## Text functions

Rows of `text_observations.tsv` (inputs in `text_inputs.txt`, read by
`text_functions_calculate` in `sheetrs-formula`).

| Behaviour | Example |
| --- | --- |
| A text function takes the text of a number with 15 digits, of a boolean as `1` or `0`, of an empty cell as empty, and gives the error of an argument that is one. | `LEN(1/3)` = 17, `LEFT(TRUE,2)` = `1`, `LEN(C1)` = 0 |
| Characters are counted as code points. | `LEN("😀")` = 1, `LEFT("a😀b",2)` = `a😀` |
| `CONCATENATE` takes the value of each argument, a range of more than one cell by implicit intersection with the row of the formula (`#VALUE!` when there is none); `CONCAT` and `TEXTJOIN` join the cells of a range row by row. | `CONCAT(A1:B3)` = `142536` |
| `TEXTJOIN` takes the delimiters of its first argument in turn; without ignoring empties the empty cells of a range are joined. | `TEXTJOIN({",",";"},TRUE,"a","b","c")` = `a,b;c`, `TEXTJOIN(",",FALSE,C1:C3)` = `,,` |
| `LEFT` and `RIGHT` cut the count towards zero and it is `Err:502` when negative. | `LEFT("abc",1.9)` = `a`, `LEFT("abc",-1)` = `Err:502` |
| `FIND` is case sensitive, has no wildcards, and is `#VALUE!` for an empty text, a start under 1 or past the end of the text, or when it does not find. | `FIND("","abc")`, `FIND("b","abc",5)`, `FIND("B","abc")` |
| `SUBSTITUTE` replaces from the left without overlaps; an instance under 1 is `Err:502`; an empty text to replace leaves the text as it is. | `SUBSTITUTE("aaa","aa","b")` = `ba`, `SUBSTITUTE("abcb","b","x",0)` = `Err:502` |
| `REPLACE` has a start under 1 or a length under 0 as `Err:502` and a start past the end appends. | `REPLACE("abcdef",7,1,"x")` = `abcdefx` |
| `VALUE` of a text that is not a number is `Err:502`, and of a boolean its number. | `VALUE("a")`, `VALUE(TRUE)` = 1 |
| `UPPER` makes the sharp s a capital sharp s and `LOWER` leaves the capital dotted I as it is; both use the full mapping of the other characters, and `LOWER` the final sigma. | `UPPER("ß")` = `ẞ`, `UPPER("ﬁ")` = `FI`, `LOWER("ΑΣ")` = `ας` |
| A count that is negative before it is cut towards zero is `Err:502`. | `LEFT("abc",-0.5)` = `Err:502` |
| `CONCAT` and `TEXTJOIN` exist with the prefix `_xlfn.` and are `#NAME?` without it. | `CONCAT("a")` = `#NAME?` |

## References and lookups

Rows of `lookup_observations.tsv` (inputs in `lookup_inputs.txt`, read by
`lookups_calculate` in `sheetrs-formula`). The workbook of the oracle has the
table `H1:K4` (numbers in `H` and `K`, texts in `I` and `J`) and the numbers `7` and `8` in `A1:B1`
of `Hoja 2`.

| Behaviour | Example |
| --- | --- |
| A function of fixed arity of one or none that gets more is `Err:508`, whether it takes values or references; one that takes a range (`COUNTBLANK`) or has optional parameters is `Err:504`. | `LEN(1,2)`, `COUNTBLANK(A1,B1)`, `ROW(A1,B1)` |
| `ROW` and `COLUMN` give the position of a reference or of the formula, and of a range the positions of all its rows or columns, of which a single value takes the first. | `ROW()`, `ROW(A5:B7)` = 5, `SUM(ROW(A5:A7))` = 18, `ROW(1)` = `Err:504` |
| `ROWS` and `COLUMNS` add up what each argument has; none is 0; a value that is not a range is `Err:504`. | `ROWS(A:A)` = 1048576, `ROWS(A1,B1)` = 2, `ROWS(5)` = `Err:504` |
| `ISFORMULA` is true for a cell that holds a formula and for one that holds an error, which the oracle loads as a formula from XLSX; the same is assumed of the cells of an error from any other format. | `ISFORMULA(G1)` is true, `ISFORMULA(A1)` is false |
| `FORMULA` gives the formula in the syntax of `LibreOffice`: `$'Sheet'.A1:B2` for a reference, `,` between arguments, `~` for a union and `!` for an intersection, functions by their names without prefix, `TRUE()` and numbers as `1000`. | `=SUM($'S1'.A1,$'Hoja 2'.B2)`, `=A1:B2!B1:C2`, `=1000` |
| `INDEX` gives the cell of a range at a row and a column, the whole row or column when it is 0 or left out, and a single row takes a single index as its column; a position past the range is `#REF!` and a negative one is `Err:502`. | `INDEX(A1:B3,2,2)` = 5, `SUM(INDEX(A1:B3,0,2))` = 15, `INDEX(A1:B1,2)` = 4, `INDEX(A1:B3,4,1)` = `#REF!` |
| `MATCH` finds the first equal value (texts without regard to case, with `*`, `?` and `~`, and a text finds the number that is written as it is), the last one not over it in a list that is in order for 1 and the last one not under it for -1; a type that is not -1, 0 or 1 once cut towards zero, a lookup value that is an error and a range of more than one row and column are `Err:504`. | `MATCH("BAN*",J1:J4,0)` = 2, `MATCH(35,H1:H4,1)` = 3, `MATCH(2,{1,2,2,3},1)` = 3, `MATCH("20",H1:H4,0)` = 2 |
| `VLOOKUP` and `HLOOKUP` look in the first column or row as `MATCH` does and give the cell at the index; an index under 1 or over the table is `Err:502` whether the value is found or not; the last argument is exact when 0 and the default is approximate. | `VLOOKUP(25,H1:K4,2)` = `x`, `VLOOKUP(20,H1:K4,5,FALSE)` = `Err:502`, `HLOOKUP(10,H1:K4,3,FALSE)` = 30 |
| An approximate lookup does not look at empty cells, and counts their places. | `MATCH(50,H1:H5,1)` = 4, `MATCH(5,H1:H5,1)` = `#N/A` |
| A bare `#REF!` that is read from a formula of XLSX is a name that is not found (`#NAME?`); in a formula of ODS it is the error `#REF!`. The text of a formula keeps the two apart in XLSX: `#ref!` is the name that is not found and `#REF!` in capitals, or after a sheet name, is the error of a reference that an operation left (`#REF!`), as `LibreOffice` keeps the tokens apart in memory until it saves the file. A function written with `_xludf.` is `#ADDIN?` in XLSX and `#NAME?` in ODS, where `LibreOffice` finds no add-in for a name that is not a function, in upper case or not. | `#REF!+1`, `S1!#REF!+1`, `#ref!+1`, `_xludf.UNIQUE(H1:H3)` in `eval_inputs.txt`; ODS: `ODS_DIFFERS` in `eval.rs` and `operators_calculate_alike_ods`; after a deletion: `deleted_columns_leave_ref_results` in `sheetrs-ops` |
| An approximate lookup of a text in numbers, or of a number in texts, finds nothing. | `VLOOKUP("a",H1:K4,2,TRUE)`, `MATCH("2",A1:A3,1)` are `#N/A` |
| An approximate lookup in ascending order of a range of a sheet starts at the first cell of the kind of what it looks for, so that a header of texts above numbers is not looked at. | `MATCH(3.5,L1:L9,1)` |
| `COUNTBLANK` counts the empty cells of a range, or of a union, empty texts included. | `COUNTBLANK(H1:K5)` = 4 |
| `FORMULA` of a cell that an array formula fills, any of its cells, gives the formula in braces. | `FORMULA(C1)` = `{=A1*2}`; `array_cell_formula_braces` in `sheetrs-calc` |
| `SUM`, `AVERAGE`, `SUMIF`, `SUMIFS`, `AVERAGEIFS` and `SUMPRODUCT` add carrying the error of each addition to the next (the sum of ten `0.1` is 1), and two numbers of opposite sign that are almost equal cancel to zero. | `sums_carry_each_addition_error` in `sheetrs-calc` |
| An array formula of one cell that the file marks as dynamic (XLSX `cm`) and whose result has several items spills over the cells next to it, to the size of the result; if any of those cells other than its own holds a value or a formula (an empty text that a formula gives included) the formula is `#SPILL!`, and a cell outside the rectangle blocks nothing. | `blocked_spill_errors_only_dynamic` in `sheetrs-calc` |
| A text that a cell holds as a constant, with line feeds or carriage returns, loses them when a formula reads the cell by itself (`=A1`, `LEN(A1)`, `A1&"x"`), when `TEXTJOIN` and `CONCAT` join it, alone or inside a range, and when the cell is the criterion or the value looked for; it keeps them when a range is read by `COUNTIF` or `MATCH`, or in a calculation of arrays (`SUMPRODUCT(LEN(A1:A2))`); a text that a formula gives keeps them, a tab stays, and the text of a cell with formatting behaves as one without it. | `line_breaks_cell_lost_range_kept` in `sheetrs-calc` |
| `CHAR` gives the character of a code, cut towards zero, from 0 (the null character) to 127; from 128 to 255 it is the replacement character, because the oracle reads the byte as UTF-8; a code under 0 or over 255 is `Err:502`, and a text that is not a number is `#VALUE!`. | `CHAR(65.9)` = `A`, `CHAR("65")` = `A`, `CHAR(TRUE)` = U+0001, `CHAR(233)` = U+FFFD, `CHAR(256)` = `Err:502` |
| `UNIQUE` gives the rows of a rectangle without the repeated ones, or its columns when the second argument is not 0, or only the rows that appear once when the third is not 0, in the order they first appear; none left is `#N/A`. Two items are one when their texts are the same without regard to case, which makes one of a number, the boolean that is that number and the text that writes it, and an error is an item; a single value written in the call is `Err:504`, and a single cell takes the first item. | `TEXTJOIN(",",0,UNIQUE({"a";"b";"a";"A"}))` = `a,b`, `ROWS(UNIQUE({1;"1";TRUE}))` = 1, `ROWS(UNIQUE({1;"01"}))` = 2, `UNIQUE({1;1},0,1)` = `#N/A`, `UNIQUE(1)` = `Err:504` |
| `SMALL` takes the numbers and booleans of a range (the boolean of `F1:F3` is 1), a number alone, and gives `#VALUE!` for a rank under 1 or over their count; a text rank is `Err:504`. | `SMALL(A1:A3,2)` = 2, `SMALL(A1:A3,0)` = `#VALUE!`, `SMALL(A1:A3,"2")` = `Err:504` |

## Criteria, arrays and conditions

Rows of `criteria_observations.tsv` (inputs in `criteria_inputs.txt`, read by
`conditional_functions_calculate` in `sheetrs-formula`).

| Behaviour | Example |
| --- | --- |
| Inside `SUMPRODUCT` the operators and the functions that take values (those marked `maps` in `functions.rs`) work item by item on a range or an array, and a rectangle of one row meets one of one column in a rectangle of both; a range of several sheets is `Err:504`. | `SUMPRODUCT(A1:A3*2)` = 12, `SUMPRODUCT({1,2,3}*A1:A3)` = 36, `SUMPRODUCT(--ISNUMBER(F1:F3))` = 1, `SUMPRODUCT(MOD(A1:A3,B1:B3))` |
| In an array (inside `SUMPRODUCT` or in an array formula) `CONCATENATE` joins the items of its arguments one by one instead of the cells of a range, and an empty cell of an array result of several items is 0. | `OR(CONCATENATE(A1:A3)<>"")` in an array formula, `SUMPRODUCT(--(CONCATENATE(A1:A3)<>""))`, `A1:A3` in an array formula over an empty cell (`empty_array_cell_reads_zero` and `concatenate_maps_arrays_cuts_ranges` in `sheetrs-calc`) |
| `SUMPRODUCT` multiplies the items at the same place of its arguments, which must have the same size (`#VALUE!` if not); a boolean is 0 or 1, and a text or an empty cell is 0; an error is the result. | `SUMPRODUCT(A1:A3,B1:B3,H1:H3)` = 780, `SUMPRODUCT(A1:A3,B1:B2)` = `#VALUE!`, `SUMPRODUCT(F1:F3)` = 1 |
| A criterion of `COUNTIF` is a value, or a text with an operator (`<>`, `<=`, `>=`, `=`, `<`, `>`) before what it is compared with; the value is a number (which also finds the text that was written as it, and the boolean), a text with the wildcards `*`, `?` and `~` (which is also matched against the text of a number), an error, or nothing. | `COUNTIF(A1:A3,">1")` = 2, `COUNTIF(F1:F3,"12")` = 1, `COUNTIF(F1:F3,12)` = 0, `COUNTIF(A1:A3,"2*")` = 1 |
| `<>` picks the cells that are not equal, the empty ones too, and a criterion with nothing after `=` picks the empty ones; a number is not found by a text that has a space before the operator. | `COUNTIF(C1:C3,"<>0")` = 3, `COUNTIF(C1:C3,"")` = 3, `COUNTIF(A1:A3," >1")` = 0 |
| An order (`<`, `>`) compares numbers with numbers and texts with texts and picks nothing of the other kind. | `COUNTIF(J1:J4,">b")` = 2, `COUNTIF(A1:A3,">a")` = 0 |
| `COUNTIF` of a value that is not a range is `Err:504`; a criterion that is an error is that error; inside `SUMPRODUCT` a criterion that is a range, of `COUNTIF`, `SUMIF`, `SUMIFS`, `COUNTIFS` or `AVERAGEIFS`, gives a result for each of its items. | `COUNTIF(1,1)`, `SUMPRODUCT(1/COUNTIF(J1:J4,J1:J4))` = 3 |
| `SUMIF` adds the cells of the sum range at the places of the range that the criterion picks, counted from the first cell of the sum range, whatever its size; with no sum range it adds the range. An error in an added cell is the result. | `SUMIF(A1:A3,">1",B2)` = 6, `SUMIF(J1:J4,"apple",K1:K2)` = 5 |
| `SUMIFS`, `COUNTIFS` and `AVERAGEIFS` pick the places that all the criteria pick; the ranges must have the same size (`Err:502` if not); an odd number of arguments in the pairs is `Err:511`; no place for `AVERAGEIFS` is `#DIV/0!`. | `SUMIFS(K1:K4,J1:J3,"apple")` = `Err:502`, `COUNTIFS(J1:J4)` = `Err:511` |
| `IFS` gives the value after the first condition that is true, which is a number or a text that is a number; none is `#N/A`; one argument is `Err:511`; a value that is left out is `Err:518`. | `_xlfn.IFS(FALSE,1,TRUE,2)` = 2, `_xlfn.IFS(FALSE,1)` = `#N/A`, `_xlfn.IFS("1",5)` = 5 |
| `LET` binds names, which mind their case, to the values before them, and gives the last argument; a first argument that is not a name binds nothing; the number of arguments is odd and at least 3 (`Err:511` if not). | `_xlfn.LET(x,2,y,3,x*y)` = 6, `_xlfn.LET(X,1,x)` = `#NAME?`, `_xlfn.LET(1,2,3)` = 3 |

## Numbers, dates and references

Rows of `date_observations.tsv` (inputs in `date_inputs.txt`, read by
`dates_references_calculate` in `sheetrs-formula`).

| Behaviour | Example |
| --- | --- |
| `SQRT` takes 0 and `LN` does not; the numbers that are out of their domain are `Err:502`; `POWER` is the operator `^` of two arguments. | `SQRT(-1)`, `LN(0)`, `POWER(-8,1/3)` = -2, `POWER(0,-1)` = `#NUM!` |
| A serial date counts from 1899-12-30 and is cut towards its day; the dates before the year 1 are numbered from -1, and a year outside the range of 16 bits is its last month of the largest year or its first month of the smallest; a serial of more than 2147483647 or less than -2147483648 is `Err:502`, and one whose days from the first date overflow 32 bits (from 2146790054 in the date system of 1900) is the first month of the smallest year. The same holds in the date system of 1904, where serial 0 is 1904-01-01 (`date1904_observations.tsv`). | `YEAR(0)` = 1899, `MONTH(0)` = 12, `YEAR(-693594)` = -1, `MONTH(1E8)` = 12 |
| `DATE` cuts its arguments towards zero, takes a year under 50 as of the 2000s and from 50 to 99 as of the 1900s, carries months and days over, and is `#VALUE!` for a date before 1582-10-15 or after the year 32767; the year is `Err:502` outside 0 to 32767 and the month and the day outside -32768 to 32767. | `DATE(20,1,1)` = 43831, `DATE(50,1,1)` = 18264, `DATE(2020,13,1)` = 44197, `DATE(1582,10,14)` = `#VALUE!`, `DATE(1582,10,15)` = -115858, `DATE(2020,1,32768)` = `Err:502` |
| `DAYS360` counts months of 30 days from the dates cut down to their days (`DAYS360(-1.5,1)` is the day -2 to the day 1): by the US method a start on the 31st or on the last day of February is the 30th, and an end on the 31st is the 30th when the start is; by the European method both 31st are the 30th. The end of February is not changed. | `DAYS360(DATE(2020,1,31),DATE(2020,3,31))` = 60, `DAYS360(DATE(2019,2,28),DATE(2019,2,28))` = -2, `DAYS360(DATE(2021,2,28),DATE(2021,3,1),TRUE)` = 3 |
| `TODAY` and `NOW` take no argument and are the moment of the calculation. | `TODAY(1)` = `Err:508`, `INT(NOW())=TODAY()` |
| `OFFSET` moves a reference by rows and columns, keeping its size or taking the height and width given, which must be 1 or more; a place outside the sheet is `Err:502` and an argument that is not a reference is `Err:504`. | `OFFSET(A1,1,1)` = 5, `SUM(OFFSET(A1,0,0,3,2))` = 21, `OFFSET(A1,-1,0)` = `Err:502`, `OFFSET(1,1,1)` = `Err:504` |

## Number formats

Rows of `format_observations.tsv` (inputs in `format_inputs.txt`, read by
`numbers_written_formatted` in `sheetrs-formula`): `TEXT` with its formats
and `DOLLAR` with its decimals.

| Behaviour | Example |
| --- | --- |
| A format has up to four sections, for positive numbers, negative ones, zero and texts; with one section a negative number takes a `-` unless it is written as zero, and with more the section of a negative number writes its own sign. | `TEXT(-1,"#,##0;(#,##0)")` = `(1)`, `TEXT(-0.004,"0")` = `0` |
| The digits are the 15 significant digits of the number, rounded half up at the last place, with zeros after them. | `TEXT(2.5,"0")` = 3, `TEXT(123456789012345678,"0")` = `123456789012346000` |
| `0` writes a zero where the number has no digit, `#` writes none, and `?` writes a space as wide as a digit (U+2007); an optional place after the decimal point writes its zero when a place that is not optional follows it. | `TEXT(0,"#")` is empty, `TEXT(0.5,"#.##")` = `.5`, `TEXT(0.5,"[$$-en-US]#.##0")` = `$.500` |
| A comma between places groups the digits by thousands, and one after the last place divides by a thousand each. | `TEXT(1234.5,"#,##0")` = `1,235`, `TEXT(1234567.891,"#,##0,")` = `1,235` |
| `%` writes a percent sign and multiplies by 100; `E+` and `E-` write an exponent of at least the digits it has places for; `[$$-en-US]` writes `$`; quoted text, a character after a backslash and the other characters are written as they are, `_` and the character after it as a space, and `*` and the character after it not at all. | `TEXT(0.5,"0%")` = `50%`, `TEXT(0.5,"0.0E+00")` = `5.0E-01` |
| A point after the first one is written as it is, and the digits after the first go on in the places that follow. | `TEXT(12.3456789,"[$$-en-US]#.###.##0")` = `$12.345.679` |
| `General` and `@` write a number as `General` does: in full from `1E-14` up to `1E15`, and with 15 digits and an exponent of two digits outside that range (probed at `1E-10`, `1E15` and `1E21`). A text is written as it is unless the format has a text section, and an empty text is empty. | `TEXT(1E21,"General")` = `1.00000000000000E+21` |
| `DOLLAR` rounds to the decimals, which are cut down to the next whole number below, writes `$` and thousands separators and puts the sign before the `$`; more than 15 decimals is `Err:502`; a rounded number that is zero has no sign. | `DOLLAR(1234.567)` = `$1,234.57`, `DOLLAR(-1,-1)` = `$0`, `DOLLAR(1,-0.5)` = `$0` |

## The evaluator

`compile` turns the tree of a formula into closures once, resolving its references then, and
`Compiled::evaluate` runs them for each calculation in a cell; `evaluate` compiles and runs once.
Closures are the form that stays: they are what each calculation runs, so every function of the
catalog is written once, as a node. `operators_calculate` checks the value of
every input of the table that is read, and `examples/eval_speed.rs` times one formula (indicative
only). The expression of a name is compiled each time the name is read.

## Mathematical functions

| Behaviour | Test |
| --- | --- |
| The trigonometric functions of a number beyond `2^64` in size are `#VALUE!`; `COT` and `CSC` of 0, `COTH` and `CSCH` of 0 are `#NUM!`; `COSH`, `SINH` and `EXP` that overflow are `#NUM!`. | `mathematical_functions_calculate` in `sheetrs-formula` |
| `ACOS` and `ASIN` outside `[-1, 1]` are `#NUM!`; `ACOSH` below 1, `ATANH` at or beyond 1, `ACOTH` within `[-1, 1]`, `LOG` and `LOG10` of a number that is not over 0 or with a base of 1 or less, `FACT` of a negative number and `SQRTPI` of one are `Err:502`; `FACT` of 171 or more is `#VALUE!`. | same |
| `ASINH`, `ACOSH` and `ATANH` are calculated with the formulas of the library of the oracle (a logarithm of a sum with a square root, `log1p` for the small ones), `DEGREES` as `x / pi * 180` and `RADIANS` as `x / 180 * pi`, `LOG` as the quotient of natural logarithms, and `FACT` as a product from the number down. | same |
| The exponential, logarithmic, power, trigonometric and hyperbolic functions give the same bits on every platform, because they are calculated by the `libm` crate and not by the library of the platform; against the oracle (glibc) they may differ in the last places by what each function's row of `numeric_tolerances.tsv` approves, and the others are compared to the bit (see [numeric-exceptions.md](../../numeric-exceptions.md)). | `transcendental_bits_platform_independent` in `sheetrs-formula` |
| `EVEN` and `ODD` round away from zero, a number that is a whole one when written with 15 digits being that one (`ODD(1+1E-15)` is 1), and `ODD(0)` is 1. | same |
| `COMBIN` is a running product that starts at `n / k`, so `COMBIN(60, 30)` is not the exact count; `COMBINA(n, k)` is `Err:502` when `n < k`, and its arguments are checked for sign before they lose their decimals. | same |
| `QUOTIENT`, `MROUND`, `SQRTPI` and `MULTINOMIAL` report a call with the wrong number of arguments as `Err:504`, as the add-in functions do; the rest of the group report it as the other functions. | same |
| `BITAND`, `BITOR`, `BITXOR`, `BITLSHIFT` and `BITRSHIFT` take whole numbers from 0 to `2^48 - 1` (`Err:502` outside it); a left shift can give a number beyond `2^48`. `GCD` and `LCM` take whole numbers from 0 up, read a text that is a number written in the call as that number, and give `Err:504` for an error. | same |
| `CEILING.MATH` and `FLOOR.MATH` (what XLSX writes as `_xlfn.CEILING.MATH` and `_xlfn.FLOOR.MATH`) take a second argument that is optional and a mode for the negative numbers; the two-argument `CEILING.XCL` and `FLOOR.XCL` are what XLSX calls `CEILING` and `FLOOR`. `CEILING` and `FLOOR`, which only ODS names without a prefix, give `Err:502` for a number and a step of different signs, take 1 or -1 as the step when it is omitted, and round a negative number by the mode as `CEILING.MATH` does but toward zero where it goes toward infinity. `CEILING.PRECISE`, `FLOOR.PRECISE` and `ISO.CEILING` go always toward the direction of their name. | same and `native_rounding_functions_calculate` in `sheetrs-formula` |
| `SUMSQ` and `PRODUCT` take a text written in the call as `#VALUE!`, and `PRODUCT` of nothing is 0. | same |

## Logical and information functions

| Behaviour | Test |
| --- | --- |
| `NOT` reads a number, a boolean, a text that is a number or `TRUE` or `FALSE`, and an empty cell as `TRUE`; any other text is `#VALUE!`. | `logical_information_functions_calculate` in `sheetrs-formula` |
| `XOR` counts the numbers and booleans of its arguments that are not 0, ignores the texts and the empty cells of a reference, is `#VALUE!` when it finds none or a text written in the call, and the first error otherwise; a text inside an inline array is `Err:502`. | same |
| `ISERR` is every error but `#N/A`; `ISERROR` every error; `ISNA`, `ISTEXT`, `ISNONTEXT` (a text of any length, an empty one too, is a text) and `ISLOGICAL` read the value, a reference to several cells being its value by implicit intersection. `ISREF` is true for a reference. | same |
| `ISEVEN` and `ISODD` cut the decimals of a number; a text and an empty cell are `Err:504`, an error in a cell is that error. | same |
| `N` is the number of a number or a boolean and 0 for a text or an empty cell; `TYPE` is 1 for a number, 2 for a text, 16 for an error, 64 for an array, and 8 for a boolean read from a cell, where a `TRUE` written in the call is 1. | same |
| `NA` is `#N/A`; `IFNA` gives its second argument for a first one that is `#N/A`, and `Err:518` when the first is missing. | same |
| `SWITCH` gives the result of the first case equal to the expression (numbers by value, texts without regard to case, a text that is a number equal to that number), the last odd argument if none is, and `#N/A` if there is none; a number against a text case that is not a number is an open defect. | same |

## Date and time functions

| Behaviour | Test |
| --- | --- |
| `DAY`, `HOUR`, `MINUTE`, `SECOND`, `WEEKDAY`, `TIME`, `DAYS`, `EDATE`, `EOMONTH`, `WEEKNUM`, `ISOWEEKNUM` and `DATEDIF` give the value or the error of the oracle for the dates, times, texts, booleans, errors and out-of-range numbers of the table, in the 1900 date system; the 1904 and custom systems are not compared with the oracle. | `date_time_functions_calculate` in `sheetrs-formula` |

## Text functions of the catalog

| Behaviour | Test |
| --- | --- |
| `CLEAN` removes the control characters, `TRIM` the spaces at the ends and the repeated ones inside, `PROPER` writes in capitals the first letter of each run of letters and in small letters the rest, `ROT13` rotates the letters of the Latin alphabet; the last one reports a wrong number of arguments as `Err:504`. | `catalog_text_functions_calculate` in `sheetrs-formula` |
| `T` is the text of a text and the empty text for any other value; `#N/A` is `Err:517`. | same |
| `CODE` is the first byte of the first character as UTF-8, and 0 for a character beyond `U+FFFF` or for no text; `UNICODE` is the code point of the first character and `Err:504` for no text; `UNICHAR` is the character of a code point, `Err:502` outside `0` to `U+10FFFF`. | same |
| `MID`, `REPT` and `SEARCH` give `Err:502` for a negative count or a start below 1, `MID` before it looks at the start; `SEARCH` takes `?`, `*` and `~` as wildcards, ignores case, is `#VALUE!` for an empty pattern and does not find a match that starts at the end. | same |
| `ROMAN` turns a number from 0 to 3999 (the decimals cut) into the form from 0 to 4 that the second argument asks for, `Err:502` outside them; `ARABIC` reads a numeral (letters of any case, an empty text is 0), and gives `Err:502` for what is not one, which includes a numeral whose groups grow or that continues after a subtractive pair (`IIX`, `VV`, `XIXI`). | same |
| `BASE` writes a whole number from 0 up in a radix from 2 to 36, padded with zeros to the length asked; `DECIMAL` reads a text of digits of the radix, with spaces only before it. | same |
| `FIXED` rounds to the decimals (the decimals cut, up to 15, `Err:502` beyond) and writes the number with the thousands separator unless the third argument is not 0; the decimals are read before the number. | same |

## Statistical functions

| Behaviour | Test |
| --- | --- |
| `MEDIAN`, `MODE`, `STDEV`, `VAR` and their variants, `AVEDEV`, `DEVSQ`, `GEOMEAN`, `HARMEAN`, `KURT`, `SKEW`, `COUNTA`, `LARGE`, `TRIMMEAN`, `PERCENTILE`, `QUARTILE`, `PERCENTRANK`, `RANK`, `PERMUT`, `FISHER`, `STANDARDIZE`, and the `A` forms read a text in a range as nothing (or as 0 in the `A` forms; `COUNTA` counts it) and a text written in the call as `Err:504` (or 0); a mode with no repeated number is `#VALUE!`; the sample deviation of one number is `#DIV/0!`. | `statistical_functions_calculate` in `sheetrs-formula` |
| The bits of the sums and the statistics are the oracle's, which adds in an order of its own: `SUM` adds each column of a reference apart, with compensation, and then the sums; `PRODUCT`, `SUMSQ` (with compensation), `VAR`, `VARP`, `STDEV`, `STDEVP` and `DEVSQ` take the arguments from the last to the first and the cells of a reference in order by column, and the last four add the mean with compensation and the squares of the deviations without it; an error written in the call wins over those of cells; `SKEW` is `sum·n/(n-1)/(n-2)` of the cubes `d·d·d`, and `KURT` takes the square of `d·d` twice. `LINEST` of one variable with an intercept gives all its cells to the bit (`slope = sxy/sxx` with compensated sums of deviations, `intercept = ȳ - slope·x̄`, `sey/sqrt(sxx)`, `sey·sqrt(1/n + x̄²/sxx)`). | `reduction_bits_random_data` (oracle, 120 random data sets, in `sheetrs-calc`) and `statistical_functions_calculate` |
| `CORREL`, `COVAR`, `COVARIANCE.P`, `COVARIANCE.S`, `PEARSON`, `RSQ`, `SLOPE`, `INTERCEPT`, `STEYX`, `FORECAST` and `SUMX2MY2` and `SUMX2PY2` take two lists of the same size (`Err:502`, `#VALUE!` for the sums) and leave out the pairs that hold a text; `SUMXMY2` gives `#VALUE!` for a text. | same |
| An error written inside an inline array makes the array `Err:539`, for every function. | same |

## Engineering functions

| Behaviour | Test |
| --- | --- |
| The conversions between binary, octal, decimal and hexadecimal take at most ten digits, write a negative number in two's complement, and pad to the places given (`Err:502` outside 1 to 10 or when the digits do not fit); `DEC2HEX` rounds a negative number down and the others toward zero; `DELTA` and `GESTEP` and `FACTDOUBLE` give the value of the oracle. | `engineering_functions_calculate` in `sheetrs-formula` |
| The complex numbers are texts such as `3+4i` or `2j`; the functions write the result with 15 significant digits and the suffix of their argument. | same |

## Calendar functions

| Behaviour | Test |
| --- | --- |
| `DAYSINMONTH`, `DAYSINYEAR`, `ISLEAPYEAR`, `WEEKSINYEAR` (ISO weeks), `EASTERSUNDAY`, `YEARS`, `MONTHS` and `WEEKS` (whole intervals or calendar changes), `NETWORKDAYS` and `WORKDAY` with their `.INTL` forms and weekend codes, `YEARFRAC` in its five bases, `DATEVALUE` and `TIMEVALUE` give the value of the oracle. | `calendar_functions_calculate` in `sheetrs-formula` |
| A text that writes a date or a time (`2023-01-15`, `1/15/2023`, `Jan 15 2023`, `10:30 PM`) is a number wherever a number is read, counted from the zero of the date system of the workbook (also in 1904). | same |

## Database functions

| Behaviour | Test |
| --- | --- |
| The functions of a database read the records of a range whose first row names its fields, and the criteria of another whose first row names the same fields; the cells of a row of criteria are all to be satisfied and a record needs one row. A field that does not exist, or a header of the criteria that is not a field, is `Err:504`; a count with no field counts the records. | `database_functions_calculate` in `sheetrs-formula` |

## Financial functions

| Behaviour | Test |
| --- | --- |
| `PMT`, `FV`, `NPER`, `ISPMT`, `SLN`, `SYD`, `NPV`, `EFFECT`, `NOMINAL`, `PDURATION`, `RRI`, `FVSCHEDULE`, `DOLLARDE` and `DOLLARFR` give the value of the oracle, except the inputs listed as open defects; `PMT` uses the logarithm and exponential of `1+rate`, which gives its value for payments at the end of the period. | `financial_functions_calculate` in `sheetrs-formula` |
| `IRR` iterates Newton's method on the net present value, adding the terms `flow / (1 + rate)^i` and the derivative with the compensated sum of the oracle, and answers the iterate whose step is under `IRR_STEP`; after `IRR_ITERATIONS` iterations without that, or with no positive or no negative flow, it is `Err:523`. | `financial_functions_calculate` in `sheetrs-formula` |

## Distributions

| Behaviour | Test |
| --- | --- |
| The normal, gamma, chi-squared, beta, t, F, binomial, negative binomial, Poisson, exponential, Weibull, log-normal and hypergeometric distributions, their inverses, `GAMMALN`, `GAMMA`, `CONFIDENCE.NORM`, `ERF` and `ERFC`, with their old names, give the value of the oracle within the tolerance of the project, except for the inputs listed as open defects; a probability or a parameter out of its range is `Err:502`, and the old names clamp a value out of range to the limit (0 or 1) where the new ones refuse it. | `distributions_functions_calculate` in `sheetrs-formula` |

## Matrix and array functions

| Behaviour | Test |
| --- | --- |
| `TRANSPOSE`, `MMULT`, `MDETERM`, `MINVERSE` (LU decomposition with partial pivoting whose entries are updated as `(pivot·entry − under·over)/pivot` and whose substitutions add with compensation, which gives the oracle's bits; `minverse_distance_by_order` in `sheetrs-calc`), `MUNIT`, `SEQUENCE`, `FREQUENCY` and `MODE.MULT` give a rectangle; an error in an argument, a text or an empty cell is that error or `#VALUE!` in every cell, a rectangle of the wrong shape is `Err:502`. | `matrix_functions_calculate` in `sheetrs-formula` |
| `TREND`, `GROWTH`, `LINEST` and `LOGEST` fit one line (sums of the deviations) or several variables (QR decomposition by Householder reflections, centred when the intercept is fitted); the coefficients come last first, the statistics in five rows, and an unused cell is `#N/A`. Data that is a text or an empty cell is `Err:502`, a variable that does not vary `#VALUE!`, and `GROWTH`/`LOGEST` take positive values only. | same |
| `CHOOSECOLS`, `CHOOSEROWS`, `DROP`, `TAKE`, `EXPAND`, `HSTACK`, `VSTACK`, `TOCOL`, `TOROW`, `WRAPCOLS`, `WRAPROWS`, `SORT`, `SORTBY`, `FILTER` and `TEXTSPLIT` read their arguments as arrays, pad with `#N/A` where the pieces differ in size, and answer `Err:504` to an argument out of its range (`Err:502` for `DROP` and `EXPAND`, `#N/A` for `TAKE` of 0, `Err:533` for a `FILTER` of nothing and `Err:536` for a text in its condition). | `array_functions_calculate` in `sheetrs-formula` |
| `SORT` and `SORTBY` are stable and order numbers (booleans among them) before texts, which compare without regard to case, and the empty cells last. | same |

## Lookups, references and the workbook

| Behaviour | Test |
| --- | --- |
| `XLOOKUP` and `XMATCH` look the value up in a row or a column (`Err:504` in another shape), with the match modes `0`, `-1`, `1` and `2` (wildcards) and the search modes `1`, `-1`, `2` and `-2` (binary search); `XLOOKUP` gives the row or the column at the place found, as the cells of the range when the returned values are a range, and maps over a value to look up or a value for what is not found that is a rectangle. | `lookups_calculate` in `sheetrs-formula` |
| `LOOKUP` looks for the last item not larger than the value by binary search (numbers before texts, texts without regard to case) in the vector, or in the first row or column of a rectangle that gives the last column or row; `CHOOSE` truncates its index (`Err:502` out of range, `#VALUE!` for a text) and gives the argument itself, a reference included. | same |
| `ADDRESS` writes `$A$1` forms in A1 or R1C1, with the sheet before a dot (A1) or an exclamation mark (R1C1) and quoted when it is not a plain name; `AREAS` counts the areas of a reference; `ERROR.TYPE` numbers an error from 1 to 7 (`#N/A` for the others) and `ERRORTYPE` gives the number of the error of the oracle; `SHEET` and `SHEETS` count from the workbook; `HYPERLINK` gives its label or its address; `INDIRECT` reads A1 or R1C1 text (also on another sheet, with `!` or `.`) into a reference. | `reference_functions_calculate` in `sheetrs-formula` |
| `CELL` answers `address`, `col`, `row`, `sheet`, `contents`, `type`, `prefix`, `color`, `parentheses`, `protect`, `width`, `format` and `coord`; `INFO` answers `recalc`, `numfile`, `system`, `osversion`, `release` and `#N/A` for `origin`, `directory` and the memory types; `COLOR` packs the channels into a number, and `EUROCONVERT` converts between the currencies of the euro by their fixed rates, rounded to the decimals of the currency unless the full precision is asked, with a triangulation of at least three digits. | `workbook_functions_calculate` in `sheetrs-formula` |
| `STYLE` gives 0, `DDE` is `#N/A` and `GETPIVOTDATA` is `#REF!`. | same |

## Aggregates and random numbers

| Behaviour | Test |
| --- | --- |
| `SUBTOTAL` with the codes 1 to 11 and 101 to 111 is the aggregate it names over the references; `AGGREGATE` with the functions 1 to 19 and the options 0 to 7 ignores the errors of the references when the option says so; the functions 14 to 19 take a position in a fourth argument. | `aggregates_rest_calculate` in `sheetrs-formula` |
| `SUBTOTAL` with the codes 1 to 11 and 101 to 111 and `AGGREGATE` with the options 1, 3, 5 and 7 leave out the cells of the rows that a filter hides, and `SUBTOTAL` with the codes 101 to 111 and `AGGREGATE` with the options 1, 3, 5 and 7 those of the rows hidden by hand too (see [row and column attributes](../model/lines.md)), in each sheet of a range of sheets and in each piece of a reference, for the functions of `AGGREGATE` with a position too, and the errors and texts of those cells are not read; an array that the call calculates (`A2:A11*1`) has no rows to hide. `SUBTOTAL` with any code and `AGGREGATE` with the options 0 to 3 leave out the cells whose formula calls `SUBTOTAL` or `AGGREGATE`, also inside a larger formula, and a cell that only reads one is counted. The data of `AGGREGATE` are calculated as an array. | `hidden_rows.rs` in `sheetrs-formula`, `subtotal_excludes_itself` in `sheetrs-calc`, `subtotal_aggregate_skip_hidden_rows` and `filtered_rows_leave_subtotal_aggregate` in `sheetrs-ops` (oracle) |
| `SERIESSUM` adds the coefficients, read row by row, times the power of `x`; `RAWSUBTRACT` subtracts without rounding to zero; `ROUNDSIG` rounds to significant digits, half away from zero. | same |
| `RAND`, `RAND.NV`, `RANDBETWEEN` (from the upper whole number of the lower limit to the lower whole number of the upper one) and `RANDARRAY` take their numbers from a generator seeded by the clock; the tests check what does not depend on the numbers drawn. | same |

## Text that splits, converts and counts in bytes

| Behaviour | Test |
| --- | --- |
| `NUMBERVALUE` reads a number written with the decimal and group separators given (none when they are not given), ignoring spaces and counting each trailing `%`; `TEXTBEFORE` and `TEXTAFTER` find the instance from the start or the end among non-overlapping delimiters; `ENCODEURL` writes every byte but letters, digits, `-` and `_` as `%XX`; `BAHTTEXT` spells the baht and the satang in Thai; `REGEX` replaces the first, the n-th or every match (`$0` to `$9` are the groups). | `text_conversions_calculate` in `sheetrs-formula` |
| `FILTERXML` reads the document and selects with an XPath 1.0 expression (the axes, the predicates and the functions of nodes, texts and numbers); it gives the first node, or the number, text or boolean of the expression, `#N/A` for no node and `#VALUE!` for a document or an expression it cannot read. | same |
| `WEBSERVICE` does not connect to anything: it gives `Err:540` for any address, as the oracle does without a network. | same |
| `LENB`, `LEFTB`, `RIGHTB`, `MIDB`, `FINDB`, `SEARCHB` and `REPLACEB` count two bytes for the characters of the wide scripts, the half and full width forms and the characters beyond the basic plane (the ranges are in `fullwidth` and `bytes`), and a cut that splits one of them leaves a space; `ASC` and `JIS` convert the width of the characters by the table `widths.tsv`, `JIS` joining a half width katakana with its sound mark. | `width_functions_calculate` in `sheetrs-formula` |

## Bessel functions and units

| Behaviour | Test |
| --- | --- |
| `BESSELI` is the series, `BESSELJ` the series below 1 and the backward recurrence above, `BESSELK` the polynomial approximations of orders 0 and 1 with the upward recurrence `K(n+1) = K(n-1) + n * (2/x) * K(n)` (as the oracle's values, exact only to seven digits, show) and `BESSELY` the series below 25 and the asymptotic expansion above; the order is cut towards zero, `Err:502` for a negative order, for `BESSELK` and `BESSELY` an argument that is not positive, and for `BESSELK` a result that is not finite. | `bessel_calculate` in `sheetrs-formula` |
| `CONVERT` takes the units of `units.tsv` (and the prefixes of the metric system for those that take them, to the power of the dimension for area and volume, and the binary prefixes for `bit` and `byte`), multiplies the number by the factor of the unit it goes to and divides by the one it comes from, and goes through kelvin for the temperatures; a unit that is unknown, or of another kind, is `Err:502`; `CONVERT_OOO` is `#N/A` for every call, as the oracle answers. | `convert_calculate` in `sheetrs-formula` |

## Fourier transform

| Behaviour | Test |
| --- | --- |
| `FOURIER` transforms a column (grouped by columns) or a row (grouped by rows) of real numbers, or two of them as the real and imaginary parts, into two columns, the real and imaginary parts; the fourth argument gives the magnitude and the phase instead, the third the inverse (divided by the count), and the fifth sets to 0 what is smaller than the amplitude. The twiddle factors are exact at the quarter turns. | `fourier_calculate` in `sheetrs-formula` |

## Options

| Behaviour | Test |
| --- | --- |
| `OPT_PROB_HIT(spot, volatility, drift, time, low, high)` is the probability that a geometric Brownian motion touches the lower or the upper barrier (a 0 is no barrier) within the time: the reflection formula for one barrier and the method of images for two, 1 when the spot is already beyond a barrier, `Err:502` for a spot, a volatility or a time out of range. | `options_calculate` in `sheetrs-formula` |

| `OPT_PROB_INMONEY(spot, volatility, drift, time, low, high, strike, "call"\|"put")` is the probability that the price ends between the limits (a 0 is no limit) and above the strike for a call or below it for a put. | same |
| `OPT_TOUCH(spot, volatility, rate, foreign rate, time, low, high, "dom"\|"for", "in"\|"out", "cont"\|"exp"[, greek])` is a touch (knock in) or no-touch (knock out) paying one domestic unit, or one foreign asset, discounted at the rate; observed continuously it uses the probability of touching, at maturity the probability of ending outside (in) or between (out) the limits. `OPT_BARRIER(spot, volatility, rate, foreign rate, time, strike, low, high, rebate, "call"\|"put", "in"\|"out", "cont"\|"exp"[, greek])` is the vanilla payoff cut to the corridor (continuous: the price never left it; at maturity: it ends in it), knock in being the vanilla value less the knock out, and the rebate being paid at maturity when the barrier is touched (out) or is not (in). The greeks (`delta`, `gamma`, `theta`, `vega`, `volga`, `vanna`, `rho`, `rhof`) are central differences. | same |

## Forecasts by exponential smoothing

| Behaviour | Test |
| --- | --- |
| The `FORECAST.ETS` functions put the values on a regular timeline (the smallest step; `Err:502` for a timeline that is not a multiple of it, `Err:503` for fewer than two points), complete the gaps by interpolation (or zeros) and aggregate the repeated times; the additive forecast with a detected season (the lag at which the deviations from a line repeat) is the value of the oracle for the series that were probed. `FORECAST.ETS.STAT` gives the step as type 8 and the length of the season as type 9. | `ets_functions_calculate` in `sheetrs-formula` |

## Securities and depreciation

| Behaviour | Test |
| --- | --- |
| `DISC`, `PRICEDISC`, `YIELDDISC`, `INTRATE`, `RECEIVED`, `ACCRINTM`, `ACCRINT`, `PRICEMAT` and `YIELDMAT` use the fraction of the year of the basis (as `YEARFRAC`); `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `COUPNCD`, `COUPNUM` and `COUPPCD` step back from the maturity by the months of the frequency (to the end of the month when the maturity is there); `PRICE` is the sum of the discounted coupons less the accrued interest; `VDB` is the declining balance with a switch to the straight line, interpolated within a period; `AMORLINC` and `AMORDEGRC` follow the French system; `ODDLPRICE` and `ODDLYIELD` use the fractions of the year of the basis, and `ODDFPRICE` and `ODDFYIELD` are `Err:502` for the arguments the oracle rejects and `#VALUE!` for the others, as the oracle answers. | `bonds_calculate` in `sheetrs-formula` |

## Sums, near-equal numbers and errors of aggregates

Measured with `LibreOffice` 26.8 (tests `sum_last_cancels`, `near_equal_numbers` and `sum_error_order` of `sheetrs-calc`).

| Behaviour | Test |
| --- | --- |
| Two numbers are equal for `=`, `<`, `-` and `+` when they differ by less than `2^-48` of the smaller one, or by less than half a unit of the 15th significant digit of the smaller one (`1-(1-3.6E-15)` is `3.55E-15`, `1+4.8E-15-1` is 0); whole numbers below `2^53` whose difference is whole are equal only when identical (`SUM(1E15,1,-1E15)` is 1, `SUM(1E15,0.5,-1E15)` is 0). | `near_equal_numbers` |
| A sum adds with compensation and cancels only at the last number it adds: when that number is the opposite of what the others give (compensation included) the result is 0, in the middle the compensation survives (a column of `1E16`, ones and `-1E16` in the middle keeps the ones). | `sum_last_cancels` |
| The arguments of `SUM`, `AVERAGE`, `MIN` and `MAX` are taken from the last to the first (`SUM(1E16,-1E16,1)` is 0, `SUM(1,1E16,-1E16)` is 1). | `sum_last_cancels` |
| The arguments are read from the last. A column of a reference gives its first error, and `SUM` the first error of the last block of formulas that has one (a block is the cells with a formula, or an error, that follow each other in the column; a number, a text or an empty cell ends it). The error of a text written in the call and the error of a column take place in the order of the walk, the first one found decides, and an error written in the call (calculated before the call is read) decides before both. | `sum_error_order`, `aggregate_column_patterns` (every column of four cells over six kinds) and `aggregate_order_random` (areas, unions and literals over random cells, 24 grids) |
| A number that is not whole and has 16 digits or more before the point is written with an exponent when joined to a text (`1000000000000000.1&""` is `1E+015`). | `joined_big_numbers` |
| A formula that gives a reference to an empty cell (also through `IF` and parentheses, or as the empty item of an array of several items) is `Value::EmptyResult`: the workbook holds a 0 and the formulas that read it find it empty in comparisons and type tests (`A2<>""` is `FALSE`, `ISNUMBER(A2)` is `FALSE`, `COUNTIF(A2,"<>0")` does not count it, and `COUNTIF(A2,"=0")` and `COUNTIF(A2,"<1")` do) and 0 in the rest (`A2&"x"` = `0x`, `LEN(A2)` = 1). | `empty_result_reads_empty` in `sheetrs-calc` |
| The functions that fold their arguments (`SUM`, `SUMSQ`, `PRODUCT`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `MEDIAN`, `STDEV`, `STDEVP`, `VAR`, `VARP`, `SUBTOTAL`, `GEOMEAN`, `LARGE`, `SMALL`, `STDEV.S`, `STDEV.P`, `VAR.S`, `VAR.P`, `STDEVA`, `STDEVPA`, `VARA`, `VARPA`, `AVEDEV`, `DEVSQ`, `HARMEAN`, `KURT`, `SKEW`, `SKEWP`, `AVERAGEA`, `MAXA`, `MINA`, `MODE`, `MODE.SNGL`, `TRIMMEAN`, `PERCENTILE`, `QUARTILE`, `PERCENTRANK` (also with `.INC` and `.EXC`), `CORREL`, `PEARSON`, `SLOPE`, `INTERCEPT`, `RSQ`, `COVAR`, `COVARIANCE.P`, `COVARIANCE.S`, `STEYX`; each given an array written in it in `folded_statistics`; `INDEX`, `COUNTBLANK` and `MATCH` of such an array are not calculated item by item and stay open) calculate the arrays written in their arguments item by item for the functions of one value (`SUM(YEAR({44200,45200}))` is 4044, `SUM(({1,2}>1)*1)` is 1), and a range in them gives the cell that meets the formula, as outside an array formula (`SUM(ABS(A1:A3))` and `SUM(A1:A3*2)` are `#VALUE!` from another row); `SUMPRODUCT` calculates ranges item by item. | `rounding_lookups_and_texts` |
| An array written in a formula holds only constants (a number with a sign, a text, a boolean) and its rows are as long as each other; any other item (`{1+1}`, `{A1}`, `{--1}`, `{1%}`) and a ragged array are `Err:539`; `AND` and `OR` of an array with a text are `Err:502` and `NOT` of one whose text is not a number is false. | `arrays_and_traps` |
| A function that does not exist, called with arguments in the first argument of `IFERROR`, `ISERROR` or `ISNA`, makes the formula `Err:509`; elsewhere it is `#NAME?`. | `arrays_and_traps` |
| A text is read as a number with the spaces `U+0020`, `U+00A0` and `U+202F` around it and no other (a tab, a line feed and the spaces of 8192 to 8202 and 12288 make `Err:502`); with the negative forms of accounting (`(1)`, `$(5)`, `($5)`, `(1)%`, `(12:30)`, `5-`, `1,000-`) and not with `((1))`, `(-1)`, `(50%)`, `(1/2/2020)`, `5--`; a time has any hours, and minutes and seconds past 59 only in `TIMEVALUE`; `10:30.5` is minutes and seconds; the dates before 1582-10-15 are of the Julian calendar and 1582-10-05 to 14 are not dates. | `text_forms_read` |
| `ROUND`, `ROUNDUP` and `ROUNDDOWN` of whole numbers of 15 digits or more are exact (`ROUND(2^53+2,-1)`, `ROUND(1E15+4,-1)`, `ROUNDUP(9007199254740994,-1)`), and `ROUND(2.675,2)` is 2.68; `MOD` of 2^53 and more, `0.1+0.2-0.3` and its family are the oracle's. | `rounding_lookups_and_texts` |
| An approximate lookup skips a header of another kind in an array in order (`MATCH(2,{"h",5,3,1},-1)`, `MATCH(4,{"h",1,3,5},1)`, `LOOKUP(2,{"h",1,3})`, `VLOOKUP(2,{"h","a";1,"b";3,"c"},2,TRUE)`); a text with a line break compares, joins, finds and measures as the oracle does; `CHAR` and `CODE` of 128 to 255 are those of the oracle in the `C.UTF-8` locale; `UNIQUE` tells apart as it does `0`, `FALSE` and an empty text and the numbers that differ in the 15th digit; `WEEKNUM` of the modes 1, 2 and 21 and `ISOWEEKNUM` at the turn of the year, and `GCD` and `LCM`, are the oracle's. | `rounding_lookups_and_texts` |
| `SWITCH` of the number 0 against a text that is not a number is `#VALUE!`, and of any other number it is not equal to it; `TEXT` with `e+` and a single place for the exponent keeps the lower case (`TEXT(1234.5,"#,##0.0e+0")` is `1,234.5e+0`, `0.00e+00` is `E+03`). | `rounding_lookups_and_texts` |
| A text, a number written as a text (with spaces, an exponent, a percent sign, a comma, a date or `0x`) and an error give in `+`, `SUM`, `IF`, `&`, `ISNUMBER`, `COUNT`, `ISERROR`, `COUNTA`, `AVERAGE`, `MAX`, `VALUE`, `N`, `AND`, `NOT` and the comparisons what the oracle gives. A text that is empty in a file is an empty cell for the oracle (`A6+1` is 1), which the reader of each format has to do. | `input_types_agree` |
| `SEQUENCE`, `MUNIT`, `RANDARRAY` and `EXPAND` build up to 40 million cells (`MAX_FORMULA_ARRAY_CELLS`, which is not the limit of `sheetrs_core` for a table of cells; 16 million on WebAssembly, where 40 million cells peak at about 1.15 GiB under `wasmtime`: a limit of 1 GiB traps and one of 1.25 GiB passes) and are `Err:502` beyond. The cap is a choice of memory and not an observation of the oracle, so it is a deliberate difference: the engine peaks at 32 bytes a cell (316 MB at 1E7 cells, about 1.2 GiB at 40 million cells, measured with `examples/memory.rs` for `SEQUENCE`, `MUNIT` and `RANDARRAY`; `EXPAND` peaks at 0.9 GiB), and the oracle limits the array by the memory it can take, not by a count of cells. Measured in the 4 GiB container (`peak_memory_of_formula` for the engine, the peak resident memory of `soffice.bin` for the oracle, one formula per process): `SUM(SEQUENCE(1,N))` peaks at 153 MB for 1E6 cells, 273 MB for 1E7, 657 MB for 4E7, 1170 MB for 1E8 and 2192 MB for 2E8 and for 2.5E8 (the memory comes in blocks of 2 GiB); `SUM(MUNIT(14142))`, `SUM(RANDARRAY(14142,14142))` and `SUM(EXPAND({1},14142,14142,0))` (2E8 cells) peak at 1917, 2194 and 2193 MB. At 2.7E8 cells, and for `MUNIT(16500)`, `RANDARRAY(16500,16500)` and `EXPAND({1},16500,16500,0)` (2.7E8 cells), the office stops with `Unspecified Application Error` and the connection to it is lost, so it is neither an error value nor a result; the same happens at 1E9 and at 2^31-1 cells, within 0.3 s, and from 2^31 cells a cell is `Err:502`. The engine peaks at 37 MiB for 1E6 cells of `SEQUENCE`, `MUNIT` and `RANDARRAY`, 281 MiB for 9E6 (`MUNIT(3000)` and `RANDARRAY(3000,3000)`), 312 MiB for 1E7, 617 MiB for 2E7 and 1227 MiB at the cap of 4E7 (`SEQUENCE(1,4E7)`, `MUNIT(6324)`, `RANDARRAY(6324,6324)`); `EXPAND({1},6324,6324)` peaks at 922 MiB, and one cell over the cap is `Err:502` at 7 MiB. | `arrays_stop_at_cap`, `random_and_expand_above_ten_million`, `arrays_fill_cap` |

## Open defects

| Defect | Stage | Evidence and depends on |
| --- | --- | --- |
| The position that `MATCH` and `LOOKUP` find in a list that is not in order (`MATCH(3,{1,2,3,2,5},1)` is 3) is the one of a binary search: for an array written in the call a search that halves with `lo < hi`, answers at an equal item and goes up with `lo = mid + 1` reproduces 432 of 440 random cases (`MATCH(x,{..},1)`; 415 of 440 for type -1), and for a range 347 of 440 are not reproduced (a range is read through the cache of the lookups of the oracle). | M2 | The algorithm of the cache of lookups over a range is not isolated by the probe; data in order are exact. |
| A text constant with line breaks that a formula reads as a cell loses them in every format; in an ODS that production saved the oracle keeps them in some cells, where it loses them in an ODS converted from an XLSX, and the shape of the cell (one paragraph with a line feed, several paragraphs) does not tell them apart. | M2 | two cells of a production book show it (the text of a formula that concatenates constants that hold a line break); no probe on a document written from scratch reproduces the cases that lose them. |
| A dynamic array whose spill is free gives its first item in its own cell and writes nothing in the cells next to it, where the oracle writes the whole result; no private book shows it. | M2 | The cells that the spill would fill have no formula of their own, and the calculation writes only the cells of the arrays that the file declares. |
| The sum of a row of a reference, of an inline array and of several columns differs from the oracle's by 1 to 3 units of the last place in about one case in eight (`SUM(J1:P1)` over seven random numbers; a column, the arguments and single cells match to the bit). Neumaier, plain, classic Kahan, lanes of 2 to 16, groups of 2 to 16, pairwise trees and every order of the terms were fitted against 59 rows and 120 arrays and none reproduces all. | M2 | Not a defect of the compensation or of the order of the terms alone; the algorithm of the oracle for more than one column is not identified. |
| A dynamic array whose spill would pass the last row or column of the sheet, or whose result is filled by another dynamic array, is not blocked, and a change of the cells next to a dynamic array is only seen when every formula is calculated. | M2 | No private book is known to show it; the oracle is not probed there. |
| A lookup copies the cells of the range to compare them, `ROW` and `COLUMN` of a whole column build the vector of all its positions, a text pattern is turned to lower case for each cell compared, and `FORMULA` prints the formula again each time. | M2 | Depends on M7: Each is a cost of the evaluator that the vectorized core removes: the cells of a range are copied, and the names and the formulas are read again at each calculation. |
| A text lookup takes `*`, `?` and `~` as wildcards in every workbook; the oracle makes it a property of the document, which is not observed for ODS. | M2 | It is a setting of the application (see [localization](../model/l10n.md)). |
| An error written in the call is `Err:504` for `UNIQUE(#N/A)`, `ISEVEN(#N/A)`, `ISODD`, `XLOOKUP`, `XMATCH` and `LOOKUP`, and the error of a cell or of an expression for others (`FIXED(#N/A,"a")` is `#N/A`); the engine gives the error itself or `#VALUE!`. | M2 | Depends on the evaluator: it does not keep whether an argument is an error constant or the result of a calculation (`1/0` is not the same as `#DIV/0!` written for the oracle). |
| `CHOOSE` with an array as its index (`CHOOSE({1,2},A1:A3,B1:B3)` is a 3 by 2 array) gives the first choice, and `IF` with an array written in the call inside `SUM` (`SUM(IF({1,0,1},10,20))` is 40) does not map: `ROWS`, `COLUMNS` and `INDEX` of what a function of one value gives for an array (`ROWS(YEAR({44200,45200}))`) are `Err:504` or `#REF!` where the oracle gives the size and the item, and `CONCAT` and `TEXTJOIN` do not take it item by item. | M2 | Open: `CHOOSE` and `IF` are not in the list of functions that map, and the lazy evaluation of `IF` has no array mode. |
| `UNIQUE` reads the cells of the whole span of its range and keeps a key of text for each one. | M2 | Depends on M7: It is a cost of the evaluator that the vectorized core removes: the cells of a range are copied. |
| A format of a color or a condition in brackets (`[Red]0.00`, `[>3]0.0;0.00`) is written as the oracle does, a format of more than four sections is read with the first three and only the symbol of `[$$-en-US]` is kept; letters that are not quoted are not: `TEXT(0,"0.00;-0.00;zero")` is `z6605660o` in the oracle (era and date codes) and `zero` in the engine. | M2 | The letters are the codes of date of the gap table of `TEXT`; the oracle is not probed for the locale of a bracket other than the ones of that table. |
| The error of the aggregates follows the oracle for cells and ranges (`sum_error_order`; `AVEDEV`, `GEOMEAN`, `HARMEAN`, `KURT`, `SKEW`, `AVERAGEA`, `MAXA` and `MINA` take the arguments from the last, as `VAR`, `STDEV`, `DEVSQ`, `SUMSQ` and `PRODUCT` do), but `1/0` written in the call beats every other error in the oracle, a written `#N/A` is taken in the order of the arguments, and an inline array that holds an error is `Err:539`; `MEDIAN` and `MODE` take the first argument first. | M2 | Depends on the evaluator, as the error constants do: it does not tell a constant from a calculated error. Measured on 90 pairs for each function with `probe`. |
| A function that does not exist is `#NAME?`, and a missing operator (`Err:509`) when it is called with arguments inside the first argument of `IFERROR`, `ISERROR` or `ISNA`, which the engine does too (`IFERROR(NOSUCH(1),3)`); `IFERROR(1/0,NOSUCH(1))` is `#NAME?`. Other places where the parser of the oracle stops with `Err:509` (`#N/A A1`, `(#N/A,A1)`) are not read or give `#VALUE!`. | M2 | Open for the union and intersection of an error; the codes of the parser depend on where it stops. |
| `TEXTJOIN` that keeps empty cells expands a whole column to every row of the sheet, and `CONCAT` and `TEXTJOIN` copy the cells of a range before joining them. | M2 | Depends on M7: Each is a cost of the evaluator that the vectorized core removes: the cells of a range are copied, and the names and the formulas are read again at each calculation. |
| `REPT` fails with `#VALUE!` beyond 100 million characters, where the oracle gives the text (`LEN(REPT("a",100000001))` is 100000001) and fails with `Err:513` at `1E9`. | M2 | Deliberate: the length is capped as the arrays are, by memory; the limit of the oracle between those two sizes was not measured at the limit of memory. |
| `MOD` is the oracle's for dividends and quotients of 2^53 and more (`rounding_lookups_and_texts`). `ROUND`, `ROUNDUP` and `ROUNDDOWN` add the correction of the oracle (9 units of the 16th digit, none from 1E14) and agree in 1466 of 1500 random inputs; the rest are `ROUNDUP` and `ROUNDDOWN` of numbers with many digits (`ROUNDUP(0.030000000000000006,15)`, `ROUNDUP(1000000000000000.5,3)`), where the oracle rounds on another rule.; `ROUND` and `ROUNDUP` of numbers just under a power of ten (nine powers, eight steps each, `rounding_lookups_and_texts`) are exact, which tests the exponent that the correction takes from the logarithm, and `ROUNDDOWN` of them differs in 27 of 252 inputs because the oracle corrects a number only when it is 3 to 16 units of the last place under the integer (about 6.7E-16 of it) and the engine up to 9E-15. | M2 | Open for `ROUNDUP` and `ROUNDDOWN` with 14 or more places and for `ROUNDDOWN` under an integer; `ROUND` is exact in the inputs measured. |
| The names are looked up, parsed and compiled at each calculation. | M2 | Depends on M7: Each is a cost of the evaluator that the vectorized core removes: the cells of a range are copied, and the names and the formulas are read again at each calculation. |
| `MULTINOMIAL` gives the exact count where the oracle gives a number that carries the error of its gamma function (`MULTINOMIAL(1,170)` is `170.99999999999994`, `MULTINOMIAL(1,171)` `171.9999999999999`, `MULTINOMIAL(1,1E5)` `100000.9999999994`, `MULTINOMIAL(85,86)` `1.818334831997089E+50`), and refuses `MULTINOMIAL(1E10)` with `Err:502`. | M2 | The routes `exp(lgamma)` and `tgamma` of glibc do not give those bits: the gamma function of the oracle is not reproduced. |
| `ISEVEN(#N/A)` and `ISODD(#N/A)` are `Err:504` in the oracle (see the error constants above); `SWITCH` of 0 against a text case that is not a number is `#VALUE!`, `NOT` of an array written in the call whose text is not a number is false and `AND` and `OR` of an array with a text are `Err:502`, as the engine does. | M2 | The first depends on the evaluator, as the error constants do. |
| `FIXED(#N/A,"a")` and `FIXED(1/0,"a")` are `#VALUE!` where the oracle gives the error of the first argument (the error constants above); `PROPER`, `SEARCH`, `UPPER` and `LOWER` of the special letters (`ǆ`, `ß`, `İ`) are the oracle's. | M2 | The first depends on the evaluator, as the error constants do. |
| The order of texts with accents is not the one of the collation of the locale in the letters the table of collation does not hold. | M2 | See [localization](../model/l10n.md). |
| The expression of a defined name is read in the grammar of the workbook and evaluated where the formula is; its relative references are not moved from the base cell. | M2 | No private book is known to use a relative reference in a name; the rounds of the closure measure it if one does. |
| The union and the intersection of an error operand: `(#N/A,A1)` is `Err:509` and `SUM((A1,#N/A))` is `#N/A` in the oracle, `#VALUE!` in the engine, and a name whose expression cannot be read gives `#NAME?` (not probed). | M2 | Open: the parser of the engine reads no `#N/A:A2`. |
| A formula that cannot be parsed has the error of the oracle (`Err:520`, `Err:510`, `Err:508`, `Err:509`) and is not evaluated. | M2 | The codes depend on where the parser stops, which the closure of the private books measures. |
| `PMT`, `IPMT`, `PPMT`, `CUMIPMT` and `CUMPRINC` with the payments at the start of the period (`type` 1) differ from the oracle's in the last places: `PMT` is the oracle's to the bit in 273 of 598 random inputs (and the formula of the end of the period, `-(fv+pv*exp(e))*r/expm1(e)` with `e=n*log1p(r)`, in 250 of 250), and at `n=1` the oracle's result carries 1 to 5 units of error that no ordering of the quotient of `pv`, `T=exp(e)`, `1+r`, `expm1(e)` and `r` reproduces (all the products and quotients of up to four of them, `T=pow(1+r,n)`, the formulas with `1-1/T`, with `pow(1+r,-n)` and with the annuity factor `(1+r)*(T-1)/r`, and the same in the 64 bits of mantissa of an extended type were tried, none above 273); with the payments at the end they match to the bit except for `libm` (see [numeric exceptions](../../numeric-exceptions.md)), and `PV` is the formula of the oracle. `RATE` and `XIRR` iterate as the oracle does (see `numeric-exceptions.md` for the form of the iteration), and their differences are those of `libm::pow` and the root at -1 of `RATE(10,-100,0,100)`; `financial_known.txt` keeps the input of `DDB` that is not reproduced. | M2 | The formula of the oracle for the payments at the start of the period is not identified; `oracle_probe.rs` asks the oracle for the bits of any list of formulas. |
| `PERMUT(170,170)` and `PERMUT(170,169)` differ by 3 units of the last place and `PERMUT(100,50)` by 1; `IMCOT` and `IMSQRT` are the oracle's in the inputs probed. | M2 | The forward and the reverse product, the quotient of gamma functions and `exp(lgamma)` were tried against the three values: the quotient of gammas gives the first two and the product the third, so the route of the oracle is not identified. |
| `DSTDEV`, `DVAR`, `DSTDEVP`, `DVARP` and `DAVERAGE` with a criteria range written as an array in the call (`{"Height";">100"}`) are `Err:504` in the engine, where the oracle reads it (`-0`, `#NUM!`, `#DIV/0!`); with a range they are the oracle's. | M2 | Open: the functions of database take a reference for the criteria. |
| `DATEVALUE("1/1")` is the date of the year of the moment of the calculation; the dates before 1582-10-15 of a text are of the Julian calendar, as the oracle reads them, and `TIMEVALUE` lets the minutes and seconds go past 59 (`short_date_takes_year_of_now`, `text_forms_read`). `YEAR(-700000)` and the dates of the calendar before 1583 that a formula writes with `DATE` are the oracle's. | M2 | Closed in the probes. |
| About a seventh of the inputs of the distributions (`distributions_known.txt`) are not reproduced: the incomplete beta function (`BETA`, `T`, `F`, binomial, negative binomial, hypergeometric) and the quantiles that bisect or iterate over it and over the incomplete gamma function differ in the last places, and the rest are cases at the boundary of a parameter (a degree of freedom of 1E10, the inverse at probability 0 or 1, the inverse of the binomial and of the F) that give another value. `GAMMA`, `GAMMALN` and the series of the incomplete gamma function are the oracle's (see [numeric exceptions](../../numeric-exceptions.md)). | M2 | The form of the continued fraction of the incomplete gamma function that gives the last bit (427 of 452 now), the incomplete beta function (294 of 700 over the forms tried) and the search of the quantiles are not found; the boundary cases are written as they are found, and none is accepted as a tolerance. |
| The regressions of several variables and the statistics of `LOGEST`, `FREQUENCY` with equal limits (which of them gets the count) differ from the oracle's in the last places or in the order of ties (`matrix_known.txt`); `MINVERSE` and `MDETERM` are the oracle's to the bit. | M2 | The oracle's Householder decomposition is not reproduced: the engine's reflections with plain sums and with compensated sums are 51 to 192 units away; the inverse of the matrix `MINVERSE` solved in the oracle is found (compensated sums over the right side and the products). |
| `AGGREGATE` of `STDEV` and `VAR` with a position, and of `PERCENTILE` and `QUARTILE` with a text as the position and the option 6, differ from the oracle's (`math_misc_known.txt`). | M2 | The oracle takes another route for these calls. |
| A value that is an error written in the call (`#N/A`) is `Err:504` for `XLOOKUP` and `XMATCH` in the oracle and the engine gives the error itself, and the binary search of `XMATCH` and `XLOOKUP` over a list out of order, or with an empty text, stops elsewhere (`lookups_known.txt`). `LOOKUP` is the oracle's for those cases: it searches as `MATCH` with type 1 does, reads a range written as the searched value where it meets the cell of the formula (`#VALUE!` where it does not), gives an empty cell for a position past the end of a result vector that is a range and `#N/A` for one written in the call, and `Err:504` for an error written as the searched value (`argument_error_order` over every shape of the two arguments). | M2 | `LOOKUP` of three arguments over search vectors that hold errors or mix numbers and texts is not the oracle's (19 of 1700 shapes of `argument_error_order`). |
| The empty array written as `{}` is not read. | M2 | The parser reads no array without items. |
| `REGEX` uses the syntax of the `regex` crate: look-around and back references, which ICU reads, are `Err:502`. | M2 | They need an engine of their own. |
| `FILTERXML` reads the XPath 1.0 of the axes, predicates and functions listed above, not `id()` or `lang()`, and takes the namespaces by the prefix written. | M2 | The oracle is not probed with them. |
| `CELL("filename")` is `Err:502`, `CELL("format")`, `CELL("width")`, `CELL("color")` and `CELL("parentheses")` are the values of a default cell, `INFO("system")` and `INFO("osversion")` are what LibreOffice gives on Linux, whichever system the program runs on, and `INFO("release")` tells the version of this program (`workbook_known.txt`). | M2 | The workbook does not know the path it was read from, the formats of the cells or the widths of the columns here, and the oracle describes itself. |
| `YIELD`, `DURATION`, `MDURATION`, `VDB` with an asset whose salvage is its cost, `AMORLINC` with a salvage equal to the cost and the window of days in which `TBILLPRICE`, `TBILLYIELD` and `TBILLEQ` are errors differ from the oracle's (`bonds_known.txt`). | M2 | The oracle's iteration, order of sums and limits are not reproduced. |
| `BESSELI`, `BESSELJ`, `BESSELK` and `BESSELY` differ from the oracle in the last places for a large part of the inputs (`bessel_known.txt`), and `CONVERT` of Celsius to Fahrenheit by a few units. | M2 | The oracle sums its series and runs its recurrences in another order and rounds the temperatures through other constants. |
| `FOURIER` of a count that is not a power of two differs from the oracle in the last places (its imaginary part of the first item is of the order of `1E-16` there), and a zero that the oracle signs negative is positive (`fourier_known.txt`). | M2 | The oracle transforms by another route than the direct sum. |
| `ODDLYIELD` differs from the oracle in the last places, and `ODDFPRICE` and `ODDFYIELD` answer `#VALUE!` where the oracle does, which no valid case of the oracle calculates (`bonds_known.txt`). | M2 | The order of the operations of the oracle for the yield is not known. |

| `TEXT` with a fraction format (`# ?/?`, `# ??/??`, `# ?/8`, `?/?`, `0 ?/?`, `# ??/???`, `#\ ?/?`) is `Err:502`, where the oracle writes the fraction (`TEXT(1234.5678,"# ?/?")` is `1234 4/7`). | M2 | An error says what is not written; the choice of the fraction (the best approximation with the digits of the denominator) is not measured. Test `format_codes_not_written`. |
| `TEXT` with `[mm]:ss` and `[s]` (elapsed minutes and seconds, `1777777:38`, `106666658`), seconds with decimals (`mm:ss.00`, `hh:mm:ss.000`), `A/P` (`1:37 p`), `000-00` (`012-35`), `"a"@"b"` for a number (the oracle writes the number alone), `0.0%%`, and `[>100]0;[<=100]0.0` for the number 0 write another text than the oracle. | M2 | Measured one input for each code in `format_gap_inputs.txt`; each is closed by implementing the code. Test `format_codes_not_written`. |
| `TEXT` with `0.0 [Red]` and `0 [h]` (a bracket after the places) is `Err:502` in the oracle and the engine writes the number. | M2 | Same table and test. |
| `TEXT` with the prefix `[$-LCID]` of another language (`[$-407]dddd` is `Montag`, `[$-80A]mmmm` is `mayo`, `[$-C0A]dddd`, `[$-41F]dddd` and `[$-416]mmmm`) writes English, and with the era codes `e`, `ee`, `EE`, `g`, `gg`, `ggg`, `gge`, `[$-411]ggge`, `[$-404]e/m/d` and the day codes `NN`, `NNN` and `NNNN` writes the letters. | M2 | The locales other than the four of [localization](../model/l10n.md) have no table and the calendars of era (Japanese, Taiwanese) are not written. Same test. |
| `VDB` of a life of more than a million periods, `DB`, `CUMIPMT` and `CUMPRINC` of very long lives, and the transform of `FOURIER`, are linear or quadratic in the size and not bounded. | M2 | Their limits in the oracle are not measured. |

| `OPT_PROB_HIT`, `OPT_PROB_INMONEY`, `OPT_TOUCH` and `OPT_BARRIER` differ from the oracle in the last places (the barrier options integrate numerically, the greeks are differences), and the greeks differ from the sixth digit (`options_known.txt`). | M2 | The oracle's closed forms are not reproduced. |

| The multiplicative forecasts, the forecasts of a series with no season, the intervals (`FORECAST.ETS.PI.ADD` and `.PI.MULT`) and the statistics of types 1 to 7 differ from the oracle's (`ets_known.txt`). | M2 | The parameters are found by a search of this program, not the oracle's optimization, which is not known. |
| `HSTACK`, `VSTACK`, `MMULT` and `TEXTSPLIT` of more than ten million cells are `Err:502` (`TEXTSPLIT` is not bounded), the timeline of `FORECAST.ETS` is limited to a million points and its detection of the season is quadratic, `OPT_BARRIER` with a double barrier sums 61 images (a corridor much narrower than the volatility gives an error), `OPT_*` with a volatility below about `0.005` can overflow and be `Err:503`, `OPT_BARRIER` with a spot on a barrier is not probed, and the target of `FORECAST.ETS` before the first time is extrapolated. | M2 | The limits and the observations of the oracle are not measured. |
