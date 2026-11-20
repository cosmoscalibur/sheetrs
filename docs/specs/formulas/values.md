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

## Functions

Rows of `call_observations.tsv` (inputs in `call_inputs.txt`, read by
`functions_calculate_as_the_oracle_does` in `sheetrs-formula`, which also reads each input in the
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
`text_functions_calculate_as_the_oracle_does` in `sheetrs-formula`).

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
`lookups_calculate_as_the_oracle_does` in `sheetrs-formula`). The workbook of the oracle has the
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
| A bare `#REF!` in a formula of XLSX is a name that is not found (`#NAME?`), in a formula of ODS it is the error `#REF!`, and a function written with `_xludf.` is `#ADDIN?` in XLSX and `#NAME?` in ODS, where `LibreOffice` finds no add-in for a name that is not a function, in upper case or not. | `#REF!+1`, `_xludf.UNIQUE(H1:H3)`; ODS: `ODS_DIFFERS` in `eval.rs` |
| An approximate lookup of a text in numbers, or of a number in texts, finds nothing. | `VLOOKUP("a",H1:K4,2,TRUE)`, `MATCH("2",A1:A3,1)` are `#N/A` |
| An approximate lookup in ascending order of a range of a sheet starts at the first cell of the kind of what it looks for, so that a header of texts above numbers is not looked at. | `MATCH(3.5,L1:L9,1)` |
| `COUNTBLANK` counts the empty cells of a range, or of a union, empty texts included. | `COUNTBLANK(H1:K5)` = 4 |
| `FORMULA` of a cell that an array formula fills, any of its cells, gives the formula in braces. | `FORMULA(C1)` = `{=A1*2}`; `the_formula_of_a_cell_of_an_array_is_written_in_braces` in `sheetrs-calc` |
| `SUM`, `AVERAGE`, `SUMIF`, `SUMIFS`, `AVERAGEIFS` and `SUMPRODUCT` add carrying the error of each addition to the next (the sum of ten `0.1` is 1), and two numbers of opposite sign that are almost equal cancel to zero. | `the_sums_carry_the_error_of_each_addition_as_the_oracle_does` in `sheetrs-calc` |
| An array formula of one cell that the file marks as dynamic (XLSX `cm`) and whose result has several items spills over the cells next to it, to the size of the result; if any of those cells other than its own holds a value or a formula (an empty text that a formula gives included) the formula is `#SPILL!`, and a cell outside the rectangle blocks nothing. | `a_dynamic_array_whose_spill_is_blocked_is_an_error_and_one_that_is_not_marked_is_not` in `sheetrs-calc` |
| A text that a cell holds as a constant, with line feeds or carriage returns, loses them when a formula reads the cell by itself (`=A1`, `LEN(A1)`, `A1&"x"`), when `TEXTJOIN` and `CONCAT` join it, alone or inside a range, and when the cell is the criterion or the value looked for; it keeps them when a range is read by `COUNTIF` or `MATCH`, or in a calculation of arrays (`SUMPRODUCT(LEN(A1:A2))`); a text that a formula gives keeps them, a tab stays, and the text of a cell with formatting behaves as one without it. | `a_text_with_line_breaks_read_as_a_cell_loses_them_and_read_in_a_range_keeps_them` in `sheetrs-calc` |
| `CHAR` gives the character of a code, cut towards zero, from 0 (the null character) to 127; from 128 to 255 it is the replacement character, because the oracle reads the byte as UTF-8; a code under 0 or over 255 is `Err:502`, and a text that is not a number is `#VALUE!`. | `CHAR(65.9)` = `A`, `CHAR("65")` = `A`, `CHAR(TRUE)` = U+0001, `CHAR(233)` = U+FFFD, `CHAR(256)` = `Err:502` |
| `UNIQUE` gives the rows of a rectangle without the repeated ones, or its columns when the second argument is not 0, or only the rows that appear once when the third is not 0, in the order they first appear; none left is `#N/A`. Two items are one when their texts are the same without regard to case, which makes one of a number, the boolean that is that number and the text that writes it, and an error is an item; a single value written in the call is `Err:504`, and a single cell takes the first item. | `TEXTJOIN(",",0,UNIQUE({"a";"b";"a";"A"}))` = `a,b`, `ROWS(UNIQUE({1;"1";TRUE}))` = 1, `ROWS(UNIQUE({1;"01"}))` = 2, `UNIQUE({1;1},0,1)` = `#N/A`, `UNIQUE(1)` = `Err:504` |
| `SMALL` takes the numbers and booleans of a range (the boolean of `F1:F3` is 1), a number alone, and gives `#VALUE!` for a rank under 1 or over their count; a text rank is `Err:504`. | `SMALL(A1:A3,2)` = 2, `SMALL(A1:A3,0)` = `#VALUE!`, `SMALL(A1:A3,"2")` = `Err:504` |

## Criteria, arrays and conditions

Rows of `criteria_observations.tsv` (inputs in `criteria_inputs.txt`, read by
`conditional_functions_calculate_as_the_oracle_does` in `sheetrs-formula`).

| Behaviour | Example |
| --- | --- |
| Inside `SUMPRODUCT` the operators and the functions that take values (those marked `maps` in `functions.rs`) work item by item on a range or an array, and a rectangle of one row meets one of one column in a rectangle of both; a range of several sheets is `Err:504`. | `SUMPRODUCT(A1:A3*2)` = 12, `SUMPRODUCT({1,2,3}*A1:A3)` = 36, `SUMPRODUCT(--ISNUMBER(F1:F3))` = 1, `SUMPRODUCT(MOD(A1:A3,B1:B3))` |
| In an array (inside `SUMPRODUCT` or in an array formula) `CONCATENATE` joins the items of its arguments one by one instead of the cells of a range, and an empty cell of an array result of several items is 0. | `OR(CONCATENATE(A1:A3)<>"")` in an array formula, `SUMPRODUCT(--(CONCATENATE(A1:A3)<>""))`, `A1:A3` in an array formula over an empty cell (`an_empty_cell_of_an_array_result_is_zero` and `concatenate_maps_in_an_array_and_cuts_a_range_outside_it` in `sheetrs-calc`) |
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
`dates_and_references_calculate_as_the_oracle_does` in `sheetrs-formula`).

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
`numbers_are_written_with_a_format_as_the_oracle_does` in `sheetrs-formula`): `TEXT` with its formats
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
catalog is written once, as a node. `operators_calculate_as_the_oracle_does` checks the value of
every input of the table that is read, and `examples/eval_speed.rs` times one formula (indicative
only). The expression of a name is compiled each time the name is read.

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The position of a value that an approximate lookup finds in a list that is not in order, or that mixes texts and numbers, differs in a few cases (`MATCH(3,{1,2,3,2,5},1)` is 3, `MATCH("a",{1,"a",2},1)` is 2, `MATCH(2,A1:A5,-1)` is `#N/A`, `HLOOKUP("w",H1:K4,2,TRUE)` finds the second column). | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
| A formula that gives a reference to an empty cell (also through `IF` and parentheses, or as the empty item of an array of several items) is `Value::EmptyResult`: the workbook holds a 0 and the formulas that read it find it empty in comparisons and type tests (`A2<>""` is `FALSE`, `ISNUMBER(A2)` is `FALSE`, `COUNTIF(A2,"<>0")` does not count it, and `COUNTIF(A2,"=0")` and `COUNTIF(A2,"<1")` do) and 0 in the rest (`A2&"x"` = `0x`, `LEN(A2)` = 1). | `a_formula_that_gives_an_empty_cell_is_empty_for_the_formulas_that_read_it` in `sheetrs-calc` |
| An approximate lookup in descending order, or in an array, does not skip a header of the other kind: the oracle is not probed there. | M2.6 | The skip is measured on the ascending lookups of a sheet, which the private books use. |
| A text with line breaks that a lookup (`VLOOKUP`, `INDEX`) gives back from a range is not probed, and neither are `EXACT` and a comparison of such a text, which wait for the catalog. | M2.7 | The probes of the oracle read the texts through `LEN`, where the length is the same whatever the lookup returns. |
| A dynamic array whose spill is free gives its first item in its own cell and writes nothing in the cells next to it, where the oracle writes the whole result; no private book shows it. | M2.7 | The cells that the spill would fill have no formula of their own, and the calculation writes only the cells of the arrays that the file declares. |
| In a sum whose partial result almost cancels a number, the cancellation is applied before the error that was carried (`SUM(1E16,1,-1E16)` is 0, where a sum that only carries the error gives 1); the oracle is not probed there, nor with the order of the numbers. | M2.7 | No private book is known to show it. |
| The sum that carries the error of each addition is not the algorithm of the oracle: on some ranges of constants it differs from the result of the oracle by units of the last place, and no sequential, lane or pairwise variant with or without carrying reproduces all of them. | M4 | It was deferred to the numeric work of M4 by decision of the project, after probes of M2.6 did not find the algorithm. Until then `compare` counts a number within a relative `1E-15` of the oracle as equal and tallies it apart (`equal within the tolerance`), so that a regression of any function shows in that count; a private book shows it in forced calculation. |
| A dynamic array whose spill would pass the last row or column of the sheet, or whose result is filled by another dynamic array, is not blocked, and a change of the cells next to a dynamic array is only seen when every formula is calculated. | M2.7 | No private book is known to show it; the oracle is not probed there. |
| A lookup copies the cells of the range to compare them, `ROW` and `COLUMN` of a whole column build the vector of all its positions, a text pattern is turned to lower case for each cell compared, and `FORMULA` prints the formula again each time. | M7 | Each is a cost of the evaluator that the vectorized core removes: the cells of a range are copied, and the names and the formulas are read again at each calculation. |
| A text lookup takes `*`, `?` and `~` as wildcards in every workbook; the oracle makes it a property of the document, which is not observed for ODS. | M4 | It is a setting of the application (see [localization](../model/l10n.md)). |
| `UNIQUE` of a single error written in the call (`UNIQUE(#N/A)`) is that error; the oracle gives `Err:504`, and gives the error of an expression that fails (`UNIQUE(F1:F4&"x")` is `#VALUE!`). | M2.7 | The evaluator does not tell an error written in the call from one that a calculation gave. |
| `UNIQUE` of what an `IF` or a `CHOOSE` gives for a range in a calculation of arrays is not calculated: those functions give no array there. | M2.7 | `CHOOSE` is not in the catalog and `IF` does not map over arrays. |
| `UNIQUE` tells apart an empty cell from an empty text, as the items of an array tell them apart; the oracle is not probed for an empty cell beside an empty text. | M2.7 | No private book is known to show it. |
| `CHAR` of 128 to 255 gives the replacement character, as the oracle does on Linux with a UTF-8 locale; the result with another locale or code page is not observed. | M4 | The code page belongs to the localization (see [localization](../model/l10n.md)). |
| `UNIQUE` takes two numbers as one item when they are written alike with 15 significant digits (the boolean `FALSE`, a formula that gives an empty cell and the number 0 are one), which is what the probes of the oracle show; pairs at the border of that rounding, or within `2^-48` of each other, are not probed. | M2.7 | No private book is known to show it. |
| `UNIQUE` reads the cells of the whole span of its range and keeps a key of text for each one. | M7 | It is a cost of the evaluator that the vectorized core removes: the cells of a range are copied. |
| A format writes the dates (`yyyy`, `mm`, `dd`, `hh`) and the conditions and colors in brackets as literal text, letters that are not quoted are written as the oracle does (`TEXT(0,"0.00;-0.00;zero")` gives `z6605660o`), a literal between the places of the whole part is written before them, a lowercase `e+` is written as `E+`, a format of more than four sections is read with the first three, only the symbol of `[$$-en-US]` is kept, and the symbols are those of `en_US`. | M4 | The dates and the localization of the formats belong to the localization (see [localization](../model/l10n.md)); no private book writes them. The oracle is not probed for more than four sections or for the locale of a bracket. |
| `SUM(G1,#N/A)` is `#N/A` and `SUM(#N/A,G1)` too: with several errors among the arguments the one that is given depends on whether it is written in the call, in a cell or in a range (`SUM(#VALUE!,G1:G3)` is `#DIV/0!`, `SUM(G1:G3,#VALUE!)` is `#VALUE!`); the interpreter gives the first for `SUM`, `AVERAGE`, `MIN` and `MAX` and the last for `AND` and `OR`, which is what two errors written in the call give. | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
| A sum whose partial result is a fraction near `1E15` loses it, and one whose result is a whole number keeps it (`SUM(1E15,0.5,-1E15)` = 0, `SUM(1E15,1,-1E15)` = 1); the interpreter cancels both. | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
| A function that does not exist, with arguments that are constants, inside another call is a missing operator (`IFERROR(NOSUCH(1),3)` = `Err:509`); the interpreter gives `#NAME?` inside it. | M2.6 | It depends on where the parser of the oracle stops, like the other codes of `Err:5xx`. |
| `TEXTJOIN` that keeps empty cells expands a whole column to every row of the sheet, and `CONCAT` and `TEXTJOIN` copy the cells of a range before joining them. | M7 | Each is a cost of the evaluator that the vectorized core removes: the cells of a range are copied, and the names and the formulas are read again at each calculation. |
| The text a function joins has no limit of length, where the oracle may have one that is not observed. | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
| `SUM`, `AVERAGE`, `MIN` and `MAX` give the first error among the cells of a range in the order of the columns; the oracle's order is not observed. | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
| `MOD` and `ROUND` give a number when the dividend or the quotient is 2^53 or more, and the limit where `MOD` gives 0 is measured at `2^53` and `1E20` only. | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
| The names are looked up, parsed and compiled at each calculation. | M7 | Each is a cost of the evaluator that the vectorized core removes: the cells of a range are copied, and the names and the formulas are read again at each calculation. |
| The functions of the private books that `lookup` in `functions.rs` does not list are `#NAME?`: the rest of the catalog. | M2.7 | The catalog is written in batches. |
| A difference between one and two times `2^-48` of the operand is zero for operands near a power of ten (`1+4E-15-1`, `1+4E-15=1`) and is kept for others (`2+...`, `1.5+...`); the interpreter keeps it for all. | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
| A text read as a number (by an operator or by `VALUE`) does not take dates, times, currency, thousands separators or accounting negatives (`"1/2"`, `"1:30"`, `"$1"`, `"1,000"`, `"(1)"`), and the order of texts with accents is not the one of the collation of the locale. | M4 | They depend on the locale and the date system; see [localization](../model/l10n.md). |
| The expression of a defined name is read in the grammar of the workbook and evaluated where the formula is; its relative references are not moved from the base cell. | M2.6 | No private book is known to use a relative reference in a name; the rounds of the closure measure it if one does. |
| The spaces around a text that is a number are every space of Unicode (a tab, a no-break space), the intersection, union and range of an error operand give `#VALUE!` and a name whose expression cannot be read gives `#NAME?`; the oracle is not observed on them. | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
| A formula that cannot be parsed has the error of the oracle (`Err:520`, `Err:510`, `Err:508`, `Err:509`) and is not evaluated. | M2.6 | The codes depend on where the parser stops, which the closure of the private books measures. |
| The texts of `TEXT` and `DOLLAR` and the comparison of texts follow the locale of the oracle (`C.UTF-8`). | M4 | See [localization](../model/l10n.md). |
| The rounding that makes `0.1+0.2-0.3` zero is observed in a few cases only. | M2.6 | No private book is known to show it; the rounds of the closure measure it if one does, and fit it with the oracle then. |
