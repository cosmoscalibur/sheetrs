# Formula text

How the oracle reads a formula in XLSX and writes it back in XLSX and in ODS. Every line below is a
row of `formula_observations.tsv`, which `the_table_of_formula_observations_is_current_over_the_oracle`
in `sheetrs-testkit` checks against the oracle.

## Observations

| Behaviour | Example (input, XLSX, ODS) |
| --- | --- |
| Spaces and the layout of the arguments are written as they were read. | `SUM( A1 , A2 )` → `SUM( A1 , A2 )` → `of:=SUM( [.A1] ; [.A2] )` |
| Names of functions and references are upper-cased. | `sum(a1:a3)` → `SUM(A1:A3)` |
| A sheet name is always quoted in XLSX; in ODS it is `$` and the quoted name, and a range puts a dot before each cell. | `S1!A1:B2` → `'S1'!A1:B2` → `of:=[$'S1'.A1:.B2]` |
| A range of sheets is one quoted name in XLSX. | `S1:'Hoja 2'!A1` → `'S1:Hoja 2'!A1` |
| Numbers are written in their shortest form; an exponent has three digits. | `1E3` → `1000`, `.5` → `0.5`, `1E16` → `1E+016` |
| `TRUE` and `FALSE` become calls. | `TRUE` → `TRUE()` |
| A leading `=` is dropped; an open parenthesis is closed. | `=1` → `1`, `(1` → `(1)` |
| In ODS every reference is in brackets, arguments are separated by `;`, the rows of an inline array by `\|`, intersection is `!` and union is `~`. | `{1,2;3,4}` → `of:={1;2\|3;4}`, `A1:A2 A2:A3` → `of:=[.A1:.A2]![.A2:.A3]` |
| A sheet name is quoted only when it is not made of letters, digits and underscores, or starts with a digit, or is the address of a cell, a position of the other style of references (`R1C1`, `R1`, `C1`), or `TRUE` or `FALSE`; a run of sheets is quoted as one name when either of its ends needs it. | `Sheet1!A1` → `Sheet1!A1`, `S1!A1` → `'S1'!A1`, `a.b!A1` → `'a.b'!A1`, `Sheet1:'my sheet'!A1` → `'Sheet1:my sheet'!A1` |
| XLSX writes a range of one cell as that cell when both ends are written alike; ODS keeps the range. | `SUM(A1:A1)` → `SUM(A1)` → `of:=SUM([.A1:.A1])`, `SUM($A1:A$1)` is kept |
| A chain of ranges is written as the range that holds its cells. | `SUM(A1:B1:C1)` → `SUM(A1:C1)` |
| A user-defined function is written with its name in upper case and its prefix in lower case. | `_xludf.unique(A1)` → `_xludf.UNIQUE(A1)` |
| A name that is also a cell address is saved with an underscore. | `N1` → `_N1` |
| A function that does not exist is saved in lower case, whatever its prefix. | `COL(A1)` → `col(A1)`, `_xlfn.NOSUCH(A1)` → `_xlfn.nosuch(A1)` |
| `_xlfn.` functions that exist are kept in XLSX; in ODS some become `COM.MICROSOFT.` functions and others lose the prefix. | `_xlfn.CONCAT` → `COM.MICROSOFT.CONCAT`, `_xlfn.ISFORMULA` → `ISFORMULA`, `_xlfn.FORMULATEXT` → `FORMULA` |
| `_xludf.` is kept in XLSX and dropped in ODS, and the function it names is not found. | `_xludf.UNIQUE(A1:A3)` → `_xludf.UNIQUE(A1:A3)` → `of:=UNIQUE([.A1:.A3])`, `#ADDIN?` |
| The parameters of `LET` are written with the prefix `_xlpm.`. | `_xlfn.LET(x,1,x+1)` → `_xlfn.LET(_xlpm.x,1,_xlpm.x+1)` |
| `#REF!` written alone is a name that is not found; written after a sheet it is the error. | `#REF!` → `#ref!`, `S1!#REF!` → `#REF!` |
| A formula that cannot be parsed is saved as it was written. | `1+` → `1+` |

## Defined names

The expression of a name is written like a formula. In ODS a name that is a reference and nothing
else is saved as a range, with its address without brackets and its sheet quoted only when it
has to be; any other is saved as an expression with the text of a formula; the base cell of
either is `A1` of the first sheet. The table is `name_observations.tsv`, and the contract is
`names_are_written_as_the_oracle_saved_them` in `sheetrs-formula`.

## References in the style `R1C1`

The same reference is read and written as `A1` text or as `R1C1` text relative to a base cell: `R[1]C[-1]`
is the cell one row below and one column before the base, `R1C1` is absolute, and `RC` is the base
itself; the arguments of a call are separated by `;`, as the oracle writes them. Whole rows and columns are `R2:R4` and `C1:C3`. The table is `r1c1_observations.tsv`
(`references_go_from_a1_to_r1c1_and_back_as_the_oracle_does` in `sheetrs-formula`).

A reference is resolved against a workbook by `resolve`: the sheets it names (or the sheet of the
formula) become positions, and its ends are ordered whichever way they were written; whole rows and
columns cover the full extent of the sheet. `find_name` looks a name up in the sheet of the formula
before the workbook, without regard to case.

## Private workbooks

Rounds of the private books (the two `dump` and a sample of the others) compare the text this
crate writes with the text `LibreOffice` saves for every formula cell: the cells that hold a
formula in both are identical, except what is listed in the defects below. The cells that only
sheetrs counts are the members of array formulas, which `LibreOffice` writes in the first cell.

## Contract

The parser and the printer of `sheetrs-formula` write every row of the table as the oracle saved
it, in XLSX and in ODS, and read what the oracle saved in ODS: `formulas_are_written_as_the_oracle_saved_them`
and `formulas_saved_in_ods_are_read_and_written_in_both_grammars` in `sheetrs-formula`. Through the
readers and the writers, the formulas of a workbook go from one format to the other as the oracle
saves them (`sheetrs-xlsx/tests/convert.rs`).

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| `MIN()` is saved in XLSX with an argument that is an error, which depends on the arity of the function. | M2.4 | The arity of the functions is written with them. |
| A formula that cannot be read is written as it was written in the other format, where the oracle writes what it made of it (`SUM(1;2)` → `SUM(1\|2)`, `A1:` → `[.A1]:`). | M2.4 | It depends on how each function reads the text of an argument it cannot place. |
| The names of the functions in XLSX and ODS come from the oracle for the 531 functions it lists; the case of a function that exists under two names, and the spelling of a name that is a function and also a cell, are not observed. | M2.7 | They are measured with the catalog of the 26.8 family. |
| `#REF!` written alone is saved as `#REF!` by `LibreOffice` in 26 cells of a workbook that it had saved itself, and as `#ref!` in the observations; the difference between the two is not found. | M2.6 | It only shows in private books, and the closure of those is where its cause is measured. |
| A one-cell range across sheets, and a name followed by `:` and a reference (`INPUTS:Sheet!A1:B2`, which the oracle writes without the name), are not written as the oracle writes them. | M2.6 | Both are rare in the private books; they are measured with the rounds of the closure. |
| The separators and the `R`/`C` letters of the `R1C1` style depend on the language and the configuration of the application, and are those of `en_US` only. | M4 | Localization is the stage that holds them (see [l10n](../model/l10n.md)). |
| External-link caches (`[1]Sheet!A1`) and structured references (`Table[Column]`) are not read. | M2.6 | None of the private books of the M1 rounds has an external link or a table part; they only matter when a formula is calculated. |
| A reference in R1C1 whose shift leaves the sheet (`R[-10]C` from `D5`) is not read; the oracle is not observed on it, and the observations go from A1 to R1C1 only. | M2.6 | It needs observations of R1C1 text read by the oracle, which the private books do not call for. |
| `print_at` writes a base cell only in the XLSX grammar; the OpenFormula grammar ignores it when printing and applies it when reading. | M4 | R1C1 belongs to the configuration of the application that M4 holds. |
| An expression of a name with a comma at its top level (a union) is not parsed. | M2.6 | It is not found in the private books of the M1 rounds. |
