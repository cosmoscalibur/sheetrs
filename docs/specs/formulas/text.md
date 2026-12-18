# Formula text

How the oracle reads a formula in XLSX and writes it back in XLSX and in ODS. Every line below is a
row of `formula_observations.tsv`, which `formula_data_is_what_the_oracle_reads`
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
| A range whose second end repeats the sheet of the first is a range of that sheet in XLSX, written as a cell when both ends are one; ODS keeps the sheet on both ends. | `Sheet1!A1:Sheet1!B2` → `Sheet1!A1:B2` → `of:=[$Sheet1.A1:$Sheet1.B2]`, `Sheet1!A1:Sheet1!A1` → `Sheet1!A1` → `of:=[$Sheet1.A1:$Sheet1.A1]` |
| A chain of ranges is written as the range that holds its cells. | `SUM(A1:B1:C1)` → `SUM(A1:C1)` |
| A user-defined function is written with its name in upper case and its prefix in lower case. | `_xludf.unique(A1)` → `_xludf.UNIQUE(A1)` |
| A name that is also a cell address is saved with an underscore. | `N1` → `_N1` |
| A function that does not exist is saved in lower case, whatever its prefix. | `COL(A1)` → `col(A1)`, `_xlfn.NOSUCH(A1)` → `_xlfn.nosuch(A1)` |
| `_xlfn.` functions that exist are kept in XLSX; in ODS some become `COM.MICROSOFT.` functions and others lose the prefix. | `_xlfn.CONCAT` → `COM.MICROSOFT.CONCAT`, `_xlfn.ISFORMULA` → `ISFORMULA`, `_xlfn.FORMULATEXT` → `FORMULA` |
| `_xludf.` is kept in XLSX and dropped in ODS, and the function it names is not found. | `_xludf.UNIQUE(A1:A3)` → `_xludf.UNIQUE(A1:A3)` → `of:=UNIQUE([.A1:.A3])`, `#ADDIN?` |
| The parameters of `LET` are written with the prefix `_xlpm.`. | `_xlfn.LET(x,1,x+1)` → `_xlfn.LET(_xlpm.x,1,_xlpm.x+1)` |
| `#REF!` written alone is a name that is not found; written after a sheet it is the error. | `#REF!` → `#ref!`, `S1!#REF!` → `#REF!`  |
| A call that leaves out arguments at its end is saved with arguments added at its end: in XLSX `ROUND`, `ROUNDUP` and `ROUNDDOWN` get `0` as their second argument and `IF` gets `TRUE()`, and `SUM` and `PRODUCT` without arguments are saved with `0`, `MIN` and `MAX` with `#VALUE!`, `AVERAGE` with `#DIV/0!` and `COUNT` with `""`; in both formats `WEEKNUM` gets `1` as its second argument and `LOGINV` and `LOGNORMDIST` get `0` and `1`. An argument left empty is kept as it is, and every other function of the catalog called without arguments is saved as it was written. | `ROUND(1.5)` → `ROUND(1.5,0)` → `of:=ROUND(1.5)`, `MIN()` → `MIN(#VALUE!)`, `SUM( )` → `SUM( 0)`, `ROUND()` → `ROUND(,0)`, `LOGINV(0.5)` → `LOGINV(0.5,0,1)` → `of:=LOGINV(0.5;0;1)`, `SUM(,)` → `SUM(,)` |
| A formula that cannot be parsed is saved as it was written. | `1+` → `1+` |

The names of the functions in XLSX and ODS are those of `crates/sheetrs-formula/data/functions.tsv`, which
`oracle/catalog.py` writes for the functions the oracle lists. `MULTIPLE.OPERATIONS`, which the list leaves out,
is `TABLE` in XLSX and `MULTIPLE.OPERATIONS` in ODS, and written as `MULTIPLE.OPERATIONS` in XLSX it is a function
that is not found (`multiple.operations`). The case of a function name does not matter in either format
(`log10(100)` → `LOG10(100)`, `Stdev.S` after `_xlfn.` → `_xlfn.STDEV.S`; a name without its prefix, such as
`stdev.s`, `concat` and `rank.eq`, is not found whatever its case, and `_xlfn.LOG10` is not found either);
a name that is a function and a cell too (`LOG10`, `ATAN2`) is the function before a parenthesis and a cell or a name
that is not found (`LOG10` → `LOG10`, `ATAN2` → `atan2`) otherwise. ODS reads the names of the functions whatever their
case, with `COM.MICROSOFT.` too (`observe_ods_function_case.py`; `ods_function_names_are_read_whatever_their_case` in
`sheetrs-formula`), and `TABLE` is not a function of ODS.

## Defined names

The expression of a name is written like a formula. In ODS a name that is a reference and nothing
else is saved as a range, with its address without brackets and its sheet quoted only when it
has to be; any other is saved as an expression with the text of a formula; the base cell of
either is `A1` of the first sheet. The table is `name_observations.tsv`, and the contract is
`defined_names_are_translated_to_xlsx_as_the_oracle_saved_them`, `defined_names_are_saved_as_xlsx_as_the_oracle_saved_them`, `defined_names_are_translated_to_ods_as_the_oracle_saved_them`, `defined_names_saved_in_ods_are_translated_back_to_what_xlsx_saved` in `sheetrs-formula`.

The parts of an expression of a name may be separated by the separator of arguments outside any
parentheses (`S1!A1,S1!B1` is saved `'S1'!A1,'S1'!B1`, in ODS `[$'S1'.A1];[$'S1'.B1]`); a union in parentheses
is `~` in ODS. The text is `defined_names_are_translated_to_xlsx_as_the_oracle_saved_them`, `defined_names_are_saved_as_xlsx_as_the_oracle_saved_them`, `defined_names_are_translated_to_ods_as_the_oracle_saved_them`, `defined_names_saved_in_ods_are_translated_back_to_what_xlsx_saved` in `sheetrs-formula`. The
sheet of a reference written without one is added when the oracle saves the name (`(A1,B1)` is saved
`('S1'!A1,'S1'!B1)`, `A1+1` is saved `DB!A1+1` and `A1` alone `DB!A1`, with `DB` the sheet of the cell that the
oracle takes as the base): that is the open defect of the relative references of a name.

## References in the style `R1C1`

The same reference is read and written as `A1` text or as `R1C1` text relative to a base cell: `R[1]C[-1]`
is the cell one row below and one column before the base, `R1C1` is absolute, and `RC` is the base
itself; the arguments of a call are separated by `;`, as the oracle writes them. Whole rows and columns are `R2:R4` and `C1:C3`. The table is `r1c1_observations.tsv`
(`a1_and_r1c1_references_convert_into_each_other` in `sheetrs-formula`).

A reference in R1C1 whose shift or number leaves the sheet is one name that is not found, saved in lower
case and calculated as `#NAME?` (`R[-10]C` from `D5` is `r[-10]c`, `RC[-4]` is `rc[-4]`, `R0C1` is `r0c1`);
the engine reads it that way when every axis is a shift or a number and no axis inside the sheet follows
one outside (`sheet_references_convert_between_a1_and_r1c1`, measured with `crates/sheetrs-testkit/oracle/r1c1.py`).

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
it, in XLSX and in ODS, and read what the oracle saved in ODS: `formulas_written`
and `ods_formulas_are_read_and_written_in_both_grammars` in `sheetrs-formula`. Through the
readers and the writers, the formulas of a workbook go from one format to the other as the oracle
saves them (`sheetrs-xlsx/tests/convert.rs`).

The parser reads with the sheets of the workbook (`Context::sheets`): a run of sheets with an end that is
not one of them, a defined name among them, is a name that is not found up to the cell after the `!`,
written in lower case and calculated as `#NAME?`, and a `:` and a cell after it make a range from that name
(`rng:S1!A1` → `rng:s1!a1`, `nosuch:S1!A1` → `nosuch:s1!a1`, `S1:nosuch!A1` → `s1:nosuch!a1`,
`rng:Sheet1!A1:B2` → `rng:sheet1!a1:B2` → `of:=rng:sheet1!a1:[.B2]`): `formulas_written` and
`a_run_of_sheets_with_an_unknown_end_calculates_as_the_oracle_does` in `sheetrs-formula`.

A run of sheets with an end that is not a sheet, quoted or not, is one name that is not found up to the
cell after the `!` (`'nosuch':S1!A1` → `'nosuch':s1!a1`, `S1:'no such'!A1` → `s1:'no such'!a1`). A column, a
row or `#REF!` after the `!` after an end that is not a sheet makes no run: the first end is a name that is not
found and what follows the colon is the reference of the last sheet (`nosuch:S1!A:A` → `nosuch:'S1'!A:A`,
`'nosuch':S1!#REF!` → `'nosuch':#REF!`), calculated as `#NAME?`, and a last end that is not a sheet takes the
rest as one name (`S1:nosuch!#REF!` → `S1:nosuch!#ref!`): `formulas_written` and
`a_run_of_sheets_with_an_unknown_end_calculates_as_the_oracle_does` in `sheetrs-formula`.

A formula whose text cannot be read is written in the other format token by token, as the oracle writes what
it made of the text when it saved it (`unreadable_text` in `sheetrs-formula`): the cells and ranges in the
grammar of the target (`A20+` → `[.A20]+`, `[.A20]:` → `A20:`), the separators (`,` is `;` in ODS, `;` is `|`, and
`;` of ODS is `,`), the space between two operands as the intersection that ODS writes `!`, the names, the
functions that the oracle does not know and the tables in lower case (`NOSUCHFUNC(A20` → `nosuchfunc([.A20])`,
`A20:B` → `a20:b`, `Table1[Col]` → `table1[col]`), a sheet that the workbook has not as a name in lower case in
ODS and `#REF!` in XLSX, the parentheses left open closed, and, in XLSX, the arguments that a function needs
and the text lacks written as `0` (`SUM(` → `SUM(0)`, `ROUND(A20+` → `ROUND(A20+,0)`): `unreadable_formulas_are_written_as_the_oracle_writes_them`
in `sheetrs-formula`, over the 82 texts of `unreadable_observations.tsv` in both directions.

## Open defects

| Defect | Stage | Evidence and depends on |
| --- | --- | --- |
| `#REF!` written alone is saved as `#REF!` by `LibreOffice` in 26 cells of a workbook that it had saved itself, and as `#ref!` in the observations; the difference between the two is not found. | formula engine | It only shows in private books, and the closure of those is where its cause is measured. |
| The separators and the `R`/`C` letters of the `R1C1` style depend on the language and the configuration of the application, and are those of `en_US` only. | formula engine | Localization is the stage that holds them (see [l10n](../model/l10n.md)).  |
| External-link caches (`[1]Sheet!A1`) and structured references (`Table[Column]`) are not resolved: a formula that holds one gives the error that the oracle gives when the package lacks the part (`#NAME?` for `[1]Sheet!A1`, `Err:509` for `Table[Column]`, `Err:508` inside `SUM`, `Err:507` for `Table1[[#This Row],[Col]]`). | formula engine (0.5.0) | Measured with `observe_external.py` and `observe_tables.py` (`external_observations.tsv`, `tables_observations.tsv`). With the part, the oracle reads the cache of the link (`[1]Data!A1` is the cached 5, a cached boolean is 1, a cell that the cache lacks is 0, a sheet that the cache lacks is `Err:540`, a number of link that does not exist is `#NAME?`) and the table as the database range of its name (`Table1[Col]` is its data cells, `[[#This Row],[Col2]]` the cell of the row of the formula, `[#Headers]`, `[#All]`, `[#Data]`, `[[Col]:[Col2]]`, `ROWS(Table1)` is 4 with the header row, `[#Totals]` is `#REF!` without a totals row, and `[@Col2]` is `#NAME?`). The model keeps of a link only its target and has no table, the parser reads neither form, and both need the part read from the package (`xl/externalLinks`, `xl/tables`). |
| A text that is not a formula is saved by the oracle in ODS as a value, not as `of:=` text (`SUM(1;2)`, `A1:`), and a parenthesis left open (`(1`) is closed by the oracle in both grammars; the engine writes the text of a formula that cannot be read as it was written and does not repair it. | formula engine (0.5.0) | Measured with `observe_formulas` (`formula_open_defects_text_that_is_not_a_formula.tsv`); a repair of incomplete formulas would change what a failed read keeps. |
| `print_at` writes a base cell only in the XLSX grammar; the OpenFormula grammar ignores it when printing and applies it when reading. | formula engine | R1C1 is a setting of the application, not of the document.  |
| ODS writes the second sheet of a run of sheets followed by a range without the `$` that the first one has (`S1:'Hoja 2'!A1:B2` → `of:=[$'S1'.A1:'Hoja 2'.B2]`, `SUM(S1:'Hoja 2'!A1:A1)` the same); the engine writes the `$` on both ends. | formula engine (0.5.0) | Measured with `observe_formulas`; a run followed by one cell and a range of two references (`S1!A1:'Hoja 2'!B2`) keep the `$` on both. `Sheets` does not tell the two spellings apart, and the formulas of `sheetrs-ops` build it too (`formula_open_defects_sheet_run_followed_by_a_range_in_ods.tsv`). |
| A name whose expression is a list or a union is calculated as `Err:509` by the engine in every call; the oracle answers `Err:509` for the bare list, `#VALUE!` for the bare union and, inside a call, `Err:522` for `SUM`, `MAX`, `Err:504` for `+`, `ROWS`, `N`, 0 for `COUNT`, 2 for `AREAS` and a result for `INDEX` with an area number. | formula engine (0.5.0) | Measured with `observe_formulas` over the names `un` (`(S1!A1,S1!B1)`) and `unl` (`S1!A1,S1!B1`) in a workbook whose formulas sit in column D; the code of `SUM` over a union that a name holds is not one a reference to the same cells gives, and its cause is not isolated. |
| A run of sheets that are all sheets, followed by a column or a row (`S1:'Hoja 2'!A:A`, `Sheet1:Hoja1!1:1`, `SUM(Sheet1:Hoja1!A:A)`), is read by the oracle from XLSX as the range from the first end (a cell such as `S1`, or a name that is not found: `sheet1`) to the reference of the last sheet, and calculated as `#NAME?` or from the cell, and a run followed by `#REF!` (`Sheet1:Hoja1!#REF!`) as the name `sheet1` up to the error (`sheet1:[#REF!]` in ODS); the engine reads a run followed by a column or a row as a reference to the rows or columns of those sheets, and the one followed by `#REF!` as the error. The ODS text of the oracle for that range (`[.S1]:[$'Hoja 2'.A:.A]`) is not read by the engine, which keeps it as it is in XLSX. | formula engine (0.5.0) | Measured with `observe_formulas` (`formula_open_defects_sheet_run_followed_by_a_column_or_row.tsv`). The office writes that text for the whole columns of a range of sheets that it holds (`deletion_into_a_sheet_of_a_range_rewrites_as_the_office_does` reads `SUM(S1:S3!A:A)` as the 3D reference it was written for, 5530), so reading it as the office does from XLSX would break the formulas that the engine keeps after a structural edit: the two readings need the origin of the text in `Context`. |
| A number of more than 15 digits is written in ODS with 15 (`9007199254740993&""` as `9.00719925474099E+015&""`, `ROUND(502458821290627.3,2)` as `ROUND(502458821290627;2)`, `LN(2.718281828459045)` as `LN(2.71828182845905)`), so the formula is not read again as the same. | formula engine | The text of ODS keeps 15 significant digits; `eval_ods_open_defects_number_of_more_than_15_digits.tsv`, `calls_ods_open_defects_number_of_more_than_15_digits.tsv` and `date_ods_open_defects_number_of_more_than_15_digits.tsv`. |
| A name that is a cell address (`N1+1`) is written in ODS with the underscore (`_N1+1`) and is not read again as the same. | formula engine | `eval_ods_open_defects_name_that_is_a_cell_address.tsv` and `lookup_open_defects_name_that_is_a_cell_address.tsv`. |
| An intersection with a number or an error written as an operand (`SUM(A1:B2 #N/A)`, `SUM(A1:B2 1)`, `#N/A A1`) is written in ODS with a space where its own intersection has `!`, so it is not read again as the same. | formula engine | `error_forms_ods_open_defects_intersection_with_an_operand_kept_as_text.tsv` lists the inputs. |
| The empty item of `{}` (`LOOKUP(2,{})`) is written in ODS as `{#N/A}`, which is an error item when it is read. | formula engine | `lookups_ods_open_defects_empty_array_item_as_error.tsv` and `math_misc_ods_open_defects_empty_array_item_as_error.tsv`. |
| A `#REF!` written alone in an intersection (`#REF! A1`, `SUM(A1:B2 #REF!)`) is written in ODS as `#ref!`. | formula engine | `eval_ods_open_defects_bare_ref_error.tsv`. |
