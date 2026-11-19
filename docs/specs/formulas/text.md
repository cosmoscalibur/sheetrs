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
| A name that is also a cell address is saved with an underscore. | `N1` → `_N1` |
| A function that does not exist is saved in lower case, whatever its prefix. | `COL(A1)` → `col(A1)`, `_xlfn.NOSUCH(A1)` → `_xlfn.nosuch(A1)` |
| `_xlfn.` functions that exist are kept in XLSX; in ODS some become `COM.MICROSOFT.` functions and others lose the prefix. | `_xlfn.CONCAT` → `COM.MICROSOFT.CONCAT`, `_xlfn.ISFORMULA` → `ISFORMULA`, `_xlfn.FORMULATEXT` → `FORMULA` |
| `_xludf.` is kept in XLSX and dropped in ODS, and the function it names is not found. | `_xludf.UNIQUE(A1:A3)` → `_xludf.UNIQUE(A1:A3)` → `of:=UNIQUE([.A1:.A3])`, `#ADDIN?` |
| The parameters of `LET` are written with the prefix `_xlpm.`. | `_xlfn.LET(x,1,x+1)` → `_xlfn.LET(_xlpm.x,1,_xlpm.x+1)` |
| `#REF!` written alone is a name that is not found; written after a sheet it is the error. | `#REF!` → `#ref!`, `S1!#REF!` → `#REF!` |
| A formula that cannot be parsed is saved as it was written. | `1+` → `1+` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The parser and the printer do not exist: the readers keep the text of a formula as the file wrote it, and the writers write it back unchanged. | M2.1 | They are the stage that reads this table as their contract. |
