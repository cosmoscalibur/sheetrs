# CSV writing

How `LibreOffice` 26.8 exports a sheet with the text filter, with the options of its dialog left
as they come: a comma, `"` as text delimiter, UTF-8, cells as shown.

## Observations

| Behaviour | Test |
| --- | --- |
| A line per row, from the first row to the last one that has a cell, ended by `\n`; every line has a field for each column up to the last one that has a cell. | `exported_text` in `sheetrs-csv` |
| Text is quoted only when it holds the separator, the delimiter or a line break, and a delimiter inside it is doubled. | same |
| Numbers show as General format shows them: 15 significant digits, from `1E-4` to `1E+15` in full, in full from `1E-9` when the decimals do not pass 16, and as `1.5E+016` or `1E-10` otherwise. The first digit of a number below `1E+16` that has 16 integer digits is not rounded. | same |
| The 15 digits come from the shortest decimal that reads back as the number, rounded half up at the sixteenth digit: `3395.843825702095` shows as `3395.8438257021`. | same |
| With the option to quote every text cell, text and errors are quoted and numbers and booleans are not; with the option of a byte order mark, the text starts with U+FEFF. | same |
| Booleans are `TRUE` and `FALSE` and errors their text, `Err:502` among them. | same |

The writer exports the sheet it is given: the choice of the sheet is the caller's.

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| A formula whose result `LibreOffice` calculates again when it loads is shown with the result that the workbook holds, not with the one `LibreOffice` calculates. | CSV writer | the formula engine (M2) | The value is the calculation of `sheetrs_calc::recalculate`, which a caller runs before writing; the last digit is the numeric policy of the formula crate (libm is the reference, one ulp accepted for the functions that depend on it). |
| Character sets other than UTF-8, saving formulas instead of results, and the choice between the value and the text of a cell as shown by its format are not options of the writer. | CSV writer | the formula engine (M2) | They depend on the locale and on number formats, which M2 maps (see [localization](../../model/l10n.md)). |
