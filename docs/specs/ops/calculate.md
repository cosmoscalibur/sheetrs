# Calculate

`Operation::Calculate` and `Operation::CalculateAll` of `sheetrs-ops`, with the moment that
`TODAY` and `NOW` give.

## Observations

| Behaviour | Test |
| --- | --- |
| A formula with a parenthesis left open calculates as the text with its open parentheses closed at its end, as `LibreOffice` closes them when it loads the file (`=SUM(A20:A22` is 63 over 20, 21 and 22, `=SUM(` is 0, `=NOSUCHFUNC(A20` is `#NAME?`), in XLSX and in ODS; the model keeps the text as the file wrote it, where `LibreOffice` holds the closed text, and `sheetrs/unreadable-formula` of the [linter](../lint/README.md) reports it. When an operator, a separator or a bare parenthesis comes before the closing ones the text is `Err:511` (`=ROUND(A20+`, `=SUM(A20:A22,`, `=(`). | `unreadable_formulas_calculate_and_move_as_in_the_oracle` in `sheetrs-ops`, over the cases of `unreadable_observations.tsv` that `observe_unreadable.py` saw in the oracle, and `a_text_left_open_calculates_closed` in `sheetrs-calc` |
| Any other formula whose text cannot be read calculates to the error of its kind and keeps its text: `Err:520` for a text that ends in an operator or `:`, `Err:509` for one that ends in a separator, `Err:510` for an operator with nothing before it to operate on, `Err:511` for one with no operand before a `)` or a `,`, `Err:508` for a parenthesis closed twice and for a `;` of XLSX outside an inline array (`=SUM(A20;A21)`), `Err:509` for two operands of ODS with only space between them (`[.A20] [.A21]`, where XLSX reads the intersection), and `Err:509`, `Err:508` and `Err:507` for table references (see [delete](delete.md)); one with no kind of error keeps its cached result. | same, `unreadable_texts_calculate_to_their_error` in `sheetrs-calc` and `unreadable_error` in `sheetrs-formula` |
| Calculate refreshes the formulas that are stale and leaves the other cached results as they are, as `calculate()` does in the oracle; the volatile formulas and those that read them are calculated by the same function and not compared here. | `calculate_versus_calculate_all` in `sheetrs-ops` |
| Calculate All refreshes every formula, as `calculateAll()` does, so a cache that no operation touched is brought up to date. | same |
| Over a workbook whose formulas hold results that they would not give, `Calculate` and `CalculateAll` leave the cells as the oracle does (the stale and volatile formulas and those that read them for the first, every formula for the second). | `calculate_and_calculate_all_over_a_workbook_with_stale_results` in `sheetrs-ops` (oracle) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| An XLSX formula that names an external workbook (`[1]Ext!A20`) in a file with no external link calculates to its cached result, where `LibreOffice` gives `#NAME?`; one that names a sheet that is not there (`Nowhere!A20`) is `#REF!` in the model and `#NAME?` in `LibreOffice` (`#REF!` in ODS, as in the model). | M3 | The model reads a sheet that is not there as a reference to cells; the name that is not found is the defect of [rename](rename.md). |
