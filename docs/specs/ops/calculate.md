# Calculate

`Operation::Calculate` and `Operation::CalculateAll` of `sheetrs-ops`, with the moment that
`TODAY` and `NOW` give.

## Observations

| Behaviour | Test |
| --- | --- |
| A formula whose text cannot be read calculates to the error of its kind and keeps its text (`Err:520` for a text that ends in an operator, `Err:510` for an operator with nothing before it to operate on, `Err:511` for one with no operand before a `)` or a `,`, `Err:509`, `Err:508` and `Err:507` for table references and parentheses; see [delete](delete.md)), and one with no kind of error keeps its cached result. | `unreadable_texts_calculate_to_their_error` in `sheetrs-calc` and `unreadable_error` in `sheetrs-formula` |
| Calculate refreshes the formulas that are stale and leaves the other cached results as they are, as `calculate()` does in the oracle; the volatile formulas and those that read them are calculated by the same function and not compared here. | `calculate_versus_calculate_all` in `sheetrs-ops` |
| Calculate All refreshes every formula, as `calculateAll()` does, so a cache that no operation touched is brought up to date. | same |
| Over a workbook whose formulas hold results that they would not give, `Calculate` and `CalculateAll` leave the cells as the oracle does (the stale and volatile formulas and those that read them for the first, every formula for the second). | `calculate_and_calculate_all_over_a_workbook_with_stale_results` in `sheetrs-ops` (oracle) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A formula with a parenthesis left open calculates to `Err:508`, where `LibreOffice` closes it at the end when it loads the file and calculates the closed text (`=SUM(A20:A22` is 63 over 20, 21 and 22; `=SUM(` is 0), unless an operator, a separator or a bare parenthesis is left before the closing ones (`=ROUND(A20+` is `Err:511`); `observe_unreadable.py` of `sheetrs-testkit`. The text that `LibreOffice` reads is the one that `sheetrs/unreadable-formula` gives (see [linter](../lint/README.md)). | M6 | The parser reads the closed text as the formula of the cell, which changes what the readers keep as unreadable. |
