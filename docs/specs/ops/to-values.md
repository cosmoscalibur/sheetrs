# Formula to Value

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops`.

## Observations

| Behaviour | Test |
| --- | --- |
| Formula to Value turns a formula that evaluates to an error into an empty text cell. | `error_formula_conversion_empty_string` in `sheetrs-testkit` and `error_formula_becomes_empty_text` in `sheetrs-ops` |
| Formula to Value converts the cached results, so the cells must be calculated first: a formula that is stale is `Error::NotCalculated`. | `oracle.py`, operation `to_values`, and `turning_formulas_into_values` in `sheetrs-ops` |
| The formulas outside the rectangle keep their formula and their result. | same |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| An array formula inside the rectangle is refused with `Error::ArrayFormula`. | M3 | It is observed with the array formulas of the private books. |
