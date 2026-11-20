# Formula to Value

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops`.

## Observations

| Behaviour | Test |
| --- | --- |
| Formula to Value turns a formula that evaluates to an error into an empty text cell. | `converting_an_error_formula_to_a_value_leaves_an_empty_string` in `sheetrs-testkit` and `a_formula_that_gives_an_error_becomes_an_empty_text` in `sheetrs-ops` |
| Formula to Value converts the cached results, so the cells must be calculated first: a formula that is stale is `Error::NotCalculated`. | `oracle.py`, operation `to_values`, and `turning_formulas_into_values_keeps_the_results_and_the_rest` in `sheetrs-ops` |
| The formulas outside the rectangle keep their formula and their result. | same |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| An array formula inside the rectangle is refused with `Error::ArrayFormula`. | M3 | It is observed with the array formulas of the private books. |
