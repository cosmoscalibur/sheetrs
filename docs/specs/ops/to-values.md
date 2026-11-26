# Formula to Value

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops`.

## Observations

| Behaviour | Test |
| --- | --- |
| Formula to Value turns a formula that evaluates to an error into an empty text cell. | `error_formula_conversion_empty_string` in `sheetrs-testkit` and `error_formula_becomes_empty_text` in `sheetrs-ops` |
| Formula to Value converts the cached results, so the cells must be calculated first: a formula that is stale is `Error::NotCalculated`. | `oracle.py`, operation `to_values`, and `turning_formulas_into_values` in `sheetrs-ops` |
| The formulas outside the rectangle keep their formula. | same |
| The formulas that read a cell of the rectangle, whether it held a formula or not, are calculated again, and so are those that read them, through others; the rest keep the result that the file cached. The model flags the readers of the rectangle, and the calculation that follows reaches the others. | `stale_after_structure_edits` (oracle, the conversions of a rectangle with an empty cell, of one formula and of another sheet, with results that no formula gives) and `conversion_flags_readers_of_converted` in `sheetrs-ops` |
| `ConvertFormulaToValue` over part of an array formula raises nothing in the oracle and leaves the array as it was, and over the whole array it gives the values; the model gives `Error::ArrayFormula` for part of one and changes nothing, so the workbook is the same and the error tells that nothing was converted. | `converting_part_of_an_array_is_refused` in `sheetrs-ops`; what the oracle did was seen in `array_edit_observations.tsv` (`values_middle_cell`, `values_whole_array`) |

## Open defects

None.
