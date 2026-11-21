# Clear

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`Operation::Clear`).

## Observations

| Behaviour | Test |
| --- | --- |
| Clear empties the numbers, texts and formulas of the cells a reference covers, as `clearContents` with the value, date, text and formula flags does, and moves nothing. | `clearing_a_range_empties_its_cells_and_the_formulas_that_read_them_follow` in `sheetrs-ops` (oracle) |
| Clear empties numbers, texts and formulas of the range and leaves the cell in place with its style. | `clearing_a_range_empties_numbers_texts_and_formulas_and_keeps_the_style` in `sheetrs-ops` |
| The formulas of every sheet that read the emptied cells are calculated again. | `clearing_marks_the_formulas_of_other_sheets_to_calculate` in `sheetrs-ops` |
| The cells outside the range keep their values. | `clearing_a_range_empties_numbers_texts_and_formulas_and_keeps_the_style` in `sheetrs-ops` |
| A rectangle that cuts an array formula is refused and nothing changes; one that covers it whole removes it. | `clearing_an_array_formula_needs_the_whole_array` in `sheetrs-ops` |
| A reference that covers cells on a sheet that is not there is `Error::NoSuchSheet`; a reference of no columns or rows covers none and changes nothing. | `clearing_on_a_missing_sheet_is_reported` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A defined name as target is `Error::UnsupportedReference`; the oracle empties the range the name points at. | M3 | The range of a name has to be read from its expression. |
| A rectangle that cuts an array formula is `Error::ArrayFormula`, as in `ToValues`; the oracle is not measured for it. | M3 | It needs a probe of `clearContents` over part of an array. |
| Notes are not part of the model, so the flag that empties them has no counterpart; the formats of the cells stay. | M3 | The formats are kept as the oracle keeps them, notes are outside the model. |
| The formulas of every sheet are marked to calculate, where the oracle calculates only the dependents of the range. | M7 | It changes what a stale cache keeps; it needs the dependency graph to mark only the dependents. |
