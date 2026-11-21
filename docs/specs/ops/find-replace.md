# Find and Replace

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`find_replace`,
`Operation::FindReplace`); it returns how many cells changed.

## Observations

| Behaviour | Test |
| --- | --- |
| Searching formulas rewrites the text of the formulas that match and they stay formulas, calculated again, and a number is looked at as its text: `12` with `1` replaced by `9` is `92`. | `replacing_in_formulas_rewrites_their_text_and_turns_text_into_numbers` in `sheetrs-ops` (oracle) |
| Searching values looks at the result a formula shows, and a formula that matches becomes a constant. | `replacing_in_values_turns_the_formulas_that_match_into_constants` in `sheetrs-ops` (oracle) |
| A whole-cell match replaces the whole text and a partial one every occurrence, with or without case; the count is the number of cells, and a cell that two selections cover changes once. | `replacing_changes_the_whole_cell_or_every_occurrence_and_counts_the_cells` and `replacing_in_formulas_keeps_them_formulas_and_in_values_makes_them_constants` in `sheetrs-ops` |
| The text that results is read as typed: a plain decimal number is a number, an empty result empties the cell, any other text is text. | `replacing_reads_the_result_as_typed_and_an_empty_result_empties_the_cell` in `sheetrs-ops` and the oracle tests above |
| A formula of ODS is searched without its `of:=` prefix, which stays. | `replacing_in_a_formula_of_ods_keeps_its_prefix` in `sheetrs-ops` |
| A shared formula is written out as the text of each cell before it is searched or changed, and in the search for values it becomes a constant like any other; the others keep their text. | `replacing_in_a_shared_formula_gives_each_cell_its_own_text` and `replacing_in_values_turns_a_shared_formula_into_a_constant_and_keeps_the_others` in `sheetrs-ops` |
| Everything is checked before anything changes: a sheet that is not there, or a formula that is not calculated in the search for values, leaves the workbook as it was. | `a_replacement_that_cannot_finish_changes_nothing` in `sheetrs-ops` |
| The cells of an array formula do not change. | `replacing_leaves_the_cells_of_an_array_formula_and_reports_what_it_cannot_read` in `sheetrs-ops` |
| The formulas of the workbook are marked to calculate again when a cell changes. | `replacing_in_formulas_keeps_them_formulas_and_in_values_makes_them_constants` in `sheetrs-ops` |
| A defined name as target or in the selection is the range it points at, as in [Clear](clear.md): the same resolution and the same errors (`Error::NoSuchName`, `Error::NotARange`). The oracle replaces in the range of a name of one area. | `replacing_in_a_name_changes_the_cells_of_the_range_it_points_at` in `sheetrs-ops` (oracle and model) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| Searching values compares the results that were calculated before the operation; the oracle recalculates the cells that read a replaced cell as it goes, so a formula whose result stops matching stays a formula there and becomes a constant here. | M3 | It needs the dependents recalculated after each cell. |
| The text that results is read as a plain decimal number only; dates, times, percentages, booleans, a leading apostrophe and text that starts with `=` stay text, where the oracle gives them their type or a formula. Cells with the Text format also keep text there. | M3 | It needs the number formats of the cells and the parsing of what is typed. |
| The oracle can also search with regular expressions and wildcards, search the shown text of formatted numbers, and skip filtered rows; none of them is offered. | M3 | They are options of the search that no plan needs yet. |
| A search for an empty text finds nothing; the oracle is measured for it only by its return of 0. | M3 | None. |
| A number is searched as its 15 significant digits written in decimal; the oracle writes large and small numbers with an exponent. | M3 | It needs the number-to-text rules of the oracle. |
| The oracle marks as stale only the dependents of the changed cells; every formula is marked here. | M7 | It needs the dependency graph. |
