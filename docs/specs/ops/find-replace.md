# Find and Replace

Operation observed through `sheetrs-testkit`, applied by `sheetrs-ops` (`find_replace`,
`Operation::FindReplace`, which looks in the cells that an expression of [references](references.md) gives); it returns how many cells changed.

## Observations

| Behaviour | Test |
| --- | --- |
| Searching formulas rewrites the text of the formulas that match and they stay formulas, calculated again, and a number is looked at as its text: `12` with `1` replaced by `9` is `92`. | `replacing_formulas_rewrites_text` in `sheetrs-ops` (oracle) |
| Searching values looks at the result a formula shows, and a formula that matches becomes a constant. | `replacing_values_makes_constants` in `sheetrs-ops` (oracle) |
| The cells are found as [Find](find.md) finds them: the same syntaxes, the same matches, the same fold of letters and the same rows left out (those that a filter hides, unless `filtered_rows` is set). | `replacing_with_patterns_writes_what_the_oracle_writes` and `replacing_leaves_out_filtered_rows_unless_asked` in `sheetrs-ops` (oracle) |
| A regular expression expands the replacement as the oracle does: `\\` is first read as `\`; then `&` and `$0` are the match, `$1` to `$9` its groups (one digit: `$10` is the first group and a `0`; a group that is not there is empty), `\&` and `\$` are those characters, `\t` a tab, and any other backslash (`\n`, `\1`) and `$` stay as they are. The other syntaxes write the replacement as it is, `&`, `$1` and `~` included. Each match of one character or more is replaced and the empty ones are not (`x*` by `Y` makes `xabcx` `YabcY`), and a wildcard `*` takes as much as it can (`a*` by `W` makes `xabcx` `xW`). | `replacing_with_patterns_writes_what_the_oracle_writes` in `sheetrs-ops` (oracle) and `replacing_regex_expands_match_groups_and_escapes` in `sheetrs-ops` |
| Searching formulas looks at the text of a formula from its `=`; a formula whose text after the replacement no longer starts with `=` becomes the constant that the text types (`^=` by nothing makes `=1+2` the text `1+2`). | `replacing_with_patterns_writes_what_the_oracle_writes` in `sheetrs-ops` (oracle) |
| A whole-cell match replaces the whole text and a partial one every occurrence, with or without case; the count is the number of cells, and a cell that two references cover changes once. | `replacing_whole_cell_or_every_occurrence` and `replacing_formulas_keeps_formulas` in `sheetrs-ops` |
| The text that results is read as typed: a plain decimal number is a number, an empty result empties the cell, any other text is text. | `replacing_reads_result_typed` in `sheetrs-ops` and the oracle tests above |
| A formula of ODS is searched without its `of:=` prefix, which stays. | `replacing_ods_formula_keeps_prefix` in `sheetrs-ops` |
| A shared formula is written out as the text of each cell before it is searched or changed, and in the search for values it becomes a constant like any other; the others keep their text. | `replacing_shared_formula_splits_cells` and `replacing_values_unshares_formula` in `sheetrs-ops` |
| Everything is checked before anything changes: a sheet that is not there, or a formula that is not calculated in the search for values, leaves the workbook as it was. | `failed_replacement_changes_nothing` in `sheetrs-ops` |
| The cells of an array formula do not change. | `replacing_skips_array_formula_cells` in `sheetrs-ops` |
| The formulas of the workbook are marked to calculate again when a cell changes. | `replacing_formulas_keeps_formulas` in `sheetrs-ops` |
| A number is searched as the text of its edit line, the same as in [Find](find.md): its digits whatever its format, its hundredths with `%` for a percentage, and its date or time. | `searching_values_looks_at_the_edit_line` in `sheetrs-ops` (oracle) |
| A defined name among the references to look in is the range it points at, as in [Clear](clear.md): the same resolution and the same errors (`Error::NoSuchName`, `Error::NotARange`). The oracle replaces in the range of a name of one area. | `replacing_name_changes_range` in `sheetrs-ops` (oracle and model) |
| A replacement marks to calculate again the formulas that read a cell that it changed, and the formulas whose text it changed, as the oracle calculates only those; the formulas that read nothing that changed keep their results. | `find_replace_recalculates_only_what_reads_what_it_changes` in `sheetrs-ops` (oracle, with results that no formula gives) |
| A search for an empty text changes nothing in either mode, as the oracle leaves the cells. | `a_search_for_an_empty_text_changes_nothing` in `sheetrs-ops` (oracle) |
| Searching values visits the cells in the order the oracle does and, when a replacement changes a result that a formula of the range shows, replaces cell by cell, calculating the formulas that read each cell it changes before it looks at the next: a formula whose result stops matching stays a formula, and one that starts to match becomes a constant. When no formula of the range reads what changes, the search finds the same cells as before and writes them in one pass. What was calculated on the way is only for the next cell to look at: the formulas that read what changed, and those that were waiting for a calculation, are marked to calculate again, and a failure puts the workbook back as it was. | `searching_values_recalculates_the_readers_cell_by_cell` in `sheetrs-ops` (oracle), and `searching_values_looks_at_what_each_replacement_leaves_in_the_readers` in `sheetrs-ops` |
| The text that results is typed as the office types it: a leading apostrophe is dropped and leaves text, `TRUE` and `FALSE` are 1 and 0, a percent, a currency, a negative between parentheses or with the sign after, a date (`1/2/2020`, `2020-01-02`) and a time are their number, spaces around a number are ignored, and `1,5`, `0x10`, `1 000` and `#N/A` stay text. | `a_replacement_is_typed_as_the_office_types_it` in `sheetrs-ops` (oracle, in the `en_US` locale) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A formula that reads a cell of the range only through `INDIRECT` or `OFFSET` is not found as a reader when the search decides whether replacing cell by cell is needed, so it is looked at with what it showed when the search began; the oracle is not measured on it. | M3 | The dependencies the planner reads are the static ones. |
| The text that results is typed as the office types it, except a text that starts with `=` (the office makes a formula, the model keeps the text), a date written without a year (it takes the year of the clock, which a replacement does not receive), and a cell with the Text format (the office keeps text there). | M3 | The formula needs the grammar of what is typed; the others need the clock and the number formats of the cells. |
| The regular expressions are those of [Find](find.md), with the same differences from the oracle's. | M3 | See there. |
