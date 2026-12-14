# Find

Search of `sheetrs-ops` (`find`), measured against the oracle (`LibreOffice` 26.8,
`XSearchable` with `SearchByRow`). It returns [references](references.md) to cells, one for each
cell that matches, whatever it looked in; `Refs::find` is the expression that gives them to an
operation.

The text of a cell, which `find` compares with the text searched, is the text that its edit line
shows, and not the one its number format writes (`1` with the format `0.00` shows `1.00` in the sheet
and `1` in the edit line). That is what the oracle compares in a search of values.

## Observations

| Behaviour | Test |
| --- | --- |
| Inside a rectangle the visit goes column by column, each from the top, and row by row when `by_row` is set; `by_row` is off by default, as in the oracle. | `find_visits_column_major_unless_row` in `sheetrs-ops` |
| The visit covers the references it is given in the order given, each as one rectangle, and a cell covered twice is reported where it was first found. This is a decision of SheetRS: the oracle ignores the limits of each range when it searches several. | `find_reports_a_cell_once_in_the_order_of_the_scope` in `sheetrs-ops` |
| The text of a cell is the text of its edit line: a text is itself, a boolean `TRUE` or `FALSE`, a number its 15 significant digits whatever its format (an exponent has three digits and the mantissa no trailing zeros: `1E-020`, `1E+016`), a percentage its hundredths with `%` (`12.5%` for `0.125` with `0.00%`), a date `YYYY-MM-DD` when its format is that of ISO 8601 and `MM/DD/YYYY` otherwise (the first pattern of the locale), with ` HH:MM:SS` added when the number has a time of the day or the format a time, a time of the day `hh:mm:ss AM/PM`, and an elapsed time `hh:mm:ss`. The first section of the format decides whether it is a percentage or a date, whichever section the number takes. An empty cell, an error and a number that is not finite match nothing. | `find_looks_at_the_text_of_the_edit_line` in `sheetrs-ops` and `searching_values_looks_at_the_edit_line` in `sheetrs-ops` (oracle) |
| A match is the whole text of a cell or a part of it, with or without case. | `find_matches_a_whole_cell_or_a_part_with_or_without_case` in `sheetrs-ops` |
| A reference of no columns or no rows covers no cell, a rectangle with swapped corners covers the same cells as in order, and an empty text matches no cell. This is a decision of SheetRS: the oracle's search for an empty regular expression reports some empty cells of the range and not others (`B3` and `D3` of a range `A1:D5` whose cells around them hold texts), a rule that no observation explains. | `find_covers_the_lines_between_swapped_corners` in `sheetrs-ops` |
| A sheet that is not there is `Error::NoSuchSheet`. | `find_missing_target_errors` in `sheetrs-ops` |
| A defined name among the references is searched as the range it points at, as in [Clear](clear.md): the same resolution and the same errors (`Error::NoSuchName`, `Error::NotARange`). | `find_visits_the_range_of_a_name`, `name_lookup_own_scope_only` and `non_reference_name_refused` in `sheetrs-ops` |
| The text is read as `syntax` says: as it is, with wildcards (`*` any characters, line breaks included, `?` one letter of the search fold, so `Stra?e` does not find `Straße`, and `\` the escape character, which is the default of the oracle's search descriptor and not the `~` of the criteria of functions), or as a regular expression in the syntax of the `regex` crate. A regular expression that does not compile matches nothing, as the oracle finds nothing for one it cannot read (`[`). | `finding_gives_the_cells_in_the_order_of_the_oracle` in `sheetrs-ops` (oracle) and `find_reads_patterns_and_skips_filtered_rows` in `sheetrs-ops` |
| A cell matches when some match of one character or more is in its text (`x*` finds only the cells with an `x`); a whole-cell match is the first match of the text when it spans the whole text, so `a\|abc` finds no cell `abc`, as in the oracle. | `finding_gives_the_cells_in_the_order_of_the_oracle` in `sheetrs-ops` (oracle) |
| A text or a wildcard pattern that ignores case is matched over the search fold of the oracle: lower case through upper case, so `ss` and `ß` find both `Straße` and `STRASSE`. | `finding_gives_the_cells_in_the_order_of_the_oracle` in `sheetrs-ops` (oracle) |
| With `look_in` set to formulas a formula is looked at as its text from the `=` (`^=` finds every formula, `abc` does not find `="ab"&"c"`) and any other cell as its edit line; with values a formula is looked at as the result it shows. | `finding_gives_the_cells_in_the_order_of_the_oracle` in `sheetrs-ops` (oracle) |
| The rows that a filter hides are left out unless `filtered_rows` is set, as the oracle leaves them out unless `SearchFiltered` is; the rows hidden by hand are searched. | `replacing_leaves_out_filtered_rows_unless_asked` in `sheetrs-ops` (oracle) and `find_reads_patterns_and_skips_filtered_rows` in `sheetrs-ops` |
| The cells are given in the order in which the oracle's `findFirst` and `findNext` give them, by columns and by rows. | `finding_gives_the_cells_in_the_order_of_the_oracle` in `sheetrs-ops` (oracle) |
| The number of an elapsed-time format is written as an elapsed time below 32 767 hours (1 365.29 days, including the negative serials measured) and as a date and a time from there; the sweep of the oracle runs from 2.5 to 20 000 days and is exact between 32 766.5 and 32 767 hours. | `searching_values_looks_at_the_edit_line` in `sheetrs-ops` (oracle) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The edit line is measured in the English of the United States only. Measured with the office started in `de-DE`, `es-CO` and `fr-FR`, a document that the bench makes keeps the edit line of its own default locale (`1.5`, `03/15/2023`, `06:00:00 AM`), so the system locale does not change it and the model, which follows the locale of the workbook, differs from it in that setup. Comparing another locale needs a document that carries its own (an ODS file with a language on its number formats). | operations | The bench has to open a file whose number formats name the locale. |
| A negative serial of a date or a time other than the elapsed-time format, and the numbers that need 17 digits (`1.7976931348623157E+308`), are not compared with the oracle. | operations | The oracle has to be measured on a sweep of serials of those formats. |
| A regular expression is read in the syntax of the `regex` crate, which the oracle's (ICU) exceeds: a backreference (`(abc)\1`) or a lookaround (`ab(?=c)`) does not compile and matches nothing, where the oracle finds the cells; and a regular expression that ignores case folds one letter at a time, so `straße` does not find `STRASSE`, which the oracle finds. | operations | It needs an engine with backreferences, lookarounds and full case folding; the workspace has the `regex` crate only. |
