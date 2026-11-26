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
| The visit covers the references it is given in the order given, each as one rectangle, and a cell covered twice is reported where it was first found. This is a decision of SheetRS: the oracle ignores the limits of each range when it searches several. | `find_reports_cell_once_scope_order` in `sheetrs-ops` |
| The text of a cell is the text of its edit line: a text is itself, a boolean `TRUE` or `FALSE`, a number its 15 significant digits whatever its format (an exponent has three digits and the mantissa no trailing zeros: `1E-020`, `1E+016`), a percentage its hundredths with `%` (`12.5%` for `0.125` with `0.00%`), a date `YYYY-MM-DD` when its format is that of ISO 8601 and `MM/DD/YYYY` otherwise (the first pattern of the locale), with ` HH:MM:SS` added when the number has a time of the day or the format a time, a time of the day `hh:mm:ss AM/PM`, and an elapsed time `hh:mm:ss`. The first section of the format decides whether it is a percentage or a date, whichever section the number takes. An empty cell, an error and a number that is not finite match nothing. | `find_looks_at_the_text_of_the_edit_line` in `sheetrs-ops` and `searching_values_looks_at_the_edit_line` in `sheetrs-ops` (oracle) |
| A match is the whole text of a cell or a part of it, with or without case. | `find_whole_cell_part_case` in `sheetrs-ops` |
| A reference of no columns or no rows covers no cell, a rectangle with swapped corners covers the same cells as in order, and an empty text matches no cell; the oracle is not measured for the empty text. | `find_covers_lines_swapped_corners` in `sheetrs-ops` |
| A sheet that is not there is `Error::NoSuchSheet`. | `find_missing_target_errors` in `sheetrs-ops` |
| A defined name among the references is searched as the range it points at, as in [Clear](clear.md): the same resolution and the same errors (`Error::NoSuchName`, `Error::NotARange`). | `find_visits_name_range`, `name_lookup_own_scope_only` and `non_reference_name_refused` in `sheetrs-ops` |
| The number of an elapsed-time format is written as an elapsed time below 32 767 hours (1 365.29 days, including the negative serials measured) and as a date and a time from there; the sweep of the oracle runs from 2.5 to 20 000 days and is exact between 32 766.5 and 32 767 hours. | `searching_values_looks_at_the_edit_line` in `sheetrs-ops` (oracle) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The edit line is measured in the English of the United States only. Measured with the office started in `de-DE`, `es-CO` and `fr-FR`, a document that the bench makes keeps the edit line of its own default locale (`1.5`, `03/15/2023`, `06:00:00 AM`), so the system locale does not change it and the model, which follows the locale of the workbook, differs from it in that setup. Comparing another locale needs a document that carries its own (an ODS file with a language on its number formats). | M3 | The bench has to open a file whose number formats name the locale. |
| A negative serial of a date or a time other than the elapsed-time format, and the numbers that need 17 digits (`1.7976931348623157E+308`), are not compared with the oracle. | M3 | The oracle has to be measured on a sweep of serials of those formats. |
| A search of formulas, the search of the text a formula shows (the oracle compares the result as it is shown), regular expressions and wildcards are not offered. | M3 | None of them is needed by a plan yet. |
| The order is measured on the oracle in the probes, but no oracle test compares the results of `find` with it yet. | M3 | The test needs the search operation in the oracle bench. |
