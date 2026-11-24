# Find

Search of `sheetrs-ops` (`find`), measured against the oracle (`LibreOffice` 26.8,
`XSearchable` with `SearchByRow`). It returns [references](references.md) to cells, one for each
cell that matches, whatever it looked in; `Refs::find` is the expression that gives them to an
operation. `find_number` makes the same visit for a number (see [references](references.md)).

## Observations

| Behaviour | Test |
| --- | --- |
| Inside a rectangle the visit goes column by column, each from the top, and row by row when `by_row` is set; `by_row` is off by default, as in the oracle. | `find_visits_column_major_unless_row` in `sheetrs-ops` |
| The visit covers the references it is given in the order given, each as one rectangle, and a cell covered twice is reported where it was first found. This is a decision of SheetRS: the oracle ignores the limits of each range when it searches several. | `find_reports_cell_once_scope_order` in `sheetrs-ops` |
| A match is the whole text of a cell or a part of it, with or without case. | `find_whole_cell_part_case` in `sheetrs-ops` |
| A reference of no columns or no rows covers no cell, a rectangle with swapped corners covers the same cells as in order, and an empty text matches no cell; the oracle is not measured for the empty text. | `find_covers_lines_swapped_corners` in `sheetrs-ops` |
| A sheet that is not there is `Error::NoSuchSheet`. | `find_missing_target_errors` in `sheetrs-ops` |
| A defined name among the references is searched as the range it points at, as in [Clear](clear.md): the same resolution and the same errors (`Error::NoSuchName`, `Error::NotARange`). | `find_visits_name_range`, `name_lookup_own_scope_only` and `non_reference_name_refused` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| Only cells whose value is a text match; the oracle also matches the displayed text of numbers and dates, and the text of formulas when it searches formulas. | M3 | The displayed text needs the number formats. |
| The order is measured on the oracle in the probes, but no oracle test compares the results of `find` with it yet. | M3 | The test needs the search operation in the oracle bench. |
