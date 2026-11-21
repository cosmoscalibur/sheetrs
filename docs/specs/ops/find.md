# Find

Search operation of `sheetrs-ops` (`find`), measured against the oracle (`LibreOffice` 26.8,
`XSearchable` with `SearchByRow`).

## Observations

| Behaviour | Test |
| --- | --- |
| Inside a rectangle the visit goes column by column, each from the top, and row by row when `by_row` is set; `by_row` is off by default, as in the oracle. | `find_visits_by_column_unless_asked_by_row` in `sheetrs-ops` |
| With a selection the visit covers its references in the order given, each as one rectangle, and a cell covered twice is reported where it was first found. This is a decision of SheetRS: the oracle ignores the limits of each range when it searches several. | `find_covers_the_scope_in_the_order_it_is_given_and_reports_a_cell_once` in `sheetrs-ops` |
| A match is the whole text of a cell or a part of it, with or without case. | `find_by_whole_cell_or_part_and_by_case` in `sheetrs-ops` |
| A reference of no columns or no rows covers no cell, a rectangle with swapped corners covers the same cells as in order, and an empty text matches no cell; the oracle is not measured for the empty text. | `find_covers_lines_and_swapped_corners_and_nothing_for_empty_input` in `sheetrs-ops` |
| A sheet that is not there is `Error::NoSuchSheet`. | `find_on_a_missing_sheet_or_a_name_is_an_error` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A defined name as target or in the selection is `Error::UnsupportedReference`; the oracle searches the range the name points at. | M3 | The range of a name has to be read from its expression. |
| Only cells whose value is a text match; the oracle also matches the displayed text of numbers and dates, and the text of formulas when it searches formulas. | M3 | The displayed text needs the number formats. |
| The order is measured on the oracle in the probes, but no oracle test compares the results of `find` with it yet. | M3 | The test needs the search operation in the oracle bench. |
| `Operation` has no variant for `Select` or `Find`, so a plan cannot run them. | M3 | The plan has to carry the selection between operations. |
