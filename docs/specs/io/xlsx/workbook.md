# XLSX workbook and sheets

Workbook-level parts read by `sheetrs-xlsx`: properties, sheet list and relationships.

## Observations

| Behaviour | Test |
| --- | --- |
| The `date1904` attribute is on for the words `true`, `on` and `t`, or a number other than zero after optional whitespace; the last workbook properties element wins. | `date_cells_follow_date_system_flag` in `sheetrs-xlsx` |
| A sheet is hidden when its `state` is exactly `hidden` or `veryHidden`; any other state, in any case, is visible. | `sheet_visibility_states` in `sheetrs-xlsx` |
| The sheet the workbook opens on is shown whatever its state says: the one the integer that `activeTab` of the first `workbookView` starts with names, or the first sheet when that is not a sheet. | `sheet_visibility_states` in `sheetrs-xlsx` |
| `read_parallel` reads a sheet of 2 MiB or more of XML in blocks of rows on the number of threads it is given, and leaves the workbook that `read` leaves; one thread reads as `read` does. A sheet with a row without its `r` attribute, or with a cell at an address that two blocks hold, is read in order. | `parallel_reader_matches_sequential`, `unaddressed_rows_sequential` and `repeated_address_across_blocks_sequential` in `sheetrs-xlsx` |

## Open defects

- LibreOffice loads files with undefined entities, character references to forbidden
  characters and a sheet whose relationship is missing (as an empty sheet); the reader fails on them, and on a workbook part, relationships part or shared
  strings part that is cut short.
- LibreOffice renames sheets with invalid names and loads duplicate names as separate sheets;
  the reader keeps the names as stored.
