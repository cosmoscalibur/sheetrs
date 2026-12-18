# XLSX workbook and sheets

Workbook-level parts read by `sheetrs-xlsx`: properties, sheet list and relationships.

## Observations

| Behaviour | Test |
| --- | --- |
| The `date1904` attribute is on for the words `true`, `on` and `t`, or a number other than zero after optional whitespace; the last workbook properties element wins. | `date_cells_follow_date_system_flag` in `sheetrs-xlsx` |
| A sheet is hidden when its `state` is exactly `hidden` or `veryHidden`; any other state, in any case, is visible. | `sheet_visibility_states_are_read_as_the_oracle_reads_them` in `sheetrs-xlsx` |
| The sheet the workbook opens on is shown whatever its state says: the one the integer that `activeTab` of the first `workbookView` starts with names, or the first sheet when that is not a sheet. | `sheet_visibility_states_are_read_as_the_oracle_reads_them` in `sheetrs-xlsx` |
| `read_parallel` reads a sheet of 2 MiB or more of XML in blocks of rows on the number of threads it is given, and leaves the workbook that `read` leaves; one thread reads as `read` does. A sheet with a row without its `r` attribute, or with a cell at an address that two blocks hold, is read in order. | `a_plain_worksheet_is_read_in_blocks`, `the_parallel_reader_reads_the_sheets_the_sequential_one_reads`, `the_parallel_reader_reads_the_cells_the_sequential_one_reads`, `unaddressed_rows_are_read_sequentially`, `unaddressed_rows_give_the_cells_of_the_sequential_reader` and `a_repeated_address_across_blocks_is_read_sequentially`, `a_repeated_address_across_blocks_gives_the_cells_of_the_sequential_reader` in `sheetrs-xlsx` |
| `LibreOffice` renames a sheet when it loads it (`sheet_names_observations.tsv`): a name with one of `[ ] * ? : / \` or an apostrophe at either end becomes `Sheet` and the number of the sheets there are (at least one) plus one, up to the first that is free (`a/b` is `Sheet2`, and a second `a/b` is `Sheet3`); an empty name is `Sheet`; a name that another sheet has, in any case, gets `_2`, `_3`... after it (`A`, `A` is `A`, `A_2`; `A`, `A`, `A_2`, `a` is `A`, `A_2`, `A_2_2`, `a_3`). A name of more than 31 characters and `History` stay. The reader names the sheets so. | `sheet_names_are_adjusted_as_the_office_adjusts_them` in `sheetrs-io` and `sheet_names_unusable_repeated_replaced` in `sheetrs-xlsx` |
| A sheet whose relationship is missing is an empty sheet, with its name. | `a_sheet_without_a_relationship_is_listed`, `a_sheet_without_a_relationship_is_empty`, `a_sheet_with_a_relationship_is_read` in `sheetrs-xlsx` |
| A workbook part that is not well formed anywhere (an undefined entity, a repeated attribute, an end tag that closes another element, a tag that is not finished, a part cut short, a character reference to a character that XML forbids in the name of a sheet or of a name) makes `LibreOffice` fail to load the document, and the reader fails with an error; a character reference to `&` or `<` is the character. | `workbook_part_unknown_entity_refused` and `malformed_workbook_parts_do_not_load` (oracle) in `sheetrs-xlsx` |
| `LibreOffice` reads the elements of the workbook part and of the shared strings that are in the namespace of spreadsheets, whatever their prefix, and no others: a `sheet` or an `si` in another namespace is not an entry, and a workbook whose root is in another namespace, or that lists no sheet, loads as one empty sheet `Sheet1`. | `parts_read_as_the_oracle` in `sheetrs-xlsx` (oracle) |
| The part of the relationships and the shared strings are read up to the first thing that is not well formed (an undefined entity, a repeated attribute, an end tag that closes another element, a character that XML forbids, a part cut short), and what was complete before it is kept: a relationship, a string; one that is not finished is not. A relationship without `Id` or `Target` is skipped. | `parts_read_as_the_oracle` in `sheetrs-xlsx` (oracle) |
| The shared strings are the part that the relationship of type `sharedStrings` with the smallest id names (the type in any case, in the namespace of Strict too; a `TargetMode="External"` names none; an absolute target is from the root of the package), whatever the place of the relationship; a part at `xl/sharedStrings.xml` that no relationship names is not read, and a relationship whose part is missing gives no strings. | same |
| A sheet whose part is missing from the package is an empty sheet, with its name. | `sheet_target_missing` in `namespaced_parts` (oracle) and `missing_worksheet_part_is_an_empty_sheet` in `sheetrs-xlsx` |

## Open defects

None known.
