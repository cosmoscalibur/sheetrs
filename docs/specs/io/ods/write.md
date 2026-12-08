# ODS writing

How `LibreOffice` 26.8 writes a workbook as ODS.

## Observations

| Behaviour | Test |
| --- | --- |
| `office:value` holds a number with 15 significant digits, taken from the shortest decimal that reads back as the number and rounded half up at the sixteenth. It is written in full from `1E-14` up to `1E+15` and below 2^53, and with an exponent of three digits outside (`1E+016`, `9E-016`); a negative zero is `-0`. | `stored_numbers_match` in `sheetrs-ods` |
| A workbook read from an ODS package and not changed is written with every entry as it was read, `content.xml` included, byte for byte. | `unchanged_workbook_writes_identically` in `sheetrs-ods` |
| A changed workbook keeps every entry but `content.xml`, which is written from the model, and `settings.xml` when it opens on another sheet than the active sheet of the model. | `changed_workbook_keeps_other_parts` in `sheetrs-ods` |
| The sheet the workbook opens on is the `ActiveTable` of the view of `settings.xml`: the `settings.xml` of a package that was read is written again only when it opens on another sheet than the model's, with its item replaced (an empty one filled), the item added to its first view, or a view added to its view settings when it has none (the oracle saves an ODS without a view and without `ActiveTable`), and a new package, or a package that was read without `settings.xml`, gets a `settings.xml` with one view when that sheet is not the first shown table (listed in the manifest of the package). `LibreOffice` opens what is written on that sheet. | `active_sheet_is_written_and_read` in `sheetrs-ods`, `active_sheet_follows_sheet_steps` in `sheetrs-ops` (oracle), `a_package_without_settings_is_written_with_the_table_opened_on` and `the_office_opens_a_written_package_on_its_table` (oracle) in `sheetrs-ods` |
| `LibreOffice` loads what the writer produces as the reader reads it: numbers, text with runs of spaces, tabs and line breaks, booleans, errors, formulas and the gaps between cells and rows. | `written_workbooks_load` in `sheetrs-ods` |
| Names, hidden tables and the date system of a written package load as the reader reads them. | `written_names_tables_dates_load` in `sheetrs-ods` |
| A matrix is written as one formula in its first cell, with the size of its area, and the cells it covers as `table:covered-table-cell`. `LibreOffice` drops the characters XML 1.0 does not allow from text, and writes `#VALUE!` for errors it has no name for. | `written_matrices_odd_text_load` and `matrices_odd_text_write` in `sheetrs-ods` |
| The formulas of a workbook read from XLSX are written as the oracle saves them, shared groups included: each cell gets the formula of its anchor moved to it. | `xlsx_formulas_written_ods` in `sheetrs-xlsx` |
| The names of a workbook read from XLSX are written as ODS saves them: a name that is a reference and nothing else is a range with an address without brackets, and any other is an expression. | `xlsx_names_written_ods` in `sheetrs-xlsx` |
| The rows and columns written with their hidden state and sizes load as the oracle has them. | `hidden_lines_sizes_after_operations` in `sheetrs-ops` (oracle) |
| A filtered row is written with `table:visibility="filter"` and no `table:database-range`, and the oracle loads it as a row that a filter hides, as it loads a row hidden by hand written with `collapse` as hidden by hand. | `written_files_filtered_rows` in `sheetrs-ops` (oracle) |
| The files that the oracle saves with a filter have `table:visibility="filter"` on the rows it hides, and a `table:database-range` that the reader does not read. | `saved_files_filtered_rows` in `sheetrs-ops` (oracle) |
| A constant error is not a value of an ODS cell: it is the formula that is that error, and the reader leaves its cached text to be calculated again. A carriage return in text is read as a line feed. | `written_workbooks_read_back` in `sheetrs-ods` |
| `LibreOffice` does not load a package whose `content.xml` states an `office:version` other than the one the manifest declares in `manifest:version` (`1.4` in the packages `LibreOffice` 26.8 saves): the document is not created. The writer states in `content.xml` the version of the manifest of the package it keeps, and `1.4`, the version `LibreOffice` 26.8 saves, for a package it starts or a manifest that declares none. | `saved_packages_load_after_writing` in `sheetrs-ods`, with manifests that declare `1.2`, `1.3` and `1.4`; `content_states_manifest_version` and `content_states_writer_version_without_manifest` in `sheetrs-ods` |
| The manifest of a package saved by `LibreOffice` lists `Configurations2/`, a directory entry that the writer does not write; the package loads without it, and loads as the oracle loaded the original: reads, names and sheets. | `saved_packages_load_after_writing` in `sheetrs-ods` |
| A formula is written as `of:=...`, and `LibreOffice` resolves the prefix only when `content.xml` declares `xmlns:of`; without it the cell loads as `Err:510` with the formula `=of:=...`. | `written_formulas_load` in `sheetrs-ods` |
| The data validations of a workbook are written in `table:content-validations`, with the cells that name them (empty ones too, with repeat counts for a whole column) and the formulas in the grammar of ODS; the oracle reads them as it reads the source. See [validation](../../model/validation.md). | `written_validations_read_as_the_source` and `empty_validated_cells_and_big_areas_are_written` in `sheetrs-xlsx` (oracle), `written_ods_reads_as_the_ods_that_the_office_saved` in `sheetrs-xlsx` |

`LibreOffice` writes a sheet that is very hidden in the source as hidden (see [XLSX writing](../xlsx/write.md)), which is what the writer does.

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| The fonts, fills, borders and merged cells inside `content.xml` are lost when the workbook was changed after it was read: the writer then writes `content.xml` from the model. The hidden state, the sizes and the styles of rows and columns and the number format of every cell are kept (see [row and column attributes](../../model/lines.md) and [number formats](styles.md)). | M3 operations | the ODS writer | Carrying them through a change means moving them with the cells, which is what the operations of M3 (delete rows and columns, replace formulas by values) define for every format; designing it before them would fix a behaviour the oracle has not shown yet. |
