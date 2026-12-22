# XLSX writing

How `LibreOffice` 26.8 writes a workbook.

## Observations

| Behaviour | Test |
| --- | --- |
| XLSX export writes formula results with 15 significant digits: `=0.1+0.2` is stored as `0.3`. | `the_sheets_of_a_saved_workbook_read_back_by_name`, `the_sheets_of_a_saved_workbook_read_back_visible`, `a_formula_result_of_a_saved_workbook_reads_back_with_fifteen_digits`, `the_cells_of_a_saved_workbook_read_back_as_the_oracle_reads_them` in `sheetrs-xlsx` |
| A sheet without the XML of a package around its cells writes the merged areas of the model in `<mergeCells>`. | `merged_areas_come_back_with_what_their_cells_hold` in `sheetrs-xlsx` |
| A sheet that is very hidden is written as hidden, by `LibreOffice` as well, in XLSX and in ODS. | `very_hidden_sheets_saved_hidden` in `sheetrs-xlsx` |
| Only the first cell of an array formula is written as a formula, with the `ref` of its area; the other cells hold no formula of their own. | `an_array_keeps_its_formula_in_the_first_cell_only` in `sheetrs-xlsx` |
| The formulas of a workbook read from ODS are written as the oracle saves them. | `ods_formulas_are_written_to_xlsx_as_the_oracle_writes_them` in `sheetrs-xlsx` |
| Numbers are stored with 15 significant digits taken from the shortest decimal that reads back as the number, rounded half up at the sixteenth digit; in full from `1E-4` up to `1E+17` (the 16 integer digits of a number from `1E+15` are not rounded), and as `1.5E+017` or `1E-005` outside. | `numbers_are_stored_as_the_oracle_stores_them` in `sheetrs-xlsx` |
| The `<cols>` and the attributes of the rows that the writer writes for a workbook of any origin load with the hidden rows and columns and the sizes that the oracle has. | `hidden_lines_after_operations_are_those_of_the_oracle` and `line_sizes_after_operations_are_those_of_the_oracle` in `sheetrs-ops` (oracle) |
| A row hidden by hand and a filtered row are written as `hidden="1"`; the oracle loads the hidden rows inside the `ref` of the `<autoFilter>` of a package that has one as filtered and the others as hidden by hand (see [row and column attributes](../../model/lines.md)). | `the_filtered_rows_of_written_files_are_as_the_oracle_reads_them` and `filtered_package_written_after_operations` in `sheetrs-ops` (oracle) |
| `LibreOffice` loads what the writer produces as the reader reads it: numbers, text with escapes and control characters, booleans, errors and formulas. | `the_oracle_loads_the_workbooks_the_writer_writes` in `sheetrs-xlsx` |
| The error of a reference that a formula holds with the name of a sheet (`S1!#REF!+1`) is written as `#REF!` without it, as `LibreOffice` writes it, and the `#ref!` of a name that is not found stays as it is. | `reference_errors_are_read_as_libreoffice_reads_them`, `reference_errors_are_written_as_libreoffice_writes_them` in `sheetrs-xlsx` |
| A cached error that only `LibreOffice` has a code for is written as it writes it: the add-in that is not found (`#ADDIN?`) as `#NAME?`; the codes 517, 518, 523, 533, 536 and 539 as `#N/A`; the others (502, 504, 511, 522, `#SPILL!`) as `#VALUE!`. | `error_codes_written_as_libreoffice` in `sheetrs-xlsx` (oracle) |
| The parts of the sheets are named as the oracle saves them: `xl/worksheets/sheet1.xml` for the first tab, `sheet2.xml` for the second and so on, whatever the package had and wherever a sheet was added or deleted; the part of the relationships of a sheet, the entries of the relationships of the workbook and those of the content types follow the part. The oracle also numbers `sheetId` and the relationships of the sheets again (`rId3` onward after the theme and the styles); the writer keeps them, which no reader sees. A sheet whose part is outside `xl/worksheets` keeps its name, because the targets of its relationships are relative to its folder. | `the_sheets_take_the_parts_by_their_place_whichever_the_package_had`, `the_relationships_of_a_sheet_that_is_gone_go_with_it`, `the_content_types_list_one_part_for_each_sheet`, `the_workbook_relationships_point_at_the_parts_by_place`, `the_sheets_that_remain_are_read_back_in_their_place`, `an_added_sheet_is_listed_in_its_place_with_a_new_sheet_id`, `the_relationship_of_a_sheet_that_moves_names_its_new_part`, `the_relationship_of_an_added_sheet_names_the_part_of_its_place`, `the_content_type_of_a_sheet_that_moves_names_its_new_part`, `the_content_type_of_an_added_sheet_names_the_part_of_its_place`, `an_added_sheet_has_no_values`, `the_sheet_that_moves_keeps_its_parts`, `an_added_sheet_is_read_back_in_its_place` and `the_part_of_a_sheet_follows_it_when_one_is_added_before`, `the_relationships_of_a_sheet_follow_its_part`, `the_old_part_name_of_a_sheet_that_moved_has_no_relationships`, `the_workbook_relationship_of_the_first_sheet_names_its_new_part`, `the_workbook_relationship_of_the_second_sheet_names_its_new_part` in `sheetrs-xlsx` |
| A range whose two corners are the same cell with the same `$` is written as the cell, in a formula (`SUM(A1:A1)` and `SUM(a1:A1)` as `SUM(A1)`, `SUM(S1!A1:A1)` as `SUM('S1'!A1)`, `A1:A1,A2:A2` as `A1,A2`) and in a name, whatever the formula is (`ROWS`, `OFFSET`), as the oracle saves an XLSX it loaded; a range whose corners differ only in a `$` (`$A$1:A1`), whole columns and rows (`A:A`, `1:1`) and a text that holds the letters (`"A1:A1"`) stay. The expression of every name is written by the printer, with the names of sheets in quotes, as the oracle writes them. | `one_cell_ranges_saved_as_cells` in `sheetrs-xlsx` (oracle); `saved_formulas_write_one_cell_ranges_as_cells` and `saved_names_quote_sheets_and_write_one_cell_ranges_as_cells` in `sheetrs-formula` |

The package that the writer builds for a workbook that was not read from XLSX (built in memory or read from ODS or CSV) has Calibri 11 as its default font, whose digit is 111 twips, the same as Arial 10, the default font of a workbook of `LibreOffice`; the widths that go through the writer are the ones `LibreOffice` reads back to the hundredth of a millimeter and writes with the same text (see [row and column attributes](../../model/lines.md)).

The attributes of a row are written again from the model in this order: `ht`, `customHeight`, `hidden`, then the rest as it was read; they are no longer copied byte for byte.

What the writer keeps from the package a workbook was read from is in [opaque content](../../model/opaque.md).
| The data validations of a sheet that has no part in the package (read from ODS, or added) are written from the model as a `<dataValidations>` with the formulas in the grammar of XLSX; a sheet with a part writes its text as it was read, which holds them. See [validation](../../model/validation.md). | `ods_validations_written_to_xlsx` and `validations_survive_writing_the_package` in `sheetrs-xlsx` |

## Deliberate differences

| Difference | Why |
| --- | --- |
| The oracle writes every formula with its own printer, so a sheet name is always in quotes (`'S1'!A1`); the writer writes the text of a formula of a workbook in the grammar of XLSX as the workbook holds it and prints again only the formulas that have a range of one cell or a reference error after a sheet name, so a formula that no operation changed keeps `S1!A1`. The values and what the office reads are the same. | Printing every formula means reading every formula of the workbook when it is written; the readers of the flow already read most of them twice (see [performance](../../performance.md)), and a text that loads the same has no value for the cost. |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| The fonts, fills and borders of a workbook that was not read from an XLSX package are not written: the styles part has the number formats of the model (see [number formats](styles.md)) on the one font, fill and border of the minimal style. | XLSX writer (0.5.0) | the model of fonts, fills and borders | The model holds no fonts, fills or borders; they only travel as opaque content. |
