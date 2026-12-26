# ODS external links

## Observations

| Behaviour | Test |
| --- | --- |
| In a kept table a cell without a value nor text is empty, whatever its type, and so is an empty text, which is how `LibreOffice` writes an error; a boolean is the number 0 or 1. | `a_cell_of_a_kept_table_without_a_value_nor_text_is_empty`, `a_cell_of_a_kept_table_with_a_value_or_text_keeps_it` in `sheetrs-ods` |
| The office shows a formula with the addresses of the documents it reads as the file writes them, so the documents of a formula are its quoted addresses before `#`, each once. | `the_oracle_gives_the_update_of_links_of_its_settings_after_a_load`, `the_calculation_settings_are_read_as_the_oracle_reads_them` and `the_lint_data_of_the_cases_is_read_as_the_oracle_reads_it` (oracle) and `the_links_of_a_document_are_listed_by_address`, `a_formula_names_the_links_it_reads_by_address`, `a_text_that_looks_like_a_link_is_not_one` in `sheetrs-ods` |
| A document is referred to by a formula that holds a quoted address followed by `#` (`['file:///tmp/a.ods'#$Sheet1.A1]`), in the grammars the tests use (`of:`, `oooc:` and none) and outside the text of the formula; the address is read with its doubled quotes as one. A quoted name without `#`, an address inside a text and a link of the table (`table:table-source`) refer to none. A document that several formulas name counts once. | `external_links_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| The office keeps the cells of another document in a hidden table named `'file:///a.ods'#Sheet` with a `table:table-source`. The reader reads it as what the workbook keeps of that document, not as a sheet, and the writer writes one for each kept sheet, also for a workbook read from XLSX, whose references are written by the address of the document. | `a_table_that_keeps_another_document_is_no_sheet` and `a_reference_by_address_reads_the_table_that_keeps_it` in `sheetrs-ods` |

## Open defects

None known.
