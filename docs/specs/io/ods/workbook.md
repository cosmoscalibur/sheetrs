# ODS workbook and tables

## Observations

| Behaviour | Test |
| --- | --- |
| Serial numbers count days from the `table:date-value` of `table:null-date`, any valid date; text that is not a date leaves the zero at 1899-12-30. | `dates_follow_the_null_date_as_the_oracle_reads_them` in `sheetrs-ods` |
| A table is hidden when the first table style of its name has `table:display` exactly `false` in its table properties; any other value, a missing style and a style of another family leave it visible. No table is shown for being the one the document opens on while another table is shown. | `hidden_tables_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| A document that is cut short, has end tags that do not match, has content after the root element or an undefined entity cannot be loaded; whitespace after the root is fine. | `malformed_documents_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| `LibreOffice` names a table that it cannot use as it names a sheet of XLSX with one difference (`sheet_names_observations.tsv`, `ods_` cases): a name with one of `[ ] * ? : / \`, an apostrophe at either end or no characters becomes `Sheet` and the number of the tables there are plus one, up to the first that is free (`a/b` is `Sheet1`; `a/b`, `a/b` is `Sheet1`, `Sheet2`), and a name that is taken, in any case, gets `_2`, `_3`... after it. The reader names the tables so. | `sheet_names_are_adjusted_as_the_office_adjusts_them` in `sheetrs-io` |
| The sheet the workbook opens on is the shown table that the `ActiveTable` of the view settings of `settings.xml` names; otherwise (no `settings.xml`, an `ActiveTable` of a hidden table or of no table) it is the first shown table. When every table is hidden the first one is opened on and shown. | `active_sheet_is_written_and_read` in `sheetrs-ods`, `the_oracle_gives_the_update_of_links_of_its_settings_after_a_load`, `the_calculation_settings_are_read_as_the_oracle_reads_them` and `the_lint_data_of_the_cases_is_read_as_the_oracle_reads_it` (oracle) and `the_table_opened_on_is_the_first_shown_one` and `the_tables_shown_are_the_ones_not_hidden_or_the_first_when_all_are_hidden` in `sheetrs-ods` |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| A table name of more than 31 characters stays in both formats; names of tables that `LibreOffice` renames when a formula refers to them are not rewritten (the defined names and formulas keep the name of the file). | ODS reader (0.5.0) | cases of comparison with the oracle | Not measured. |
| A package read with a `settings.xml` that does not bind the prefix `config` is written without the active sheet, so it opens on the first shown table. | ODS writer (0.5.0) | — | The oracle never writes such a part, and the writer keeps the part it cannot rewrite. |
| A `table:database-range` with a name of its own is a table of its sheet: its columns are called what the cells of its first row hold, also when `table:contains-header` is `false`, and `calcext:contains-footer` gives it a row of totals. A changed workbook writes its tables as database ranges; the buttons and conditions of a filter over such a range are not kept then. | `a_table_comes_back_with_the_columns_that_its_first_row_names` in `sheetrs-ods` |
