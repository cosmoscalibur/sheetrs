# Data for the linter

What the model reads, besides cells and formulas, so that the rules of the linter (see
[sources](../lint/sources.md)) can check a workbook. Everything here is read from the file and is
not changed by the operations; the oracle is the office loading the same file
(`crates/sheetrs-testkit/oracle/dump_lint_data.py`, compared by `sheetrs_testkit::lint_data`). How each format
stores it is in [XLSX](../io/xlsx/lint-data.md) and [ODS](../io/ods/lint-data.md).

| Data | API | Format pages |
| --- | --- | --- |
| Conditional formats of a sheet: rectangles and entries, each a condition (operator and formulas), a scale of colors, bars, icons or a test of dates | `SheetView::conditional_formats`, `ConditionalFormat`, `ConditionalEntry`, `ConditionOperator` | both |
| Data validations of a sheet: rectangles, kind, operator and limits, which a value can be tested against | `SheetView::validations`, `Validation::covers` (see [validation](validation.md)) | both |
| Merged areas of a sheet | `SheetView::merged_areas` | both |
| Used area of a sheet, as the office has it | `SheetView::used_area`; `SheetView::extent` also counts cells with only a style | none |
| Protection of a sheet, and lock and hidden formula of a cell | `SheetView::is_protected`, `Workbook::protection_of`, `CellProtection` (part of `CellStyle`, `Workbook::cell_styles`) | both |
| Calculation mode, iteration, update of links | `Settings::calculation` (`CalculationMode`), `Settings::iteration` (see [settings](settings.md)), `Settings::link_update` (`LinkUpdate`) | both |
| Creation date, size in bytes and extension of the file | `Workbook::file_properties`, `FileProperties` | both |
| Documents linked to, and which of them a formula or a name reads | `Workbook::external_links` (see [inventory](inventory.md)), `Workbook::external_links_in` on the text of a formula or the expression of a name, `Workbook::external_link_numbered` | [XLSX](../io/xlsx/external-links.md), [ODS](../io/ods/external-links.md) |
| Macro modules and their code (its lines are those of the text) | `Workbook::macro_modules`; `Workbook::macro_code` (as the office gives it, which the dump of the oracle compares) and `Workbook::macro_stored_code` (as stored, which the checks of VBA read) (see [inventory](inventory.md)) | [XLSX](../io/xlsx/macros.md), [ODS](../io/ods/macros.md) |
| Number format of a cell, and whether it is a date | `Workbook::number_format_of`, and `number_format_kind` of `sheetrs-io` on its code | [XLSX](../io/xlsx/styles.md), [ODS](../io/ods/styles.md) |
| Color of the text and of the background of a cell, to tell a value that cannot be seen | `Workbook::font_color_of`, `Workbook::background_of` (`Rgb`, part of `CellStyle`; `None` is the automatic color and a transparent background), `Workbook::default_cell_style` | both |

## Behaviour of the model

| Behaviour | Test |
| --- | --- |
| The office keeps the first of two merged areas that overlap and drops the second, and drops an area of one cell; `SheetBuilder::add_merged_area` does the same, so that no two areas of `SheetView::merged_areas` overlap, checking each area against the ones of the same bands of rows (100 000 areas are added in a test). Merged areas do not count for the used area. | `merged_areas_keep_the_first_of_overlapping_ones` and `lint_data_is_read_as_the_oracle_reads_it` in `sheetrs-xlsx`, `an_area_that_overlaps_an_earlier_one_is_refused`, `an_area_of_one_cell_is_refused`, `an_area_that_crosses_several_bands_of_the_index_meets_one_far_below_its_first_row`, `an_area_over_many_distant_ones_is_refused` and `an_area_beside_many_distant_ones_stays` in `sheetrs-core` |
| The used area is the smallest rectangle of the cells with a value or a formula: a cell with only a style, the declared `<dimension>` of XLSX and the merged areas do not count. `used_area` is `None` for a sheet without such a cell. | `used_area_leaves_out_cells_with_only_a_style` in `sheetrs-xlsx` and `sheetrs-ods` |
| A cell without a style, or whose style says nothing of protection, is locked with its formula shown (`CellProtection::default`). A style of a cell, else of its row, else of its column gives the protection, as for the number format. | `sheet_protection_is_read` and `a_cell_with_the_default_style_is_locked_and_shows_its_formula`, `a_cell_unlocked_and_hidden_is_read_as_such`, `a_cell_unlocked_with_its_formula_shown_is_read_as_such`, `a_cell_locked_and_hidden_is_read_as_such`, `a_cell_past_the_used_area_is_locked_and_shows_its_formula` in `sheetrs-xlsx`, `a_protected_table_is_read_as_protected`, `a_table_without_protection_is_read_as_unprotected`, `a_cell_unlocked_with_its_formula_shown_is_read`, `a_cell_unlocked_and_hidden_is_read`, `a_cell_locked_and_hidden_is_read`, `a_cell_of_the_fourth_column_locked_and_hidden_is_read`, `a_cell_locked_with_its_formula_shown_is_read`, `a_cell_of_the_sixth_column_locked_with_its_formula_shown_is_read` in `sheetrs-ods` |
| Two cell styles with the same number format and different protection are two styles: `Workbook::style_for` finds a style by its whole value. | `a_protected_table_is_read_as_protected`, `a_table_without_protection_is_read_as_unprotected`, `a_cell_unlocked_with_its_formula_shown_is_read`, `a_cell_unlocked_and_hidden_is_read`, `a_cell_locked_and_hidden_is_read`, `a_cell_of_the_fourth_column_locked_and_hidden_is_read`, `a_cell_locked_with_its_formula_shown_is_read`, `a_cell_of_the_sixth_column_locked_with_its_formula_shown_is_read` in `sheetrs-ods` |
| `Workbook::external_links_in` gives the places in `Workbook::external_links` of the documents that a text reads, each once in the order of its first reference, as the formula of the office names them: in a workbook of XLSX by the number of the link (`[3]`, `'[3]My Sheet'`), which `Workbook::external_link_numbered` maps to the document its link names, so that two links to one document are one place; in the other grammars by the quoted address before `#`. A number that no link names is no document in the formula (the office keeps `[5]sheet1!a1` as a name it does not know), though the office lists the number as a document. | `formulas_name_their_documents_as_the_office` (oracle) and `formulas_name_documents_by_their_link` in `sheetrs-xlsx`, `the_oracle_gives_the_update_of_links_of_its_settings_after_a_load`, `the_calculation_settings_are_read_as_the_oracle_reads_them` and `the_lint_data_of_the_cases_is_read_as_the_oracle_reads_it` (oracle) and `the_links_of_a_document_are_listed_by_address`, `a_formula_names_the_links_it_reads_by_address`, `a_text_that_looks_like_a_link_is_not_one` in `sheetrs-ods` |
| A color is the `0xRRGGBB` that the office gives as `CharColor` and `CellBackColor`; the automatic color of a text (`CharColor` -1) is `None`, and so is a background that `IsCellBackgroundTransparent` says is transparent, whatever color `CellBackColor` keeps then. A cell, row and column without a style have the colors of `Workbook::default_cell_style`, as for the number format. | `colors_read_as_the_oracle` in `sheetrs-xlsx`, `lint_data_is_read_as_the_oracle_reads_it` in `sheetrs-ods` (oracle) |
| The formulas of a conditional entry are bodies, without `=` or `of:=`, in the grammar of the workbook, as the formulas of a validation, relative to the first cell of the areas (in ODS the `calcext:base-cell-address`, which the office writes as that cell and the reader does not read); an operator without a second formula leaves it empty (the API of the office gives `0` for it). | `conditional_formats_keep_the_rules_the_office_loads`, `a_conditional_format_reads_its_areas`, `a_conditional_format_without_areas_has_none`, `a_cell_is_rule_reads_its_operator_and_operands`, `a_color_scale_rule_is_a_color_scale_entry`, `a_contains_text_rule_is_a_contains_condition` and `a_time_period_rule_is_a_date_entry` in `sheetrs-xlsx`, `conditional_formats_keep_the_entries_that_the_office_writes`, `a_conditional_format_reads_its_areas`, `an_expression_condition_reads_its_formula`, `a_date_condition_is_a_date_entry` in `sheetrs-ods` |
| The creation date is a serial number of the 1900 date system, to the second as the office gives it: a date with an offset is moved to UTC, one without an offset is taken as written (the office writes `meta:creation-date` without one), a date without a time is at midnight, text that is not a date is no date. | `the_creation_date_is_read_in_utc` in `sheetrs-xlsx`, `the_creation_date_is_read_from_the_metadata` in `sheetrs-ods` |
| The readers give the size of the stream they read; the extension is set by whoever opens a file by its name (`read_workbook_path` and `read_book_file` of `sheetrs-cli`, which also set the size). | `size_is_the_length_of_the_stream` in `sheetrs-xlsx` and `sheetrs-ods` |

## Cost

Reading this data adds one pass over the XML after the cells of each XLSX worksheet, the core properties, and in
ODS `settings.xml` and `meta.xml`; the used area is computed when it is asked for. Interleaved A/B of
`bench_production` (6 rounds, the commit before against the one that read the data, before the code of the
macro modules), median time and median peak of the read phase and of the whole flow:

| Book | Read before | Read after | Flow before | Flow after |
| --- | --- | --- | --- | --- |
| PT2026 | 1315 ms, 140.7 MiB | 1315 ms, 140.9 MiB | 9604 ms, 343.7 MiB | 9623 ms, 342.8 MiB |
| TC2025 | 1782 ms, 202.5 MiB | 1794 ms, 202.3 MiB | 13022 ms, 461.0 MiB | 13009 ms, 458.4 MiB |
| A user book | 653 ms, 67.8 MiB | 652 ms, 68.2 MiB | 2426 ms, 127.9 MiB | 2406 ms, 128.1 MiB |

Every difference is inside the spread of the runs of one build (up to 15 MiB of peak and 1 % of time); the books
of production hold no macro project, so the code of the modules does not change these figures.

The colors of the cell styles (the fonts, fills and theme of XLSX, the cell styles of ODS) and the map of the numbers of
the external links add a pass over the rest of the styles part and a read of the theme part. Interleaved A/B of
`open_save` (6 rounds, the commit before the colors against the one after the links and the active table of ODS),
median time and median peak of each phase:

| Book | Read before | Read after | Write XLSX before | Write XLSX after | Write ODS before | Write ODS after |
| --- | --- | --- | --- | --- | --- | --- |
| PT2026 | 2558 ms, 129.3 MiB | 2550 ms, 129.7 MiB | 2129 ms, 113.5 MiB | 2136 ms, 113.1 MiB | 4613 ms, 113.5 MiB | 4559 ms, 113.3 MiB |
| TC2025 | 3463 ms, 186.5 MiB | 3450 ms, 185.1 MiB | 2654 ms, 187.7 MiB | 2688 ms, 188.4 MiB | 6618 ms, 161.5 MiB | 6527 ms, 160.7 MiB |

Every difference of the medians (at most 1.4 % of time and 1.4 MiB of peak) is inside the spread of the runs of one build (up to 6.9 % of time and 5.5 MiB of peak).

## Deliberate differences

| Difference | Reason |
| --- | --- |
| `Settings::link_update` is what the file says, where the API of the office gives `GLOBAL_SETTING` (3) after loading any file: an XLSX with `updateLinks` `never`, `always` or `userSet`, and an ODS that the office itself saved with `LinkUpdateMode` 0, 1 or 2, all load as 3. | The check of PerfectXL is about the setting that the file carries for the program that opens it (Excel applies `updateLinks`); the office keeps the value it reads only in a place the API does not show (it writes it back when it saves). |
| `CalculationMode::AutomaticExceptTables` is kept apart from `Automatic`; the office calculates both automatically. | XLSX tells them apart and the linter may report the difference; the engine calculates when asked whatever the mode. |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| The writers write the conditional formats and the passwords, allowed actions and protected ranges of protected sheets only as the text of the package they were read from: a workbook written in the other format, or built without a package, loses them. | XLSX and ODS writers (0.5.0) | the writers of each kind | The exposure for the linter is read only; writing each kind is the work of the writers on the opaque content. |
| The areas of the conditional formats and validations of the model do not follow a cut and paste, and their formulas do not follow the cells that a cut moves (see [opaque content](opaque.md)). | operations | the references of those objects in the model | Same as validations. |
| The colors that a conditional format gives a cell (the style of an entry) are not in the model, so a value hidden by a format that applies the color of its background is not told apart. | model (0.5.0) | the differential styles of XLSX and the styles that `calcext:apply-style-name` names | The entries keep their conditions; their styles are the next part of the conditional formats. |
| The pivot tables and the charts are not in the model, nor the documents that their data comes from. | model (0.5.0) | the model of pivot tables and charts | They travel as opaque parts of the package; the linter reads formulas and names. |
