# ODS data for the linter

How `sheetrs-ods` reads the data of [the linter](../../model/lint-data.md). Every row was compared
with the office loading the same document (`lint_data_read_as_the_oracle`, oracle) and holds in
the tests that run without it.

## Observations

| Behaviour | Test |
| --- | --- |
| The calculation is manual when the configuration item `AutoCalculate` of `settings.xml` is `false`, and `LinkUpdateMode` (0 never, 1 on request, 2 always, else the setting of the program) is kept as the file says it. The items count only inside the item set whose `config:name` is the qualified name `configuration-settings` in the namespace `http://openoffice.org/2004/office`: the office ignores `ooo:configuration-settings` when the prefix `ooo` is not declared, and reads it under another prefix bound to that namespace. A document without `settings.xml` is automatic. | `settings_of_the_configuration` and `table_without_settings_parts` in `sheetrs-ods` |
| The creation date is the `meta:creation-date` of `meta.xml`, read as an ISO 8601 date: a date with an offset is moved to UTC, a date without time is at midnight, another text gives none. | `creation_date_of_the_metadata` in `sheetrs-ods` |
| A table is protected when `table:protected` is `true`. | `table_and_cell_protection` in `sheetrs-ods` |
| The protection of a cell style is `style:cell-protect` of its `style:table-cell-properties`, a list of `protected` (locked), `formula-hidden` and `hidden-and-protected` (both), or `none` (neither); a cell without a style is locked. | `table_and_cell_protection` in `sheetrs-ods` |
| A cell with `table:number-columns-spanned` or `table:number-rows-spanned` greater than 1 is the first cell of a merged area of that size; in a row with `table:number-rows-repeated` only the first copy is merged. | `spanned_cells_are_merged_areas` and `spans_of_a_repeated_row_merge_once` in `sheetrs-ods` |
| The `calcext:conditional-formats` of a table give one format per `calcext:conditional-format`, with the areas of `calcext:target-range-address`; a format without entries stays. Each `calcext:condition` is an entry by its `calcext:value`: `between(a,b)`, `not-between(a,b)`, `formula-is(f)`, `top-elements`, `bottom-elements`, `top-percent`, `bottom-percent`, `begins-with`, `ends-with`, `contains-text`, `not-contains-text` with their argument, `duplicate`, `unique`, `above-average`, `below-average`, `above-equal-average`, `below-equal-average`, `is-error`, `is-no-error`, and a comparison (`=`, `!=`, `<`, `>`, `<=`, `>=`) before the formula; any other value is an equality without a formula, as the office loads it. `calcext:color-scale`, `calcext:data-bar`, `calcext:icon-set` and `calcext:date-is` are entries of their kind. | `conditional_formats_of_the_office` in `sheetrs-ods`, `conditions_of_the_office` in `conditional.rs` |
| The color of the text of a cell style is the `fo:color` of its `style:text-properties`, the automatic one when `style:use-window-font-color` is `true` (whatever `fo:color` says), and its background the `fo:background-color` of its `style:table-cell-properties`, none when it is `transparent`; a color that is not `#` and six hexadecimal digits (`red`) says nothing. A style that does not say a color takes it from the style that `style:parent-style-name` names, and so on, and last from the style `Default` (also for a parent that does not exist), whose colors are also those of a cell without a style; the default style of cells (`style:default-style`) gives none. | `lint_data_read_as_the_oracle` (oracle) and `colors_of_the_cell_styles` in `sheetrs-ods` |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| The conditional styles of ODF (`style:map` of a cell style), which the office writes beside `calcext:conditional-formats` and which a document of another producer may hold alone, are not read. | M1 model | a document with only `style:map` | The office writes both forms and the reader takes the `calcext` one; what the office reads from a document with only `style:map` was not measured. |
| A cell style that does not say its protection takes the one of its parent style, as the number format does; the office was not compared on it. | M1 model | — | The documents that the office writes say the protection in every automatic style that has one. |
| A cell with `table:number-columns-repeated` and a span merges only its first copy. | M1 model | — | The office writes no such cell; not measured. |
| A `fo:background-color` of three digits (`#abc`) says nothing to the reader; the office gives such a style a white background when no style it extends says one, and the background of the parent when one does. | M1 model | — | The office never writes the short form; one probe showed it, without a rule for other values. |
| The style `Default` gives a cell without a style its colors, and the reader leaves its number format and protection to such a cell as `General`, locked with the formula shown. | M1 model | — | Only the colors of `Default` were compared with the office; the documents of the office name `Default` without a number format or protection. |
