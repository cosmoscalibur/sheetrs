# XLSX data for the linter

How `sheetrs-xlsx` reads the data of [the linter](../../model/lint-data.md). Every row was compared
with the office loading the same package (`lint_data_read_as_the_oracle`, oracle) and holds in
the tests that run without it.

## Observations

| Behaviour | Test |
| --- | --- |
| `calcMode` of `calcPr` is `auto` (automatic), `autoNoTable` (automatic but data tables, which the office calculates automatically) or anything else, `manual`, `MANUAL` or an unknown word, which the office calculates by hand; a workbook without it is automatic. The mode is written back in the `calcPr` that the writer builds. | `calculation_mode_of_calc_pr` and `calculation_mode_written_back` in `sheetrs-xlsx` |
| `updateLinks` of `workbookPr` is kept as the file says it (`never`, `always`, `userSet` as on request, anything else or nothing as the setting of the program); the office ignores it (see the deliberate difference of [the model page](../../model/lint-data.md)). | `update_of_links_as_the_file_says` in `sheetrs-xlsx` |
| The creation date is the `dcterms:created` of `docProps/core.xml`, read as an ISO 8601 date: `Z`, an offset (moved to UTC), fractional seconds (dropped) and a date without time; another text, an empty element or no part give none. | `creation_date_in_utc` in `sheetrs-xlsx` |
| A sheet is protected when its `sheetProtection` has `sheet` on (`1`, `true`); `0`, no `sheet` attribute or no element leave it unprotected, and a password does not change it. | `sheet_and_cell_protection` in `sheetrs-xlsx` |
| The protection of a cell style is the `protection` child of its `xf` in `cellXfs`: `locked` and `hidden` (the formula), whatever `applyProtection` says (`0` or missing); an attribute or a child that is missing keeps the default (locked, formula shown), and the protection of the `cellStyleXfs` entry that `xfId` names is not taken. | `sheet_and_cell_protection` in `sheetrs-xlsx` |
| Each `mergeCell` of `mergeCells` is a merged area; a reference of one cell, one that is not a reference and one that overlaps an earlier area are dropped. | `merged_areas_keep_the_first_of_overlapping_ones` in `sheetrs-xlsx` |
| Each `conditionalFormatting` is a format, two with the same `sqref` included, with the areas of `sqref` (none when it has no `sqref`) and one entry per `cfRule` that the office loads: `cellIs` with its operator (a rule without a known operator is dropped) and its `formula` children, the second only for `between` and `notBetween`; `expression`, `containsBlanks` and `notContainsBlanks` as an expression with their formula; `top10` with `rank` as the formula and `bottom` and `percent`; `aboveAverage` with `aboveAverage` (on when missing) and `equalAverage`; `duplicateValues`, `uniqueValues`, `containsErrors`, `notContainsErrors`; `containsText`, `notContainsText`, `beginsWith` and `endsWith` with the `text` between quotes as the formula; `colorScale`, `dataBar`, `iconSet` and `timePeriod` (a test of dates). A rule of another type is dropped, and a format with no rule left is dropped. | `conditional_formats_as_the_office_loads_them` in `sheetrs-xlsx` |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| The conditional formats of `extLst` (`x14:conditionalFormatting`, which Excel writes for rules that refer to other sheets and for the extension of data bars) are not read. | M1 model | a package from Excel with them | No producer the project has writes them, and the office reads part of them; measuring it needs such a file. |
| The core properties are read at `docProps/core.xml`, not where the relationship of the package says. | M1 model | — | Every package that the office and Excel write has them there. |
