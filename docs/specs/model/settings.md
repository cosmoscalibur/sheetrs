# Settings of the calculation

A document carries settings that the calculation reads, and one that it only keeps (precision as shown, see the
open defects). They are read from the document, written back, and layered: an explicit parameter (`Workbook::set_overrides`) wins over the settings of the document
(`Workbook::settings`), which win over the defaults of the system that read it (`Settings::default`, `Settings::ods_absent`,
`Settings::xlsx_absent`). `Workbook::config` is the result that the calculation reads, and it includes the locale: `Settings::layered`
applies `Overrides::locale` as it applies the other parameters.

Every row cites the test that holds it; the observations are those of the oracle, in
`crates/sheetrs-testkit/data` (`settings_load_*`, `config_*`, `iteration_*`).

## What the formats say

| Behaviour | Test |
| --- | --- |
| An ODS reads `table:case-sensitive`, `table:precision-as-shown`, `table:search-criteria-must-apply-to-whole-cell`, `table:use-wildcards`, `table:use-regular-expressions` and the `table:iteration` of `table:calculation-settings`; what it leaves out is case sensitive, whole cell, no precision as shown, no iteration of 100 steps and a change of 0.001. | `settings_read` in `sheetrs-ods` |
| The steps and the change of an iteration are read from the text as `LibreOffice` reads it, in both formats: leading spaces, a sign and the digits (or the number) that come first, 0 when there are none; the steps are kept in sixteen bits, so `65536` is 0, `70000` is 4464, `-5` is 65531 and a number that does not fit 32 bits is 0, and `Iteration::steps` is a `u16`; the change is `INF`, `-INF` or `NaN` (written so, without a sign for `NaN`), a number out of range is infinite or 0, and an `Iteration` equals another with the same bits. A count of `4294967295` therefore does not make a loop run for ever. | `settings_read` in `sheetrs-ods` and `sheetrs-xlsx`, `steps_text_wraps_sixteen_bits` and `change_text_reads_number_prefix` in `sheetrs-core` |
| In an ODS the patterns are wildcards when `table:use-wildcards` is true, and otherwise regular expressions unless `table:use-regular-expressions` is false, which is plain text: a document that says nothing has regular expressions. | `settings_read` in `sheetrs-ods` |
| An ODS written from the model holds the three modes of the patterns explicitly and keeps `table:automatic-find-labels` and `table:null-year` as it read them, with the characters of markup in the values written as entities; a workbook read from an ODS package whose settings changed has its `content.xml` written again, since the settings are part of what `Workbook::fingerprint` tells apart. | `settings_written` and `opaque_attribute_with_markup_written_back` in `sheetrs-ods` |
| An XLSX reads `iterate`, `iterateCount`, `iterateDelta` and `fullPrecision` of `calcPr`; the other attributes of `calcPr` are kept as they are. An XLSX is read without regard to case, with wildcards and whole cells whatever it says: it has no field for them, so the writer cannot keep them. | `settings_read`, `settings_written` in `sheetrs-xlsx` |
| An XLSX without `calcPr` iterates with a change of 0.001; a `calcPr` that says nothing has one of 0.0001. | `settings_read` in `sheetrs-xlsx` |
| When the settings changed, the `calcPr` of the package is replaced as a whole, self-closed or with its end tag, and the XML around it stays; the values of its other attributes are kept and written with the characters of markup as entities. | `calc_with_end_tag_replaced_alone` and `calc_attribute_with_markup_written_back` in `sheetrs-xlsx` |
| The null date is the date system of the workbook (`date1904` in XLSX, `table:null-date` in ODS). | `settings_read` in `sheetrs-ods` and `sheetrs-xlsx` |

## What the settings change

| Behaviour | Test |
| --- | --- |
| Case sensitivity changes the operators of comparison (`=`, `<>`, `<`, `>`) and what is built on them in an array (`SUMPRODUCT(--(A1:A5="a"))`), and nothing else: criteria, `MATCH`, `VLOOKUP`, `HLOOKUP`, `XMATCH`, `XLOOKUP`, `SEARCH` and `COUNTIF` never mind case. A lower case letter orders before its capital when case counts. | `settings_calculate` in `sheetrs-formula` |
| The whole-cell setting and the search mode (wildcards, regular expression, plain text) change `COUNTIF` and its relatives, the functions of a database, `MATCH`, `VLOOKUP` and `HLOOKUP` (`=` and `<>` of a criterion included). `XMATCH` and `XLOOKUP` take wildcards only with their mode `2`, whatever the settings say. | `settings_calculate` in `sheetrs-formula` |
| `SEARCH` takes its pattern as the search mode says and matches a part of the text whatever the whole-cell setting says; in a regular expression a match of nothing is not found. In a criterion a regular expression that matches nothing, as `3*` does in `1`, does not pick the cell. | `settings_calculate` in `sheetrs-formula` |
| A formula that reads itself is `Err:522`; with iteration on it is calculated again and again from 0 until the change of each formula of the loop is at most the minimum, with at least three calculations, and is `Err:523` after the steps (one calculation more than the steps). A minimum that is negative or `NaN` is never reached, so the loop runs every step and is `Err:523`; an infinite one stops it at the third calculation. The formulas of a loop are calculated in the order of the sheet. | `circular_formulas_iterate` and `most_steps_with_no_change_end` in `sheetrs-calc` |
| `LibreOffice` takes a language without a region as the region it uses for it (`es` is `es_ES`, `en` is `en_US`), an empty tag and an unknown one as `en_US`; a parameter of locale is applied by `Settings::layered` like the other parameters. | `locale_without_region_default_region` and `layered_applies_locale_parameter` in `sheetrs-core` |
| Letters that differ in case are one for a criterion and for a search, but not the same ones: a criterion with no wildcard character compares `ς`, `σ` and `Σ`, and `i`, `I` and `ı`, as equal and keeps `ß`, `İ` and the Kelvin, Ohm and Angstrom signs apart; a pattern with wildcards and `SEARCH` spell `ß` as `ss`, keep `ı` and `İ`, and let `?` stand for one letter of that spelling, reporting the position of the character the match starts in. A pattern of any number of `*` is matched in time proportional to the lengths of the pattern and of the text. | `case_folding_calculate`, `many_stars_long_text_bounded` and `many_stars_match_found` in `sheetrs-formula` |

## Options that are kept and change nothing that is calculated

`LookUpLabels` (`table:automatic-find-labels`), the two-digit year of `table:null-year`, `StandardDecimals`, the
`calcId` and `fullCalcOnLoad` of XLSX, and the other attributes of `calcPr` are read and written back as they are.

The calculation mode (`Settings::calculation`) and the update of links (`Settings::link_update`) are read into the
settings for the linter and change nothing that is calculated: the engine calculates when it is asked and never opens a
linked document. How each format says them is in [data for the linter](lint-data.md).

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| A loop of two or more formulas whose change is under the minimum from the first calculation (a minimum of 1000 on `=H2` and `=H1+1`) takes more calculations in the oracle than the rule above gives, in a number that grows with the formulas of the loop (the cases `k1` to `k13` of the probe, 3 formulas stop after the fifth round). | M2 formula engine | calculation settings of the model | The rule of the oracle is that of its recursion over the cells being calculated, which the evaluator does not have; loops with a change that is not coarse do match. |
| A hard recalculation (`calculateAll`) starts an iteration from the values of the last one, where a load starts from 0; only the load is calculated. | M2 formula engine | calculation settings of the model | Needs the cached values of the loop as the start of the iteration. |
| Precision as shown (`CalcAsShown`) is read and written but not applied. | M2 formula engine | calculation settings of the model | A cell is rounded to the places of its number format, which the model keeps as opaque styles of the file. |
| `table:automatic-find-labels` is read and written but a formula does not find a label as a name. | M2 formula engine | calculation settings of the model | Labels of rows and columns are not in the model. |
| The regular expressions are those of the `regex` crate, without backreferences and look-around, where the oracle uses those of ICU. | M2 formula engine | calculation settings of the model | A pattern that uses them is a text that matches nothing. |
