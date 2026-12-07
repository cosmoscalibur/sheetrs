# Settings of the calculation

A document carries settings that the calculation reads. They are read from the document, written back, and layered: an explicit parameter (`Workbook::set_overrides`) wins over the settings of the document
(`Workbook::settings`), which win over the defaults of the system that read it (`Settings::default`, `Settings::ods_absent`,
`Settings::xlsx_absent`). `Workbook::config` is the result that the calculation reads, and it includes the locale: `Settings::layered`
applies `Overrides::locale` as it applies the other parameters.

Every row cites the test that holds it; the observations are those of the oracle, in
`crates/sheetrs-testkit/data` (`settings_load_*`, `config_*`, `iteration_*`).

## What the formats say

| Behaviour | Test |
| --- | --- |
| An ODS reads `table:case-sensitive`, `table:precision-as-shown`, `table:search-criteria-must-apply-to-whole-cell`, `table:automatic-find-labels`, `table:use-wildcards`, `table:use-regular-expressions` and the `table:iteration` of `table:calculation-settings`; what it leaves out is case sensitive, whole cell, labels looked up, no precision as shown, no iteration of 100 steps and a change of 0.001. | `settings_read` in `sheetrs-ods` |
| The steps and the change of an iteration are read from the text as `LibreOffice` reads it, in both formats: leading spaces, a sign and the digits (or the number) that come first, 0 when there are none; the steps are kept in sixteen bits, so `65536` is 0, `70000` is 4464, `-5` is 65531 and a number that does not fit 32 bits is 0, and `Iteration::steps` is a `u16`; the change is `INF`, `-INF` or `NaN` (written so, without a sign for `NaN`), a number out of range is infinite or 0, and an `Iteration` equals another with the same bits. A count of `4294967295` therefore does not make a loop run for ever. | `settings_read` in `sheetrs-ods` and `sheetrs-xlsx`, `steps_text_wraps_sixteen_bits` and `change_text_reads_number_prefix` in `sheetrs-core` |
| In an ODS the patterns are wildcards when `table:use-wildcards` is true, and otherwise regular expressions unless `table:use-regular-expressions` is false, which is plain text: a document that says nothing has regular expressions. | `settings_read` in `sheetrs-ods` |
| An ODS written from the model holds the three modes of the patterns explicitly and writes `table:automatic-find-labels` when labels are not looked up and keeps `table:null-year` as it read it, with the characters of markup in the values written as entities; a workbook read from an ODS package whose settings changed has its `content.xml` written again, since the settings are part of what `Workbook::fingerprint` tells apart. | `settings_written` and `opaque_attribute_with_markup_written_back` in `sheetrs-ods` |
| An XLSX reads `iterate`, `iterateCount`, `iterateDelta` and `fullPrecision` of `calcPr`; the other attributes of `calcPr` are kept as they are. An XLSX is read without regard to case, with wildcards and whole cells whatever it says: it has no field for them, so the writer cannot keep them. | `settings_read`, `settings_written` in `sheetrs-xlsx` |
| An XLSX without `calcPr` iterates with a change of 0.001; a `calcPr` that says nothing has one of 0.0001. An XLSX has no field for the labels, and the oracle never looks them up in one (`LabelLookup::Off`). | `settings_read` in `sheetrs-xlsx` |
| When the settings changed, the `calcPr` of the package is replaced as a whole, self-closed or with its end tag, and the XML around it stays; the values of its other attributes are kept and written with the characters of markup as entities. | `calc_with_end_tag_replaced_alone` and `calc_attribute_with_markup_written_back` in `sheetrs-xlsx` |
| The null date is the date system of the workbook (`date1904` in XLSX, `table:null-date` in ODS). | `settings_read` in `sheetrs-ods` and `sheetrs-xlsx` |

## What the settings change

| Behaviour | Test |
| --- | --- |
| Case sensitivity changes the operators of comparison (`=`, `<>`, `<`, `>`) and what is built on them in an array (`SUMPRODUCT(--(A1:A5="a"))`), and nothing else: criteria, `MATCH`, `VLOOKUP`, `HLOOKUP`, `XMATCH`, `XLOOKUP`, `SEARCH` and `COUNTIF` never mind case. A lower case letter orders before its capital when case counts. | `settings_calculate` in `sheetrs-formula` |
| The whole-cell setting and the search mode (wildcards, regular expression, plain text) change `COUNTIF` and its relatives, the functions of a database, `MATCH`, `VLOOKUP` and `HLOOKUP` (`=` and `<>` of a criterion included). `XMATCH` and `XLOOKUP` take wildcards only with their mode `2`, whatever the settings say. | `settings_calculate` in `sheetrs-formula` |
| `SEARCH` takes its pattern as the search mode says and matches a part of the text whatever the whole-cell setting says; in a regular expression a match of nothing is not found. In a criterion a regular expression that matches nothing, as `3*` does in `1`, does not pick the cell. | `settings_calculate` in `sheetrs-formula` |
| A formula that reads itself is `Err:522`; with iteration on, the loop is calculated in rounds. The first calculation, which reads the formulas of the loop that are being calculated as 0, goes from the formula where the loop closed and calculates what each formula reads first (`ring3`: `H1=H2+1`, `H2=H3+1`, `H3=H1+1` give 3, 2, 1). Each round is the same walk, reading a formula that is being calculated as it was in the last one; the loop ends as soon as every formula was calculated at least three times and the change of its last calculation is at most the minimum, and the formula that was being calculated when that happened keeps its last result (`pair_converge`). A calculation of everything (`Options::all`) of a loop that was calculated before goes on from the numbers its cells hold, with one calculation less in every count: two at least, and the steps (not one more) at most. A loop that is not under the minimum change after the most calculations is `Err:523`. A minimum that is negative or `NaN` is never reached, so the loop runs every step and is `Err:523`; an infinite one stops it at the third calculation. | `circular_formulas_iterate` and `most_steps_with_no_change_end` in `sheetrs-calc` |
| `LibreOffice` takes a language without a region as the region it uses for it (`es` is `es_ES`, `en` is `en_US`), an empty tag and an unknown one as `en_US`; a parameter of locale is applied by `Settings::layered` like the other parameters. | `locale_without_region_default_region` and `layered_applies_locale_parameter` in `sheetrs-core` |
| A parameter wins over the settings of the document for each setting that the office offers among the options of the calculation: case sensitivity, whole cell, the search mode, precision as shown, the lookup of labels and the iteration. `Workbook::fingerprint` tells two workbooks apart by each setting that a formula reads, the lookup of labels and the line breaks of the text of cells among them. | `layered_applies_the_lookup_of_labels` and `fingerprint_follows_the_settings_that_a_formula_reads` in `sheetrs-core` |
| Letters that differ in case are one for a criterion and for a search, but not the same ones: a criterion with no wildcard character compares `ς`, `σ` and `Σ`, and `i`, `I` and `ı`, as equal and keeps `ß`, `İ` and the Kelvin, Ohm and Angstrom signs apart; a pattern with wildcards and `SEARCH` spell `ß` as `ss`, keep `ı` and `İ`, and let `?` stand for one letter of that spelling, reporting the position of the character the match starts in. A pattern of any number of `*` is matched in time proportional to the lengths of the pattern and of the text. | `case_folding_calculate`, `many_stars_long_text_bounded` and `many_stars_match_found` in `sheetrs-formula` |

Precision as shown (`Settings::precision_as_shown`, `fullPrecision="0"` in XLSX, `table:precision-as-shown` in ODS) makes a
calculation read each number of a cell as the cell shows it, and store each result of a formula as its cell shows it. The places
are those of the section of the number format that the number takes (a negative number takes the second section, a condition
picks its own): the decimals, two more for a percent, those of the exponent less the power of ten of the number for a scientific
format, three less for each comma of scale after the last place, 0 decimals for a text format (`@`); a fraction is the one that the format
writes. A number with `General`, a date or a time is as it is, and a format whose sections write different things
(`0.00E+00;0.0`) rounds to the places of the section that the number takes. The cell keeps the number that was written in
it, and what reads it reads the rounded one (`1.005` in `0.00` is read as `1.01`), `SUBTOTAL` and `AGGREGATE` among the functions that read ranges. The oracle gives the same numbers when the file
says it and when the property is set after the load (`numbers_are_read_and_stored_as_shown`, which reads each cell with `SUM`, `SUBTOTAL` and `AGGREGATE`).

Labels (`Settings::label_lookup`, `table:automatic-find-labels`) make a name that no defined name answers to the cells next to a
cell of the same sheet that holds it as a text, whatever the case. Of the cells that hold it the nearest to the formula
counts, by the rows and the columns between them taken together, and the first by column among the equally near ones. A label
with a number or a formula right under it is the column below it, and any other is the row to its right, each to the end of the
sheet, whatever the next cell holds. The cell of the formula is not among the cells that its label stands for: a formula in the column or the row that the label names reads the cells before it (above it, or to its left), and the cells after it when there are none before (`self_sum_middle`, `self_sum_first`). A single value of a name is the cell where the row or the column of the formula meets it;
where they do not, or where that is the cell of the formula, it is `#REF!`, and a function that reads a range (`SUM(Sales)`) reads
all of it. A name between single quotes that no sheet answers to (`'Net Sales'`) is a name, and the label with the text between the quotes, in ODS and, where the labels are never looked up, `#NAME?` in XLSX (`quoted_name_xlsx`). A formula that reads a label depends on the cells it stands for, and the cells that decide what it stands for (the ones that hold the name as a text and the one under the nearest) are kept by the pruning of the compilation (`pruning_keeps_the_label_that_a_name_stands_for`). The oracle gives `#NAME?` for each of them when the
setting is off, and for a name that no cell holds, or that a number holds (`labels_are_names_as_the_oracle_reads_them`).

## Options that are kept and change nothing that is calculated

the two-digit year of `table:null-year`, `StandardDecimals`, the
`calcId` and `fullCalcOnLoad` of XLSX, and the other attributes of `calcPr` are read and written back as they are.

The calculation mode (`Settings::calculation`) and the update of links (`Settings::link_update`) are read into the
settings for the linter and change nothing that is calculated: the engine calculates when it is asked and never opens a
linked document. How each format says them is in [data for the linter](lint-data.md).

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| A formula that reads a label is bound by the oracle to the cells that the label stood for when the document was loaded, and keeps them: a text typed in the cell under the label (`label_below_text`) is a text that the formula reads (`#VALUE!` where a text typed there before the load is read as `0`, `text_data_number`), and a label that is retyped (`label_retyped_hard`) or cleared (`label_cleared_hard`) keeps the value of its formulas after a calculation of everything, with their text rewritten to the new text (`='Other'*1`) or to `#NAME?A$1`. Here the name is looked up again each time the formula is calculated, and a label that is retyped makes its formulas `#NAME?` when everything is calculated. | M2 (0.5.0) | the model of formulas that holds a reference | Measured with `observe_labels.py` (the `edit:` lines of `labels_cases.tsv`; `labels_are_names_as_the_oracle_reads_them` fails when one of these steps stops differing). Closing it needs the formula to hold the cells that its name stood for from the first calculation until it is written again, and a formula that is moved, copied or compiled to hold them too; the model keeps the text of a formula and no reference for a name that is a label. The pruning of the compilation needs the cells that decide what the name stood for, which are edges as the cells that only give their place are. |
| A calculation of everything after a loop that ended as `Err:523` goes on from the number of the last step, where the cell no longer holds one (`self_halve_five` with 5 steps ends at `Err:523` and then gives 1.9990234375, which its 11th step gives; `cap_1400` ends at `Err:523` and then gives 1500). | M2 (0.5.0) | calculation settings of the model | The cell keeps the error as its result, which is all the model stores; the number under it is not kept. |
| A cell of the general format that holds a formula takes the format of its kind from what the formula reads, and the oracle rounds its result to the places of that format: `A1*3` and `SUM(A1:B1)` over cells in a currency format give the cents (`1.005*3` is `3.03` and not `3.0300000000000002`), and the sum over cells in a format of fractions is a fraction of the format `# ?/?` whatever the denominator of the cells. A product of cells in a format of fractions keeps the number. | M2 (0.5.0) | The kind of the result comes from each operator and function of the interpreter, and the engine has no result format for a formula; measured with `observe_precision.py` (`$#,##0.00`, `[$€-407] #,##0.00`, `# ??/??`). |
| The regular expressions are those of the `regex` crate, without backreferences and look-around, where the oracle uses those of ICU. | M2 formula engine | calculation settings of the model | A pattern that uses them is a text that matches nothing. |
