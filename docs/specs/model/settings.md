# Settings of the calculation

A document carries settings that change what its formulas give. They are read from the document, written
back, and layered: an explicit parameter (`Workbook::set_overrides`) wins over the settings of the document
(`Workbook::settings`), which win over the defaults of the system that read it (`Settings::default`, `Settings::ods_absent`,
`Settings::xlsx_absent`). `Workbook::config` is the result that the calculation reads.

Every row cites the test that holds it; the observations are those of the oracle, in
`crates/sheetrs-testkit/data` (`settings_load_*`, `config_*`, `iteration_*`).

## What the formats say

| Behaviour | Test |
| --- | --- |
| An ODS reads `table:case-sensitive`, `table:precision-as-shown`, `table:search-criteria-must-apply-to-whole-cell`, `table:use-wildcards`, `table:use-regular-expressions` and the `table:iteration` of `table:calculation-settings`; what it leaves out is case sensitive, whole cell, no precision as shown, no iteration of 100 steps and a change of 0.001. | `settings_read` in `sheetrs-ods` |
| In an ODS the patterns are wildcards when `table:use-wildcards` is true, and otherwise regular expressions unless `table:use-regular-expressions` is false, which is plain text: a document that says nothing has regular expressions. | `settings_read` in `sheetrs-ods` |
| An ODS written from the model holds the three modes of the patterns explicitly and keeps `table:automatic-find-labels` and `table:null-year` as it read them. | `settings_written` in `sheetrs-ods` |
| An XLSX reads `iterate`, `iterateCount`, `iterateDelta` and `fullPrecision` of `calcPr`; the other attributes of `calcPr` are kept as they are. An XLSX is read without regard to case, with wildcards and whole cells whatever it says: it has no field for them, so the writer cannot keep them. | `settings_read`, `settings_written` in `sheetrs-xlsx` |
| An XLSX without `calcPr` iterates with a change of 0.001; a `calcPr` that says nothing has one of 0.0001. | `settings_read` in `sheetrs-xlsx` |
| The null date is the date system of the workbook (`date1904` in XLSX, `table:null-date` in ODS). | `settings_read` in `sheetrs-ods` and `sheetrs-xlsx` |

## What the settings change

| Behaviour | Test |
| --- | --- |
| Case sensitivity changes the operators of comparison (`=`, `<>`, `<`, `>`) and what is built on them in an array (`SUMPRODUCT(--(A1:A5="a"))`), and nothing else: criteria, `MATCH`, `VLOOKUP`, `HLOOKUP`, `XMATCH`, `XLOOKUP`, `SEARCH` and `COUNTIF` never mind case. A lower case letter orders before its capital when case counts. | `settings_calculate` in `sheetrs-formula` |
| The whole-cell setting and the search mode (wildcards, regular expression, plain text) change `COUNTIF` and its relatives, the functions of a database, `MATCH`, `VLOOKUP` and `HLOOKUP` (`=` and `<>` of a criterion included). `XMATCH` and `XLOOKUP` take wildcards only with their mode `2`, whatever the settings say. | `settings_calculate` in `sheetrs-formula` |
| `SEARCH` takes its pattern as the search mode says and matches a part of the text whatever the whole-cell setting says; in a regular expression a match of nothing is not found. In a criterion a regular expression that matches nothing, as `3*` does in `1`, does not pick the cell. | `settings_calculate` in `sheetrs-formula` |
| A formula that reads itself is `Err:522`; with iteration on it is calculated again and again from 0 until the change of each formula of the loop is under the minimum, with at least three calculations, and is `Err:523` after the steps (one calculation more than the steps). The formulas of a loop are calculated in the order of the sheet. | `circular_formulas_iterate` in `sheetrs-calc` |

## Options that are kept and change nothing that is calculated

`LookUpLabels` (`table:automatic-find-labels`), the two-digit year of `table:null-year`, `StandardDecimals`, the `calcMode`,
`calcId` and `fullCalcOnLoad` of XLSX, and the other attributes of `calcPr` are read and written back as they are.

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A loop of two or more formulas whose change is under the minimum from the first calculation (a minimum of 1000 on `=H2` and `=H1+1`) takes more calculations in the oracle than the rule above gives, in a number that grows with the formulas of the loop (the cases `k1` to `k13` of the probe, 3 formulas stop after the fifth round). | M7 | The rule of the oracle is that of its recursion over the cells being calculated, which the evaluator does not have; loops with a change that is not coarse do match. |
| A hard recalculation (`calculateAll`) starts an iteration from the values of the last one, where a load starts from 0; only the load is calculated. | M7 | Needs the cached values of the loop as the start of the iteration. |
| Precision as shown (`CalcAsShown`) is read and written but not applied. | M7 | A cell is rounded to the places of its number format, which the model keeps as opaque styles of the file. |
| `table:automatic-find-labels` is read and written but a formula does not find a label as a name. | M7 | Labels of rows and columns are not in the model. |
| The regular expressions are those of the `regex` crate, without backreferences and look-around, where the oracle uses those of ICU. | M7 | A pattern that uses them is a text that matches nothing. |
| The string conversion options of the configuration of the application (`Syntax/StringConversion`, `EmptyStringAsZero`) are not read: texts are converted as the oracle does with its defaults. | M7 | They are not in either format; a configuration of the application that the engine does not read. |
