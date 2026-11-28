# Sources of the linter rules

The rules of `sheetrs-lint` come first from the public documentation of PerfectXL Risk Finder and the
public paper of ExceLint (see [clean-room](../../clean-room.md)); rules of the project's own come after, and are marked as such. This page
lists what each source documents, which rule of `sheetrs-lint` answers it, and where the rule departs from the source.

How each row was checked: the ExceLint rows were read from the full text of the paper, and every PerfectXL row was read on the page of the library, panel by panel.

## PerfectXL Risk Finder

Source: <https://www.perfectxl.com/learning-center/risk-finder-library/>. Each check has a severity of
risk, weakness or observation, and for several the severity depends on the case.

| Check | Condition and severity documented | Rule | State |
|---|---|---|---|
| Excel Error | Any error value; risk, weakness when the error is a literal or is inside a conditional format rule. | `perfectxl/excel-error` | Follows the source for results and literals; the error inside a conditional format rule is not written (the model gives `SheetView::conditional_formats`). |
| Reference to Excel Error | A formula that refers to a cell showing an error; risk. | `perfectxl/reference-to-excel-error` | Follows the source. |
| Hardcoded Number in Formula | Excluded: 0, 1, 10 %, 25 %, 50 %, 75 %, 100 %; excluded in a product or quotient: 0.5, 2, 10, 100, 1000, 4, 7, 12, 24, 30, 31, 52, 53, 60, 365, 366, 365.25, 3600; excluded as an argument of listed functions; the common numbers (0.25, 0.5, 0.75, 2, 3, 4, 5, 7, 12, powers of ten from 10^-6 to 10^6) are observations, any other is a risk. | `perfectxl/hardcoded-number-in-formula` | Follows the source. Which arguments of the listed functions are excluded is not stated; every numeric argument is. |
| Double Operator | Adjacent operators; weakness for `++ +- -+ %%`, risk for `--`; sequences that look deliberate are not reported. | `perfectxl/double-operator` | Follows the source. |
| Approximate Lookup | `VLOOKUP`/`HLOOKUP` without `FALSE` last, `MATCH` without 0; weakness. | `perfectxl/approximate-lookup` | Follows the source. |
| Double Count | A cell counted more than once in a formula; risk, weakness from three times. | `perfectxl/double-count` | Reads the arguments of aggregating calls only: the source says "directly or indirectly" and gives no more. |
| Circular Reference | A formula that refers to itself, directly or not; risk. | `perfectxl/circular-reference` | Follows the source through a calculation in a copy of the workbook; the static graph over-approximates by orders of magnitude. |
| Reference to Pivot Table | A reference to a pivot table without `GETPIVOTDATA`; risk. | none | Needs pivot tables in the model. |
| Reference to Empty Cell | Formulas that refer to empty cells; risk for one cell, observation for several or for a formula that is only a reference. | none | Not written. |
| Longer Cell Reference Expected | A reference that leaves out adjacent cells of the same kind; risk, weakness under half the range. | none | Not written; it is the neighbour of what ExceLint measures. |
| Current Sheet Reference | A reference that names the sheet it is on; observation. | `perfectxl/current-sheet-reference` | Follows the source. |
| Unused Defined Names | A name that no formula uses; observation. | `perfectxl/unused-defined-names` | Follows the source; it takes a name as used when its text is in any formula. |
| Formula Interrupted by Other Formula / Empty Cells / Data | A range of one formula interrupted; risk (weakness for empty cells); only in the direction of the formula; other formulas must cover 20 % or less. | none | Not written. |
| Long Formula | 200 characters or more, when none of Many Nested Functions, Many Operations, Many References fires; weakness. | `perfectxl/long-formula` | Follows the source. |
| Many Operations | 8 or more distinct functions or operators, not when Many Nested Functions fires; weakness at 8–9, risk from 10. | `perfectxl/many-operations` | Follows the source : distinct functions and operators. |
| Many Nested Functions | A chain of 5 nested calls or more; weakness at 5–6, risk from 7. | `perfectxl/many-nested-functions` | Follows the source. |
| Multiple Sheet Reference | A reference that spans several sheets; risk. | `perfectxl/multiple-sheet-reference` | Follows the source. `sheetrs/many-sheets-read`, which counts the distinct sheets a formula reads, has no source. |
| Many References | 10 references or more; weakness at 10–19, risk from 20. | `perfectxl/many-references` | Follows the source ; a range counts as one reference, which the source does not state. |
| Many Conditional Format Rules | More than 25 rules on a sheet; weakness. | `perfectxl/many-conditional-format-rules` | Follows the source. |
| Error Prone Function | `CELL`, `INFO`, `OFFSET`, `LOOKUP`, `VLOOKUP`, `HLOOKUP`, `TEXT`, `INDIRECT`; weakness. | `perfectxl/error-prone-function` | Follows the source. |
| Volatile Function | `NOW`, `RAND`, `RANDARRAY`, `RANDBETWEEN`, `TODAY`; weakness for `NOW`/`TODAY` with manual calculation, observation otherwise. | `perfectxl/volatile-function` | Follows the source except the weakness under manual calculation, which is not written (the model gives `Settings::calculation`). |
| Legacy Array Formula | A CSE array formula; weakness. | `perfectxl/legacy-array-formula` | To be compared. |
| Deprecated Function | A function that Microsoft marks as deprecated; observation, once per function. | `perfectxl/deprecated-function` | Follows the source ; the list on the page has 52 names, not 53. |
| Unprotected Formula | A formula in a cell that is not locked; risk on a protected sheet, weakness otherwise. | `perfectxl/unprotected-formula` | Follows the source. |
| Data Validation Rule Not Followed | A value that breaks the validation of its cell; risk. | none | Not written; the model gives `SheetView::validations` and `Validation::covers`. |
| Numeric Text Calculation | Arithmetic on text that looks like a number, date or time; weakness, risk for listed functions. | `sheetrs/number-stored-as-text` | Differs: the rule here reports stored text that is a number, not the arithmetic on it. |
| Unnecessary Space | Leading, trailing or doubled inner spaces in values, also results; observation, risk when a formula refers to the cell; cells of spaces only are not reported. | `perfectxl/unnecessary-space` | Follows the source except the risk when a formula reads the cell. |
| Sensitive Data | Possible personal data; observation; patterns not documented. | `sheetrs/personal-data` | Rule of the project with patterns chosen here: confirmed by a check digit or a header, never by resemblance. |
| Defined Name / Pivot Table / Formula / Chart with External Reference | Links to another workbook; observation, weakness for two or more in a formula, for a pivot table or a chart. | none | Not written; the model gives `Workbook::external_links`, and the use is in the text of formulas and names. |
| Hidden Formula, Invisible Cell Value | Formula flagged hidden; text that cannot be seen. | `perfectxl/hidden-formula` | Hidden formula follows the source; Invisible Cell Value is not written (the colors that make a value invisible are not in the model). |
| Very Hidden Worksheet, Hidden Worksheet | Very hidden is a risk, hidden an observation. | `perfectxl/hidden-worksheet` | Follows the source. |
| Hidden Rows, Hidden Columns | Weakness. | `perfectxl/hidden-rows` | Follows the source. |
| Hidden Defined Names | Observation. | none | Not written. |
| Old Spreadsheet, Old File Type, Large File Size | 5 years or more; `.xls`/`.xlt`; 10–25 MB weakness, over 25 MB risk. | `perfectxl/old-spreadsheet`, `perfectxl/old-file-type`, `perfectxl/large-file-size` | Follows the source; the size limits are in MiB, and the age is evaluated only with `Config::today`. |
| Iterative Calculation, Manual Calculation, External Links Update | Workbook settings; risk. | `perfectxl/iterative-calculation-enabled`, `perfectxl/calculation-set-to-manual`, `perfectxl/external-references-updated-without-warning`, `perfectxl/external-references-never-updated-automatically` | Follows the source. |
| Date 1904 System Enabled | Weakness; risk when the workbook has dates. | `perfectxl/date-1904-system-enabled` | Differs in the severity by case. |
| VBA: Recorded Macro, Auto-Run Macro, Long Sub, Non Modular Code, Missing Error Handling | Checks over the VBA code. | `perfectxl/recorded-macro`, `perfectxl/auto-run-macro`, `perfectxl/long-sub-or-function`, `perfectxl/non-modular-code-base`, `perfectxl/missing-error-handling` | Follow the source over the code that the model reads. `sheetrs/macros-present`, which reports that macros exist, stays as a rule of the project. |

## ExceLint

Source: Barowy, Berger and Zorn, *ExceLint: Automatically Finding Spreadsheet Formula Errors*, OOPSLA 2018
(<https://arxiv.org/abs/1901.11100>). It is one analysis and not a list of rules: each reference of a formula becomes a
vector of its column and row offsets, whether it leaves the sheet and whether it reads a constant; the sum of
the vectors of a formula is its fingerprint; the sheet is cut into rectangles of one fingerprint by the cuts that lower
the normalised Shannon entropy most, and adjacent rectangles of one fingerprint are merged. A proposed fix
changes the fingerprint of a set of cells to that of an existing rectangle; it must leave the layout rectangular,
must be between formulas, and does not apply to aggregates. Fixes are ranked by the entropy that they lower, the
distance of the change and the size of the target rectangle, and the best 5 % of the cells of the sheet are reported (a parameter).
The model needs, for each cell, its kind (number, text, blank, formula) and for each formula the references with their
modes. `excelint/inconsistent-formula` answers it. Where the paper leaves a choice open the rule takes this one: the constant component of a fingerprint is whether the formula types a number (the paper does not say whether it is read from the referenced cells); the distance between fingerprints is the Euclidean one, at least 1, in place of the paper's location-sensitive hash; a fix moves a whole region to the fingerprint of an adjacent one when the union is a rectangle (the paper lets a fix borrow cells from several regions); entropy cuts are tried at every line of a region and the sum of the two entropies decides; the fixes of all the blocks of a sheet are ranked together and at most `excelint_most_fixes` are reported, because the paper's share of the cells of a sheet is still thousands of regions in a sheet of a million cells; a block of blank rows and columns around a run of used ones is a separate block, as the paper's separators split a sheet.

## Rules without a source

These rules answer no check of the two sources, so they are rules of the project and are kept apart: `sheetrs/many-sheets`
(many sheets), `sheetrs/nested-if` (nested `IF`), `sheetrs/many-sheets-read` (many distinct sheets read), `sheetrs/similar-sheet-names` (sheet names that are alike), `sheetrs/empty-sheet` (empty sheet), `sheetrs/whole-line-reference`
(whole column or row), `sheetrs/name-in-several-scopes` (a name in two scopes), `sheetrs/non-descriptive-sheet-name` (non-descriptive sheet name), `sheetrs/long-text` (long
text), `sheetrs/name-with-lost-reference` (name with `#REF!`), `sheetrs/personal-data` (the patterns of Sensitive Data) and `sheetrs/empty-string-test` (test against the empty text). Each stays only with its own
justification, and the ones that the owner does not want are removed.
