# Sources of the linter rules

The rules of `sheetrs-lint` come first from the public documentation of PerfectXL Risk Finder and the
public paper of ExceLint (see [clean-room](../../clean-room.md)); rules of the project's own come after, and are marked as such. This page
lists what each source documents, which rule of `sheetrs-lint` answers it, and where the rule departs from the source.

How each row was checked: the ExceLint rows were read from the full text of the paper; the PerfectXL rows marked
**read** were read on the page of the library; the other PerfectXL rows come from a summary of that page
and are to be read on the page before a rule is fixed to them.

## PerfectXL Risk Finder

Source: <https://www.perfectxl.com/learning-center/risk-finder-library/>. Each check has a severity of
risk, weakness or observation, and for several the severity depends on the case.

| Check | Condition and severity documented | Rule | State |
|---|---|---|---|
| Excel Error | Any error value; risk, weakness when the error is a literal or is inside a conditional format rule (**read**). | `ERR102` | Reports every error as `Error`; the weakness cases need conditional formats. |
| Reference to Excel Error | A formula that refers to a cell showing an error; risk. | `ERR103` | Not written. |
| Hardcoded Number in Formula | Excluded: 0, 1, 10 %, 25 %, 50 %, 75 %, 100 %; excluded in a product or quotient: 0.5, 2, 10, 100, 1000, 4, 7, 12, 24, 30, 31, 52, 53, 60, 365, 366, 365.25, 3600; excluded as an argument of listed functions; the common numbers (0.25, 0.5, 0.75, 2, 3, 4, 5, 7, 12, powers of ten from 10^-6 to 10^6) are observations, any other is a risk (**read**). | `CALC201` | Differs: one list for every context, no function-argument exclusions, one severity. |
| Double Operator | Adjacent operators; weakness for `++ +- -+ %%`, risk for `--`; sequences that look deliberate are not reported. | `CALC203` | Differs in the severity by case. |
| Approximate Lookup | `VLOOKUP`/`HLOOKUP` without `FALSE` last, `MATCH` without 0; weakness. | `CALC204` | To be compared. |
| Double Count | A cell counted more than once in a formula; risk, weakness from three times. | `CALC205` | Not written. |
| Circular Reference | A formula that refers to itself, directly or not; risk. | `CALC202` | Not written. |
| Reference to Pivot Table | A reference to a pivot table without `GETPIVOTDATA`; risk. | none | Needs pivot tables in the model. |
| Reference to Empty Cell | Formulas that refer to empty cells; risk for one cell, observation for several or for a formula that is only a reference. | none | Not written. |
| Longer Cell Reference Expected | A reference that leaves out adjacent cells of the same kind; risk, weakness under half the range. | none | Not written; it is the neighbour of what ExceLint measures. |
| Current Sheet Reference | A reference that names the sheet it is on; observation. | none | Not written. |
| Unused Defined Names | A name that no formula uses; observation. | `REF301` | Uses a substring test; to be compared. |
| Formula Interrupted by Other Formula / Empty Cells / Data | A range of one formula interrupted; risk (weakness for empty cells); only in the direction of the formula; other formulas must cover 20 % or less (**read**). | none | Not written. |
| Long Formula | 200 characters or more, when none of Many Nested Functions, Many Operations, Many References fires; weakness (**read**). | `CPX509` | Follows the source (**read**). |
| Many Operations | 8 or more distinct functions or operators, not when Many Nested Functions fires; weakness at 8–9, risk from 10. | `CPX506` | Follows the source (**read**): distinct functions and operators. |
| Many Nested Functions | A chain of 5 nested calls or more; weakness at 5–6, risk from 7. | `CPX505` | Follows the source (**read**). |
| Multiple Sheet Reference | A reference that spans several sheets; risk. | `CPX507` | Differs: the rule here counts at least `max_sheet_refs` distinct sheets, the check fires on any reference over several sheets. |
| Many References | 10 references or more; weakness at 10–19, risk from 20. | `CPX508` | Follows the source (**read**); a range counts as one reference, which the source does not state. |
| Many Conditional Format Rules | More than 25 rules on a sheet; weakness. | none | Needs conditional formats in the model. |
| Error Prone Function | `CELL`, `INFO`, `OFFSET`, `LOOKUP`, `VLOOKUP`, `HLOOKUP`, `TEXT`, `INDIRECT`; weakness (**read**). | `VUL604`, `VUL602` | Differs: the lookups are in `VUL604`, and `OFFSET`, `INDIRECT`, `INFO`, `CELL` are in `VUL602`; `TEXT` is in neither. |
| Volatile Function | `NOW`, `RAND`, `RANDARRAY`, `RANDBETWEEN`, `TODAY`; weakness for `NOW`/`TODAY` with manual calculation, observation otherwise. | `VUL602` | Differs: the list holds more functions and lacks `RANDARRAY`, and the severity does not depend on the case. |
| Legacy Array Formula | A CSE array formula; weakness. | `VUL605` | To be compared. |
| Deprecated Function | A function that Microsoft marks as deprecated; observation, once per function. | `VUL606` | The list is to be read on the page. |
| Unprotected Formula | A formula in a cell that is not locked; risk on a protected sheet, weakness otherwise. | none | Needs the lock flag and sheet protection. |
| Data Validation Rule Not Followed | A value that breaks the validation of its cell; risk. | none | Needs validation rules in the model. |
| Numeric Text Calculation | Arithmetic on text that looks like a number, date or time; weakness, risk for listed functions. | `DATA702` | Differs: the rule here reports stored text that is a number, not the arithmetic on it. |
| Unnecessary Space | Leading, trailing or doubled inner spaces in values, also results; observation, risk when a formula refers to the cell; cells of spaces only are not reported. | `DATA705` | Differs: inner doubled spaces, the severity and the spaces-only cells. |
| Sensitive Data | Possible personal data; observation; patterns not documented. | none | Not documented. |
| Defined Name / Pivot Table / Formula / Chart with External Reference | Links to another workbook; observation, weakness for two or more in a formula, for a pivot table or a chart. | none | Needs external links in the model. |
| Hidden Formula, Invisible Cell Value | Formula flagged hidden; text that cannot be seen. | none | Needs cell formats. |
| Very Hidden Worksheet, Hidden Worksheet | Very hidden is a risk, hidden an observation. | `HID901` | To be compared. |
| Hidden Rows, Hidden Columns | Weakness. | `HID902` | To be compared. |
| Hidden Defined Names | Observation. | none | Not written. |
| Old Spreadsheet, Old File Type, Large File Size | 5 years or more; `.xls`/`.xlt`; 10–25 MB weakness, over 25 MB risk. | none | Needs the file properties. |
| Iterative Calculation, Manual Calculation, External Links Update | Workbook settings; risk. | none | Needs the calculation settings. |
| Date 1904 System Enabled | Weakness; risk when the workbook has dates. | `FILE1003` | Differs in the severity by case. |
| VBA: Recorded Macro, Auto-Run Macro, Long Sub, Non Modular Code, Missing Error Handling | Checks over the VBA code. | `VBA1101` | Differs: the rule here reports that macros exist. |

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
modes. No rule of `sheetrs-lint` answers this analysis yet.

## Rules without a source

These rules answer no check of the two sources, so they are rules of the project and are kept apart: `CPX501`
(many sheets), `CPX504` (nested `IF`), `REF302` (sheet names that are alike), `REF303` (empty sheet), `REF307`
(whole column or row), `REF311` (a name in two scopes), `DATA701` (non-descriptive sheet name), `DATA704` (long
text), `ERR101` (name with `#REF!`) and `VUL603` (test against the empty text). Each stays only with its own
justification, and the ones that the owner does not want are removed.
