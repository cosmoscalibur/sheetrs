# Linter

The rules of `sheetrs-lint` read a workbook as the model holds it and report what a reviewer
should look at. They are not behaviour of the oracle: they are the rules of the linter that the
project had before, kept as the reference for what the model must expose, so each page says what
a rule reports, what it does not, its parameters and its severity, and the test that shows it.

A violation has a rule (`FILE1003`), a scope (the workbook, a sheet or a cell), a severity and a
message. The rules run in the order of their identifiers and report in the order of the
workbook.

## Rules that exist

| Rule | Reports | Parameter | Severity | Test |
| --- | --- | --- | --- | --- |
| `CPX501` | One violation for the workbook when it has more sheets than the parameter; every sheet counts, whatever it holds. | `max_sheets`, 50 | Warning | `too_many_sheets_are_reported_past_the_limit_only` in `sheetrs-lint` |
| `ERR101` | A defined name whose expression holds `#REF!`, with or without a sheet before it; the definition is read and not the formulas that use it, so a name that nobody uses is reported too. One violation of the workbook for each name, in the order of the names. | none | Error | `a_name_with_a_lost_reference_is_an_error_in_the_order_of_the_names` |
| `DATA702` | A constant cell whose text is a number once trimmed (`007`, ` 12.5 `). Text that a formula returns, a number in a cell formatted as text, the empty text and text that is not a number are not reported. A box of touching cells for each group. | none | Warning | `text_that_is_a_number_is_reported_by_ranges_and_only_when_stored` |
| `DATA704` | A text longer than the parameter, counted in characters, a constant or a result; numbers, booleans and errors are not measured. A box of touching cells for each group, which can hold cells that are not long. | `max_text_length`, 255 | Warning | `a_text_longer_than_the_limit_counts_characters` |
| `DATA705` | A text that begins or ends with an ASCII white-space character (space, tab, line feed, form feed, carriage return), a constant or a result; a text of white space only is reported. Spaces inside, the empty text and `U+00A0` are not. One violation of the cell. | none | Info | `spaces_at_the_ends_are_reported_by_cell` |
| `CALC203` | Two arithmetic operators in a row (`A1++B1`, `A1+-B1`, `A1**B1`): `+` or `-` followed by `+ - * / ^`, or `*`, `/` or `^` followed by `* / ^`, with spaces allowed between them. A sign after `*`, `/` or `^`, a leading sign and what is inside a string are not pairs; `--` is let pass when the parameter says so. One violation for the cell, with the first pair. | `calc203_allow_double_negative`, false | Warning | `two_operators_in_a_row_are_a_pair`, `a_sign_after_a_product_or_at_the_start_is_not_a_pair`, `the_double_negative_passes_when_allowed_and_the_others_do_not`, `a_cell_is_reported_once_with_the_text_of_the_formula` |
| `VUL602` | A call of `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `OFFSET`, `INDIRECT`, `INFO` or `CELL` (a fixed list), outside string literals and quoted sheet names and not as the end of a longer or prefixed name. A cell with several goes to the first of the list. The cells that touch by a side and have the same function are one violation of the sheet, with the box that holds them. | none | Info | `volatile_cells_that_touch_are_one_violation_with_their_box`, `a_cell_goes_to_the_first_function_of_the_list_and_prefixes_do_not_count`, `a_name_inside_a_string_is_not_a_call` |
| `VUL603` | A test against the empty text: `=""` or `<>""` (spaces allowed after the operator), or `LEN(...)` compared with `0` (the argument has no closing parenthesis). The match is textual; the reversed order `""=A1` and `LEN(TRIM(..))` are not matched. Reported as a box of touching cells, as `VUL602`. | none | Info | `the_empty_text_tests_are_found`, `the_cells_with_an_empty_test_are_grouped_by_sheet` |
| `CPX504` to `CPX509` | One chain, evaluated for each formula cell on the text of the formula in the grammar of XLSX, outside string literals and quoted sheet names: `CPX504` the most `IF` calls open at once (not `SUMIF(`), `CPX505` the most open parentheses, `CPX506` the operators (`+ - * / ^ & = < >`, `<=`, `>=` and `<>` once, unary signs too, the leading `=` not), `CPX508` the references (`A1`, `$B$2`, `AB12`, both ends of a range), `CPX509` the characters of the text with its `=` and without the namespace of the functions (`_xlfn.`). `CPX504`, `CPX505` and `CPX506` end the examination of the cell when they fire; `CPX508` is evaluated when `CPX506` did not fire and `CPX509` when `CPX505` did not, so a cell can carry both. A formula that cannot be read is not examined. | `max_if_nesting` 5, `max_formula_nesting` 5, `max_operations` 8, `max_references` 10, `max_formula_length` 255 | Warning | `deep_if_nesting_ends_the_examination_of_the_cell`, `the_end_of_another_function_is_not_an_if`, `deep_parentheses_are_reported_after_the_ifs`, `many_operations_stop_the_references`, `many_references_and_a_long_formula_can_both_be_reported`, `quoted_text_is_not_code`, `the_length_counts_characters_without_the_namespace` |
| `REF303` | A sheet that stores no cell, not even a formatted blank one; whether another sheet refers to it is not looked at. | none | Warning | `a_sheet_with_no_cell_is_empty` |
| `DATA701` | A sheet whose name, in lower case, holds one of the parts of the parameter (`Sheet1`, `Copy of Data`, `Worksheet`); parts are trimmed and in lower case, an empty one is ignored, and a sheet is reported once. | `avoid_sheet_names`, `sheet` and `copy` | Warning | `names_with_a_part_are_reported_once`, `parts_are_trimmed_and_an_empty_one_is_ignored` |
| `HID901` | A hidden sheet, and a very hidden one, which the message tells apart because the user cannot unhide it from the menu. Hidden rows and columns are `HID902`. | none | Warning | `hidden_and_very_hidden_sheets_are_told_apart` |
| `FILE1003` | One violation for the workbook when it counts dates from 1904. A custom date system is not that one, and the cells are not read. | none | Warning | `the_1904_system_is_reported_once`, `a_custom_date_system_is_not_the_1904_one` |
| `VBA1101` | One violation for the workbook when the model lists macro modules, however many; the code is not read. | none | Warning | `macros_are_reported_once_however_many_modules` |

## Open defects

| Defect | Stage | Depends on |
| --- | --- | --- |
| The other rules of the reference are not written: `ERR102`, `ERR103`, `CALC201`, `CALC202`, `CALC204`, `CALC205`, `REF301`, `REF302`, `REF304` to `REF311`, `INT401` to `INT403`, `CPX502`, `CPX503`, `CPX507`, `VUL601`, `VUL604` to `VUL606`, `DATA703`, `DATA706`, `EXT801`, `EXT802`, `HID902`, `FILE1001` and `FILE1002`. | M6 | The ones that read formulas need the tree of a formula and the dependencies of the cells (`sheetrs-formula`, `sheetrs-calc`); the ones about conditional formats, merged cells and file properties need the model to expose them. |
| The parameters have no file: the configuration is a struct with defaults. | M6 | A file format for the configuration and the per-sheet overrides of the reference. |
| The report has no output formats (text, JSON, SARIF) and the command line has no `lint`. | M6 | The shape of the report and of the command. |
| Repairing what the linter finds (an unreadable formula that the office would close, `A20+` as `A19+`) is not done. | M6 | The linter owns the detection and the restoration of unreadable formulas. |
