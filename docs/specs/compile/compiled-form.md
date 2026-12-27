# Compiled form, payload and artifact

## The compiled form

The compiled form is the workbook in bytes, version 3, as it is once opened and calculated: the cells hold the results that the
compiler calculated (see [running](run.md)). All numbers are unsigned LEB128 unless the layout says otherwise.

```text
model     = version:u8 date_system grammar:u8 settings strings formats names links sheets macros
settings  = case_sensitive:u8 whole_cell:u8 search:u8 precision_as_shown:u8 label_lookup:u8 cell_line_breaks:u8 iteration_enabled:u8
            steps minimum_change:f64le document_language_tag calculation_locale_tag digit_twips:f64le cell_style_digit_twips:f64le
strings   = count (length bytes)*            texts of cells, error texts, formulas and number formats, once each
formats   = count string_index*              the number formats of the cells, by their text; no one unless precision_as_shown
names     = count (name scope+1 expression hidden:u8 base_row base_col base_sheet)*
links     = count address* count (number place)*
            count (number count (sheet_name count (row col kind:u8 (f64le | text))*)*)*   what the file keeps of each linked document; kind 0 number, 1 text
sheets    = count sheet*
macros    = count (kind:u8 library name)*       the macro modules of the workbook, all of them whatever the pruning keeps; kind 0 Basic, 1 VBA
sheet     = name visibility:u8 hidden_rows widths tables arrays columns
tables    = count (name first_row first_col last_row last_col header:u8 totals:u8 count column_name*)*
hidden_rows = count (first rows_after filtered:u8)*
widths    = width count (first columns_after hidden:u8 width)*   the default width of the columns of the sheet, then the columns hidden or with a width of their own
width     = unit:u8 size:f64le?             unit 0 none (no size), 1 points, 2 characters
arrays    = count (first_row first_col last_row last_col dynamic:u8 formula_string value*)*   one value for each cell of the area, by columns
columns   = count (column cell_count (row_distance tag value? formula_string?)*)*
tag       = kind (0 none, 1 f64le, 2 whole as zigzag, 3 false, 4 true, 5 text, 6 error) | 8 when it has a formula | 16 when it has a format
            (after the value and the formula of a cell, and after the value of a cell of an array: the index in the formats)
```

A whole number is stored as such unless it is `-0`; a text, an error and a formula are an index of the table of strings. The
formulas of a shared group are written out, each cell with its own text, and an array formula is stored once, with its area and
the values of its cells.
The row of a cell is the distance to the one before it in its column.

The form holds what a calculation reads and no more. The styles of the cells, the validations, the filters,
the heights of the rows, the comments, the settings that no calculation reads (`Settings::opaque`) and the opaque parts of the
package are not stored: no function of the engine reads them (`CELL` gives a constant for `"format"`, `"color"`, `"parentheses"`
and `"protect"`). The number formats are the exception when the workbook calculates with precision as shown, which reads each number as
the cell that holds it shows it: then each cell that holds a number or a formula has the code of its number format (the one its own
style gives, or its row's or column's, or the default style's) in the table of formats, unless that is `General` or empty, and the
decoded workbook gives each of them a style that holds only that format. A workbook that does not calculate with precision as shown has
no formats in its form. The widths and hidden state of the columns, the default width of the columns of each sheet and the digits of the default font and of the font of the default cell style are stored, since `CELL("width")`
reads them, so the pruned workbook gives the same results. The embedded workbook (`--embed-book`) is the
original file, and the workbook that an artifact writes out of it is that file, the template, with the values of the compiled
workbook laid over it: it keeps them, and its values are the ones that the flow without compiling gives.

## The payload

```text
payload = "SHRSCOMP" version:u16le count:u16le section*
section = id:u8 method:u8 raw_length:u64le stored_length:u64le bytes     id 1 manifest, 2 compiled form, 3 workbook, 4 dependencies
```

The dependencies (section 4) are the graph of `sheetrs-calc` for the workbook of the compiled form, written by
`Dependencies::to_bytes`: for each formula its place (as the distance from the one before), its flags (stale, flagged, volatile,
array) and how many rectangles it reads; the rectangles; the index of the cells that hold formulas; the formulas whose text is
not read, those that depend on hidden or filtered rows and those that only name the place of a cell; and the formulas that are due
whatever changes. A payload without them is read, and the dependencies are found from the formulas.

`method` is 0 for the bytes as they are and 1 for deflate (`flate2`, backed by `zlib-rs`, as the packages of XLSX and ODS
are). The manifest and the compiled form are deflated; the original workbook, when the artifact carries it (`--embed-book`),
is stored as it is when it is an XLSX or ODS package and deflated when it is delimited text.

## The artifact

An artifact is the runtime program followed by the payload, its length (`u64le`) and the mark `SHRSTRL1`. A program finds
its payload by reading the last sixteen bytes of its own file. For a WebAssembly module the payload is the body of a custom
section named `sheetrs.payload` appended to the module, so that the artifact is still a valid module (see
[WebAssembly](wasm.md)). A payload alone is a file that starts with `SHRSCOMP`, which a runtime takes with `--payload`.

## Observations

| Behaviour | Test |
| --- | --- |
| The cells, formulas (a shared group written out), values, names and array areas of a workbook read back from the compiled form as they were, and writing what was read gives the same bytes. | `encoding_without_pruning_keeps_every_cell`, `a_model_is_decoded_with_its_sheets`, `a_model_is_decoded_with_the_places_of_its_cells`, `a_model_is_decoded_with_the_values_of_its_cells`, `a_model_is_decoded_with_the_formulas_of_its_cells`, `a_model_is_decoded_with_its_array_formulas`, `a_model_is_decoded_with_its_names`, `encoding_what_was_decoded_gives_the_same_bytes` in `sheetrs-compile` |
| A number is stored in as many bytes as it needs, and a signed one as its zigzag. | `varint_zigzag_roundtrip` and `whole_numbers_exact` in `sheetrs-compile` |
| The hidden state and the width, in points or in characters, of the columns that have either, the default width of the columns of each sheet, and the digits of the default font and of the font of the default cell style, come back from the compiled form. | `the_digit_width_of_the_font_survives_encoding`, `the_digit_width_of_the_cell_style_survives_encoding`, `column_widths_survive_encoding`, `default_column_widths_survive_encoding` in `sheetrs-compile` |
| Bytes that are cut short or of another version are an error; an array larger than the bytes that follow is refused before it is built. | `cut_corrupt` (compiled form and payload) in `sheetrs-compile` |
| The payload reads back as it was written, with and without the workbook, and its sections shrink. | `roundtrip_deflates` and `roundtrip_no_book` in `sheetrs-compile` |
| The payload is found at the end of the artifact, and a file without the mark carries none. | `the_payload_of_an_artifact_is_found_after_the_runtime` in `sheetrs-compile` |
| A WebAssembly module with the payload is a module followed by a custom section, and the payload is found at its end. | `wasm_custom_section` in `sheetrs-compile` |
| A program loaded from the payload of an artifact gives the outputs of the workbook it was compiled from. | `the_payload_of_an_artifact_runs_as_the_one_compiled` in `sheetrs-compile` |
| The macro modules of the workbook travel with the compiled form, and the macro warning (`Compiled.report.security_warning` when compiling, `Program::security_warning` when loading) is given only when a formula that survived the pruning, or a defined name, calls a function that LibreOffice does not have, in a workbook that holds macro code. | `the_macro_warning_is_given_when_a_cell_that_stays_calls_a_macro`, `the_macro_modules_travel_with_the_compiled_form`, `the_macro_warning_is_given_when_the_artifact_is_loaded`, `no_macro_warning_is_given_when_the_cell_that_calls_it_is_pruned`, `a_call_to_an_unknown_name_without_macro_code_is_no_macro` in `sheetrs-compile` |
| The workbook that the artifact writes out of the embedded file keeps the number format of a cell. | `embedded_book_keeps_number_formats` in `sheetrs-compile` |
| The workbook that the artifact writes out of the embedded file keeps the data validations of its sheets. | `embedded_book_keeps_data_validations` in `sheetrs-compile` |
| The book that the artifact writes (`run_book`, then `write_book`) holds the inputs put in and every formula that reads them calculated, in XLSX and ODS, and in delimited text the text with the inputs put in. | `xlsx_book_written_holds_the_inputs_put_in_and_the_formulas_calculated`, `ods_book_written_holds_the_inputs_put_in_and_the_formulas_calculated` and `csv_book_written_is_the_text_with_the_inputs_put_in` in `sheetrs-compile` |
| What the compiled form leaves out (styles, number formats, validations, notes and their drawing, the relationships of the sheet) is in the XLSX that the artifact writes, the parts of the package as the embedded file held them. | `xlsx_book_written_carries_the_parts_of_the_package_as_the_file_held_them` in `sheetrs-compile` |
| A workbook that calculates with precision as shown keeps the number format of each cell that holds a number, a formula or a cell of an array formula, so that the program loaded from its payload reads and stores the numbers as shown, as the workbook does, whether the inputs change or every formula is calculated. | `compiled_form_calculates_with_precision_as_shown_as_the_workbook_does` in `sheetrs-compile` |
| The values of the cells of an array formula come back with it, and the cells are not waiting to be calculated. | `encoding_without_pruning_keeps_every_cell`, `a_model_is_decoded_with_its_sheets`, `a_model_is_decoded_with_the_places_of_its_cells`, `a_model_is_decoded_with_the_values_of_its_cells`, `a_model_is_decoded_with_the_formulas_of_its_cells`, `a_model_is_decoded_with_its_array_formulas`, `a_model_is_decoded_with_its_names`, `encoding_what_was_decoded_gives_the_same_bytes` and `a_run_that_changes_no_input_calculates_the_volatile_formulas_only`, `an_input_given_the_value_it_has_is_not_a_change`, `a_changed_input_calculates_the_formulas_it_feeds_through_others`, `a_changed_input_calculates_the_formulas_that_read_it`, `a_changed_input_does_not_calculate_a_volatile_formula_twice`, `two_changed_inputs_calculate_the_union_of_what_they_feed` in `sheetrs-compile` |
| The dependencies read back as the bytes they were written as; cut ones, ones that name more sheets than the workbook has and ones with bytes after the end are refused. | `a_changed_input_calculates_its_dependents_and_what_is_always_due` and `dependencies_that_name_more_sheets_than_the_workbook_has_are_refused`, `bytes_after_the_end_of_the_dependencies_are_refused` and `dependencies_cut_short_are_refused` in `sheetrs-calc` |

## Open defects

| Defect | Closes in | Depends on |
| --- | --- | --- |
| The locale of the calculation and the language of the text of the document are stored as tags of their locales, so a locale whose separators or symbols were set apart from its table is stored as its table. | compiler (localization and configuration) | The locale owns which of its parts the calculation reads. |
