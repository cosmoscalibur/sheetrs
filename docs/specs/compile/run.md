# Running a compiled workbook

A compiled workbook is the workbook as it is once opened and calculated: the compiler calculates what `LibreOffice` calculates
when it opens a file (the formulas the file does not trust, the volatile ones and those that read them), at the moment given by
`sheetrs compile --now` (the `now` of the manifest, the local clock without it), and keeps the results with the dependencies between the formulas. A
run puts the inputs in, calculates what depends on the inputs that changed, and gives the outputs.

- **What is calculated.** The formulas that read a changed cell, those that read them in turn, and the ones that are always
  pending: volatile formulas (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, ...), what reads them, and formulas that read each other.
  An input that is given the value it already has changes nothing. An input that is not given keeps the value it has, which is
  the one of the compiled workbook or the one of the last run.
- **Clock and seed.** `RunOptions::now` is a `Now` (`local`, `utc`, an offset, a timestamp or a serial date), and without it
  `TODAY` and `NOW` give the `now` that the manifest kept when the workbook was compiled, or the local clock (see
  [the manifest](manifest.md); on WebAssembly the local clock reads UTC and warns, see [WebAssembly](wasm.md)); `seed` is the seed
  of the random functions, and with both given a run reproduces. The compiler fixes them (`compile --now` and `compile
  --seed`, or `now` and `seed` of the manifest), so the artifact and the runtime have no option for them; `sheetrs run` takes
  `--now` and `--seed`, which win over the manifest. The locale is fixed when the workbook is compiled (see [the command
  line](cli.md)). With a timestamp or a serial date, every call of `NOW`
  and `TODAY` gives the moment; with a clock, each call reads it.
- **Input data.** A JSON object from a name or a reference to a value: a number, a boolean, a text, `null` for an empty cell or
  `{"error": "#N/A"}`; a range takes a list of rows (a flat list for one row or one column). A reference inside the rectangle
  of an input is an input (`Data!A2` for the input `Data!A1:A3`). `{"inputs": {...}}` is read as the object it holds. An input
  takes any value; the manifest has no type for it.
- **Output data.** `{"version": 1, "outputs": {...}}`: a cell is a value, a range a list of rows; an empty cell is `null`, an
  error `{"error": "#DIV/0!"}`, a boolean `true` or `false`. Numbers are written with the shortest text that reads back as the
  same bits.
- **`--all`** of `compile` and of `sheetrs run` (or `all` in the manifest) calculates every formula, as a forced calculation
  does, and not only what the inputs change, the volatile formulas and those that read them; the compiled form and
  `sheetrs run` on the book give the same bytes in both modes. In a compiled form it is fixed by the compilation: every run
  calculates everything.
- **`--report`** prints how many formulas the run calculated, to the standard error.
- **The embedded workbook.** Only the compiler reads a book. With `--embed-book` the artifact carries the original file as
  the template of the book it writes, and nothing is pruned from its compiled form, since every cell of the template takes its
  value from it. `--output-book FILE` writes the template, in the format of the embedded book (a file of another extension is refused),
  with the values of the compiled run laid over it; the
  data output (`--output`) and the book come from that one run. Without `--embed-book` the artifact gives data output only
  and refuses `--output-book`. An artifact reads no workbook from a path. A delimited text file holds one sheet, so a workbook
  of several is written as one file for each, named as the office names the files when it exports every sheet
  (`out-Sheet1.csv`, `out-Sheet2.csv`), with each `/` and `\` of the name of a sheet written as `_` so that the name
  does not make a directory; a workbook of one sheet is written to the path itself. The options of the export
  are those the dialog of the office starts with (see [CSV writing](../io/csv/write.md)).

## Observations

| Behaviour | Test |
| --- | --- |
| A run calculates the outputs from the inputs it is given: a sum, a product of it and a named rate, a text from a condition on it, an error value and an array formula, for a workbook compiled with detection. | `a_run_gives_a_range_output_as_a_table`, `a_run_gives_the_error_of_a_formula_as_an_output`, `a_run_gives_a_cell_output_calculated_from_its_inputs`, `a_run_gives_the_cells_of_an_array_formula_as_a_table` in `sheetrs-compile` |
| Only the formulas that depend on a changed input are calculated, plus the volatile ones and what reads them: a run with no change calculates only those, an input given its own value changes nothing, and two inputs together calculate the union of what they feed. | `a_run_that_changes_no_input_calculates_the_volatile_formulas_only`, `an_input_given_the_value_it_has_is_not_a_change`, `a_changed_input_calculates_the_formulas_it_feeds_through_others`, `a_changed_input_calculates_the_formulas_that_read_it`, `a_changed_input_does_not_calculate_a_volatile_formula_twice`, `two_changed_inputs_calculate_the_union_of_what_they_feed` in `sheetrs-compile` and `a_changed_input_calculates_its_dependents_and_what_is_always_due` in `sheetrs-calc` |
| A compiled run of the workbook it embeds gives the values that the formulas define for each set of inputs, and an input that a set leaves out has the value of the workbook. | `a_compiled_run_gives_the_values_the_formulas_define_for_each_set_of_inputs` in `sheetrs-compile` |
| The dependencies come back as the same bytes, and cut ones are refused. | `a_changed_input_calculates_its_dependents_and_what_is_always_due` and `dependencies_that_name_more_sheets_than_the_workbook_has_are_refused`, `bytes_after_the_end_of_the_dependencies_are_refused` and `dependencies_cut_short_are_refused` in `sheetrs-calc` |
| With iteration on, a loop is pending in every run, and the compiled run (also a second run in the same program) gives the fixed point of the loop to within the minimum change. | `a_compiled_run_with_iteration_gives_the_fixed_point_of_the_loop` in `sheetrs-compile` |
| With a timestamp or a serial date and the seed given, a run reproduces; another seed changes `RAND`. | `today_takes_the_clock_that_is_injected`, `now_minus_today_gives_the_time_of_the_clock_that_is_injected`, `the_same_clock_and_seed_give_the_same_run`, `another_seed_gives_another_rand` in `sheetrs-compile` |
| Input data is read in each of its forms and refused when it is not an object of values; output data is written as specified. | `input_json_reads_a_cell_of_each_scalar`, `input_json_reads_a_list_as_a_row_of_a_range`, `input_json_reads_a_list_of_lists_as_the_rows_of_a_range`, `input_json_reads_the_inputs_wrapped_in_an_object`, `input_json_that_is_not_an_object_of_cells_is_refused` and `outputs_are_written_as_json` in `sheetrs-compile` |
| A value for something that is not an input, or with the wrong shape, is refused; a stretch of the rectangle of an input is an input, and the values the inputs have are input data that changes nothing. | `an_input_that_names_no_sheet_is_refused`, `an_input_of_the_wrong_shape_is_refused`, `an_input_that_is_a_cell_with_a_formula_is_refused` and `a_cell_of_an_input_range_is_an_input`, `a_stretch_that_is_not_in_an_input_range_is_refused`, `the_values_the_inputs_have_are_the_input_data_of_a_run_that_changes_nothing` in `sheetrs-compile` |
| JSON goes in and out of a run. | `json_in_out` in `sheetrs-compile` |
| The embedded workbook is written, in XLSX and as delimited text, with the inputs applied; an artifact without it refuses. | `an_embedded_book_is_written_with_the_inputs_given` and `a_payload_without_an_embedded_book_refuses_to_write_one` in `sheetrs-compile` |
| The book written holds every formula calculated, also those that no declared output reads, and an input given empty is empty in it. | `book_written_has_every_formula_calculated` and `input_given_empty_is_empty_in_the_book_written` in `sheetrs-compile` |
| An artifact and `sheetrs run` of the book it was compiled from give the same data output. | `an_artifact_and_a_run_of_its_book_give_the_same_outputs` in `sheetrs-cli` |
| The book and the data output of an artifact run come from one run. | `an_artifact_writes_the_outputs_of_a_run_that_writes_the_book`, `an_artifact_writes_the_book_of_a_run_that_writes_the_outputs` in `sheetrs-cli` |
| The outputs of a compiled run and of the whole workbook written from the embedded one are the bytes that the workbook gives without compiling it, for the same inputs, for workbooks built by the engine and for XLSX and ODS files it wrote. | `financial_compiled_run_matches_the_workbook`, `lookups_compiled_run_matches_the_workbook`, `texts_and_dates_compiled_run_matches_the_workbook`, `math_and_arrays_compiled_run_matches_the_workbook`, `chains_names_and_hidden_rows_compiled_run_matches_the_workbook` and the tests of an XLSX or ODS file of them (`*_xlsx_file_compiled_run_matches_the_workbook`, `*_ods_file_compiled_run_matches_the_workbook`) in `sheetrs-compile` |
