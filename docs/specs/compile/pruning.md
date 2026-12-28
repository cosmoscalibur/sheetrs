# Pruning

There is one pruning, and every compilation does it. The compiled workbook keeps the cells of the outputs, the cells of the
inputs and every cell that an output reads, directly or through other formulas (the cone of the outputs, found with the
dependencies of `sheetrs-calc`). What the cone does not reach is dropped: constants that no formula reads, which are the
presentation of the workbook, formulas that no output depends on and the sheets that hold none of what stays.

Without a manifest the compiler detects the inputs and outputs, and the pruning with the detected manifest drops only the
constants that no formula reads and the sheets that hold only those. `sheetrs compile --manifest` prunes to the declared
outputs. `sheetrs compile` has no flag for pruning. A compilation that embeds the book (`--embed-book`) prunes nothing: the
book it writes holds every formula calculated.

`sheets` is not part of the manifest: which sheets stay is decided here and a manifest cannot choose them.

A sheet that stays keeps its order among the others. Its position is kept as well when a formula in the cone looks at where
sheets are or at anything else that its references do not tell (`SHEET`, `ROW`, a volatile function): then every sheet before
the last one that stays stays too, emptied of what nothing reads, so that `SHEET` and the references across sheets give what
they gave. Otherwise the sheets that go move the position of those after them, which no formula observes. A sheet that a
reference across sheets spans (`Sheet1:Sheet3!A1`) stays, and a defined name of a sheet that goes goes with it; the names of
the sheets that stay follow them to their new place.

A cell that a formula of the cone names only for its place (`ROW`, `COLUMN`, `ROWS`, `COLUMNS`) or for the formula it holds
(`ISFORMULA`, `FORMULA`, which XLSX spells `_xlfn.ISFORMULA` and `_xlfn.FORMULATEXT`) is not read, and the cone of `sheetrs-calc`
lists it apart (`Cone::places`). Those rectangles stay with the cells they hold, formulas included, and so do their sheets;
what a formula in a rectangle reads does not stay for that reason.

## What the compiler asks the parser

The functions that decide what stays are found in the syntax tree of each formula that stays and of each defined name, not in
its text, so every spelling of a function is one call and a function name inside a text or a sheet name is not a call.

| What is found | What the compiler does |
| --- | --- |
| `SHEETS()` with no argument, or `INFO`, in a formula that stays or in a name | Every sheet stays. |
| `ISFORMULA` or `FORMULA` in the expression of a defined name | Every cell stays and the compiler warns: the cone does not follow a name into the places it names. |
| `OFFSET` in a formula of the cone, or in a name it calls, from a reference | The whole sheet of the reference stays, with what its formulas read: `OFFSET` does not leave that sheet. The reference is one written in the formula, a range or union of them, an `OFFSET` or `INDEX` of one, or a defined name that is one. |
| `INDIRECT`, or `OFFSET` from anything else (`IF`, `CHOOSE`, a name that a `LET` binds), in a formula of the cone or a name it calls | Every cell stays and the compiler warns: no sheet bounds what they read. |
| A formula or a defined name that the parser does not read | It calls nothing: it is an error value like any other (see [calculation](../ops/calculate.md)), the pruning is as usual, and the compiler warns that cells that stay hold an error value. |

A formula that mentions neither `SHEETS` nor `INFO` is not read again by the compiler: the cone already read it.

## Observations

| Behaviour | Test |
| --- | --- |
| A compilation with no manifest drops the constants that no formula reads and the sheet that holds only those, and keeps what the detected inputs and outputs name. | `detected_outputs_prune_what_only_presents` in `sheetrs-compile` |
| With declared outputs, the outputs, what they read and the declared inputs stay; the presentation, the formulas that no output reads and the sheets nothing reads go. The outputs that remain have the values of the whole workbook. | `declared_outputs_keep_the_output_and_what_it_reads`, `declared_outputs_keep_the_declared_inputs`, `declared_outputs_prune_the_presentation`, `declared_outputs_prune_the_other_formulas`, `declared_outputs_drop_the_sheet_nothing_reads`, `an_input_answers_to_its_name`, `an_input_answers_to_its_reference` in `sheetrs-compile` |
| A sheet between two that stay goes when no formula observes positions, and the compiled run gives the same value. | `a_middle_sheet_that_no_output_reads_is_dropped` in `sheetrs-compile` |
| A defined name of a sheet that stays follows it to its new place, and one of a sheet that goes is dropped. | `the_names_of_a_dropped_sheet_are_dropped_with_it` in `sheetrs-compile` |
| A sheet that a reference across sheets spans (`S1:S3!A1`) stays, with its cells that the reference reads. | `a_range_of_sheets_keeps_the_sheets_between_its_ends` in `sheetrs-compile` |
| A formula that counts the sheets (`SHEETS()`) keeps every sheet, and the compiled run gives the count of the workbook; `SHEETS` with a reference keeps the sheets of the reference and drops the one after them. | `a_call_that_counts_the_sheets_keeps_all_of_them` in `sheetrs-compile` |
| A defined name that counts the sheets keeps every sheet; a call is found after a text that holds the name of the function and a sheet name with a quote. | `a_name_that_probes_formulas_keeps_every_cell`, `a_name_that_probes_formulas_warns`, `a_name_that_probes_formulas_gives_the_value_it_defines`, `a_name_that_counts_the_sheets_keeps_them` and `counting_call_is_found_by_the_parser` in `sheetrs-compile` |
| A formula that tests whether another cell holds a formula or reads its formula (`_xlfn.ISFORMULA`, `_xlfn.FORMULATEXT`, in any case and with spaces before the argument) keeps that cell with its formula and nothing it reads, and the compiled run gives the answers of the workbook. | `a_formula_probe_keeps_the_probed_cell_with_its_formula`, `a_formula_probe_drops_what_the_probed_formula_reads`, `a_formula_probe_drops_the_sheet_nothing_names`, `a_formula_probe_gives_no_warning`, `a_formula_probe_gives_the_result_that_the_probe_defines` in `sheetrs-compile` |
| A sheet that only `ROWS`, `COLUMNS`, `ROW` or `COLUMN` name, after the last sheet that a value is read from, stays. | `sheet_named_only_for_its_place_stays` in `sheetrs-compile` |
| A defined name that looks at formulas keeps every cell and warns. | `a_name_that_probes_formulas_keeps_every_cell`, `a_name_that_probes_formulas_warns`, `a_name_that_probes_formulas_gives_the_value_it_defines`, `a_name_that_counts_the_sheets_keeps_them` in `sheetrs-compile` |
| The compiled run gives what the workbook gives without compiling it for formulas that test other cells with `ISFORMULA`, `FORMULATEXT`, `ROW` or `ROWS`, with only the outputs that read them declared, built by the engine and written and read as XLSX and as ODS. | `formula_probes_compiled_run_matches_the_workbook`, `formula_probes_xlsx_file_compiled_run_matches_the_workbook` and `formula_probes_ods_file_compiled_run_matches_the_workbook` in `sheetrs-compile` |
| When a formula in the cone calls `SHEET`, the sheets before the last one that stays stay, emptied, and `SHEET` gives the position it had. | `a_call_that_gives_the_position_of_a_sheet_keeps_its_place` in `sheetrs-compile` |
| An array formula stays whole when one of its cells stays, with what it reads. | `an_array_formula_is_kept_whole` in `sheetrs-compile` |
| When a formula reads cells through `INDIRECT`, the references of the cone do not tell what it reads: the compiler keeps every cell and every sheet, and says so. | `a_formula_that_calls_indirect_stops_the_pruning` in `sheetrs-compile` |
| `OFFSET` keeps the whole sheet of its reference, also through names, and the rest is pruned; from something that is not a reference every cell stays. The compiled run reads the cells it moves to. | `offset_keeps_the_whole_sheet_of_its_reference`, `offset_drops_what_is_not_read_in_the_other_sheets`, `offset_from_a_name_and_a_name_that_calls_offset_keep_the_sheet_of_the_reference`, `offset_from_an_index_a_range_or_sheets_in_a_run_keeps_their_sheets`, `offset_from_a_name_without_a_sheet_keeps_the_sheet_of_the_formula`, `offset_from_what_is_not_a_reference_keeps_every_cell`, `offset_from_a_name_that_a_let_binds_keeps_every_cell`, `a_name_that_reads_itself_or_a_long_chain_of_names_does_not_stop_the_pruning` and `a_compiled_offset_gives_the_cell_it_moves_to` in `sheetrs-compile` |
| The hidden rows of each sheet that stays stay, because `SUBTOTAL` and `AGGREGATE` skip them. | `hidden_rows_are_kept_by_compilation` in `sheetrs-compile` |
| The pruned workbook gives what the same workbook gives without compiling it, for each synthetic workbook with its detected outputs and with only its first output. | `financial_compiled_run_matches_the_workbook`, `lookups_compiled_run_matches_the_workbook`, `texts_and_dates_compiled_run_matches_the_workbook`, `math_and_arrays_compiled_run_matches_the_workbook` and `chains_names_and_hidden_rows_compiled_run_matches_the_workbook` in `sheetrs-compile` |
| A formula that the parser does not read is an error value that does not keep every cell, and the compiler warns that cells that stay hold an error value; with none there is no warning. | `unreadable_formula_is_an_error_value_that_is_warned` and `no_error_values_no_warning` in `sheetrs-compile` |
| `sheetrs compile` prunes with no flag, and `--prune` is refused. | `compile_refuses_the_prune_flag` in `sheetrs-cli` |
