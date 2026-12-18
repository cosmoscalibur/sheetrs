# Acceptance

A compiled workbook has to give what the same workbook gives without compiling it: the workbook read, the inputs put in and
what is pending calculated, which is what `sheetrs run` does with a book (the flow of a runtime that opens the file). The reference is `SheetRS` without the
compiler, not `LibreOffice`. Two comparisons hold the compiler.

- **Synthetic workbooks against the workbook without compiling.** The tests of `sheetrs-compile` build workbooks that cover
  formulas, references across sheets, defined names, array formulas, hidden rows, functions of the catalog and errors, compile
  them (with the detected manifest, and with only its first output, so that the pruning drops the rest), put in several sets
  of inputs and compare the outputs of the compiled run with those of `reference_run` on the workbook as it was before compiling,
  byte by byte. The workbooks that the engine writes as XLSX and ODS are compiled with the file embedded, and the whole workbook
  that the artifact writes is compared with the outputs too.
- **The private books of production.** `scripts/bench-compile.sh measure <round>` compiles the two books of `dump` and seven
  of `motor usuario` (seed 7) with the detected manifest, runs them with the inputs of the book itself, with five numeric inputs
  moved by 1 % (picked with the seed) and with every numeric input moved by 1 %, and compares the output of each run with the
  one of `sheetrs run` on the book, byte by byte. Only counts are written.

## Observations

| Behaviour | Test |
| --- | --- |
| A compiled run gives the bytes that the workbook gives without compiling it for the same inputs, in workbooks of each family of functions, with the detected manifest and with only the first output. | `equiv_finance`, `equiv_lookups`, `equiv_text_dates`, `equiv_math_arrays` and `equiv_chain_names_hidden` in `sheetrs-compile` |
| The same for workbooks that the engine wrote as XLSX and as ODS with their results cached, compiled with the file embedded, whose whole workbook is the one the compiled run gives. | `file_finance_xlsx`, `file_finance_ods`, `file_lookups_xlsx`, `file_lookups_ods`, `file_text_dates_xlsx`, `file_text_dates_ods`, `file_chain_xlsx` and `file_chain_ods` in `sheetrs-compile` |
| The same for formulas that test whether other cells hold formulas or read their formula, or name their place, whose cells the compiler keeps, built by the engine and written and read as XLSX and as ODS. | `equiv_formula_probes`, `file_formula_probes_xlsx` and `file_formula_probes_ods` in `sheetrs-compile` |
| A data table of XLSX, which the reader makes formulas of, gives the formula it substitutes into evaluated at each value of its axis, also when the table, the cell it substitutes and its axis are moved, pruned to the table. | `compiled_data_table_gives_the_formula_at_each_axis_value` in `sheetrs-compile` |
| Calculating every formula (`--all`) gives the same bytes in the compiled form and in the flow that opens the book, for every scenario of the synthetic books (built, XLSX and ODS), and calculates every formula of the program. | `a_compiled_run_that_calculates_everything_gives_the_values_the_formulas_define` in `sheetrs-compile`, and the check of every `equiv_*` and `file_*` test |
| The book that the artifact writes holds the inputs put in and every formula that reads them calculated, in XLSX, ODS and delimited text; the styles, validations, notes and other parts of the package that the compiled form leaves out are in the XLSX as the file held them. | `xlsx_book_written_holds_the_inputs_put_in_and_the_formulas_calculated`, `ods_book_written_holds_the_inputs_put_in_and_the_formulas_calculated`, `csv_book_written_is_the_text_with_the_inputs_put_in` and `xlsx_book_written_carries_what_the_compiled_form_leaves_out` in `sheetrs-compile` |
| The workbook that the artifact writes out of the embedded file keeps the number format of a cell, with the inputs put in. | `embedded_book_keeps_number_formats` in `sheetrs-compile` |
| The workbook that the artifact writes out of the embedded file keeps the data validations of its sheets. | `embedded_book_keeps_data_validations` in `sheetrs-compile` |
| The compiled runs of the nine private books (detected manifest; the inputs of the book, five numeric inputs moved and every numeric input moved) are the same bytes as the runs of the flow that opens the book: 27 of 27. Every book holds a formula that reads through `INDIRECT` or `OFFSET`, so none is pruned and every constant is an input. | `scripts/bench-compile.sh measure` |
| Every scenario changes some output, so none proves nothing. | the same tests (an assertion of each) |
| A compiled run gives the values that the formulas define, and with a loop under iteration its fixed point, also in a second run of the same program. | `a_compiled_run_gives_the_values_the_formulas_define_for_each_set_of_inputs` and `a_compiled_run_with_iteration_gives_the_fixed_point_of_the_loop` in `sheetrs-compile` |
| The values that the formulas of each family define (lookups, texts and dates, mathematics and arrays, chains with hidden rows, probes of formulas, finance) are the ones a compiled run gives, built by the engine and, for lookups and for texts and dates, written and read as XLSX and as ODS. | `compiled_lookups_give_the_defined_values`, `compiled_texts_and_dates_give_the_defined_values`, `compiled_math_gives_the_defined_values`, `compiled_chain_gives_the_defined_values`, `compiled_probes_give_the_defined_values`, `compiled_finance_gives_the_defined_values` and their `of_an_xlsx_file` and `of_an_ods_file` variants in `sheetrs-compile` |
