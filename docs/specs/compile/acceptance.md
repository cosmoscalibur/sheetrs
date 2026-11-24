# Acceptance

A compiled workbook has to give what the same workbook gives without compiling it: the workbook read, the inputs put in and
what is pending calculated, which is the flow of a runtime that opens the file. The reference is `SheetRS` without the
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
  one of the flow that opens the book (`--from-book`), byte by byte. Only counts are written.

## Observations

| Behaviour | Test |
| --- | --- |
| A compiled run gives the bytes that the workbook gives without compiling it for the same inputs, in workbooks of each family of functions, with the detected manifest and with only the first output. | `equiv_finance`, `equiv_lookups`, `equiv_text_dates`, `equiv_math_arrays` and `equiv_chain_names_hidden` in `sheetrs-compile` |
| The same for workbooks that the engine wrote as XLSX and as ODS with their results cached, compiled with the file embedded, whose whole workbook is the one the compiled run gives. | `file_finance_xlsx`, `file_finance_ods`, `file_lookups_xlsx`, `file_lookups_ods`, `file_text_dates_xlsx`, `file_text_dates_ods`, `file_chain_xlsx` and `file_chain_ods` in `sheetrs-compile` |
| The same for formulas that test whether other cells hold formulas, which the compiler keeps. | `equiv_formula_probes` in `sheetrs-compile` |
| Every scenario changes some output, so none proves nothing. | the same tests (an assertion of each) |
| A compiled run is the same bytes as the runtime flow, with a loop under iteration and in a second run of the same program. | `compiled_run_is_the_runtime_flow` and `iteration_compiled_run_is_the_runtime_flow` in `sheetrs-compile` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The comparison on the private books has not been measured since the pruning became the only one and the criterion became the workbook without compiling. | M4 | `scripts/bench-compile.sh` is a heavy job that waits for its turn; the synthetic workbooks above are what is measured. |
