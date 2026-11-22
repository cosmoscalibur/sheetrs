# Acceptance

A compiled workbook has to give what `LibreOffice` gives for the same workbook and the same inputs, and what the flow of a
runtime that opens the workbook gives. Three comparisons hold it.

- **Synthetic workbooks against the office.** The tests of `sheetrs-compile` build workbooks that cover formulas, references
  across sheets, defined names, array formulas, hidden rows, functions of the catalog and errors, compile them (with the
  detected manifest, and pruned to the first output), put in several sets of inputs and compare every output with the cells that
  the office calculates for the same sheets and inputs, to the bit or within `numeric_tolerances.tsv`. The workbooks that the
  office saves as XLSX and ODS are compiled with the file embedded, the office opens the same file (keeping the results it
  caches, as it does for a person) and puts the inputs in it, and the whole workbook that the artifact writes is compared too.
- **The runtime flow.** For each set of inputs the outputs of a compiled run are the same bytes as those of the flow that reads
  the workbook, puts the inputs in and calculates what is pending (`--from-book`).
- **The private books of production.** `scripts/bench-compile.sh measure <round>` compiles the two books of `dump` and seven
  of `motor usuario` (seed 7) with the detected manifest, runs them with the inputs of the book itself, with five numeric inputs
  moved by 1 % (picked with the seed) and with every numeric input moved by 1 %, and compares every cell with a formula
  against the office, which opens the same book, puts the same cells in and reads them. Those books have between 334 132 and
  1 281 531 formula cells, all of which are outputs of the detected manifest. Only counts are written.

## Observations

| Behaviour | Test |
| --- | --- |
| A compiled run gives what the office gives for the same inputs, in workbooks of each family of functions, with the detected manifest and pruned. | `inputs_finance`, `inputs_lookups`, `inputs_text_dates`, `inputs_math_arrays` and `inputs_chain_names_hidden` in `sheetrs-compile` (oracle) |
| The same for workbooks that the office wrote as XLSX and as ODS, compiled with the file embedded, whose whole workbook is the one the compiled run gives. | `book_finance_xlsx`, `book_finance_ods`, `book_lookups_xlsx`, `book_lookups_ods`, `book_text_dates_xlsx`, `book_text_dates_ods`, `book_chain_xlsx` and `book_chain_ods` in `sheetrs-compile` (oracle) |
| Every scenario changes some output, so none proves nothing. | the same tests (an assertion of each) |
| A compiled run is the same bytes as the runtime flow, for each set of inputs, in the 9 private books and the 3 sets of inputs. | `scripts/bench-compile.sh`, measured on private workbooks (27 of 27 runs identical); `compiled_run_is_the_runtime_flow` in `sheetrs-compile` |
| On the private books, with the inputs of the book itself, the cells that differ from the office are the volatile ones (8 in each of 4 books), 54 cells within 4 units of the last place in sums and maxima of one book, 5 in two others, and in the book of 1 281 531 formula cells 3 formulas that the office has and the reader does not and 4 texts of `TEXT`. | `scripts/bench-compile.sh`, measured on private workbooks |
| With five inputs moved, the compiled run differs from the office in cells of the same kinds and the same number as with none (0 to 62 per book). | same |
| With every numeric input moved, 6 of the 9 books give no difference but the volatile cells, the 3 cells above and one cell within 1e-12 or 4 units of the last place; three give 115 cells with another error value (`#DIV/0!` for `#N/A`, `Err:504`) and 24 to 54 with a number that differs by more than 1e-6. | same |
| The office calculating everything again (`calculateAll`) gives cells that differ from its own opened state in each of the books: the file keeps the results it caches, and the office keeps them when it opens it. A compiled run, like the office, keeps them. | same: the differences against a full calculation are 314 to 1 333 cells in books where the differences against the opened state are 0 to 62 |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| 3 formula cells of one book are formulas for the office and not for the reader, so the compiled workbook does not hold them. | M1 | The reader owns which cells it keeps as formulas; the compiled form holds what the reader gives. |
| 4 cells of `TEXT` of one book give another text. | M2 | The format codes of `TEXT` are the calculation of the formula crate. |
| 54 cells in one book (`SUM` and `MAX` over the same ranges) and a few more in four others differ by up to 4 units of the last place; the numeric policy accepts none for these functions. | M2 | The order in which the terms of a sum are added is the calculation of the formula crate. |
| With every numeric input moved, in three books 115 cells give `#DIV/0!` where the office gives `#N/A` or the reverse, or `Err:504`, and 24 to 54 cells that read them give another number. | M2 | Which error an expression with several arguments in error gives is decided by the calculation, which is not diagnosed to the function. |
