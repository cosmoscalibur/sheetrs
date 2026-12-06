# Formulas

What `LibreOffice` 26.8 does with the text of a formula and with what it calculates. The inputs
are in `crates/sheetrs-testkit/data/formula_inputs.txt`, in the grammar of XLSX, and the table of
what the oracle observed of each is `formula_observations.tsv` next to it: the input, the text
saved in XLSX, the text saved in ODS and the value, separated by tabs. The table is what the parser,
the printer and the evaluator are checked against, with or without the oracle.

| Page | Covers |
| --- | --- |
| [text](text.md) | How a formula is read and written in XLSX and in ODS |
| [recalculation](recalculation.md) | What is calculated again in a workbook, and in what order |
| [volatile](volatile.md) | The functions that read what is outside the document or are calculated again when the workbook loads: `NOW`, `RAND`, `INFO`, `CELL` |
| [values](values.md) | What a formula calculates: coercions, comparisons, rounding and errors |
| [profile](profile.md) | Time and memory of parse, print and calculation on the books of production, against the office |
| [solver](solver.md) | The solvers that the office offers and what they give on a linear problem |

The functions to calculate are chosen by their use in the private workbooks, counted with
`crates/sheetrs-xlsx/examples/function_census.rs`, which prints the number of workbooks and cells that
call each function and nothing else of their content.
