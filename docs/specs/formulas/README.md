# Formulas

What `LibreOffice` 26.8 does with the text of a formula and with what it calculates. The inputs
are in `crates/sheetrs-testkit/data/formula_inputs.txt`, in the grammar of XLSX, and the table of
what the oracle observed of each is `formula_observations.tsv` next to it: the input, the text
saved in XLSX, the text saved in ODS and the value, separated by tabs. The table is what the parser,
the printer and the evaluator are checked against, with or without the oracle.

| Page | Covers |
| --- | --- |
| [text](text.md) | How a formula is read and written in XLSX and in ODS |
| [values](values.md) | What a formula calculates: coercions, comparisons, rounding and errors |
