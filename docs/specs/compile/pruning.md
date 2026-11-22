# Pruning

The compiled workbook keeps the cells of the outputs, the cells of the inputs and every cell that an output reads, directly
or through other formulas (the cone of the outputs, found with the dependencies of `sheetrs-calc`). What the cone does not
reach is dropped: constants that no formula reads, which are the presentation of the workbook, and formulas that no output
depends on.

Without a manifest the compiler detects the inputs and outputs and does not prune: it keeps every cell. A manifest prunes
unless it says `"prune": false`; `sheetrs compile --prune` prunes with the detected manifest, which drops only the
constants that no formula reads.

## Observations

| Behaviour | Test |
| --- | --- |
| A compilation with no manifest keeps every cell. | `run_matches_direct_calculation` and `model_roundtrip` in `sheetrs-compile` |
| With declared outputs, the outputs, what they read and the declared inputs stay; the presentation, the formulas that no output reads and the cells of sheets nothing reads go, and the sheets stay. The outputs that remain have the values of the whole workbook. | `declared_outputs_prune_unread` in `sheetrs-compile` |
| An array formula stays whole when one of its cells stays, with what it reads. | `array_formula_whole` in `sheetrs-compile` |
| When a formula reads cells through `INDIRECT` or `OFFSET`, the references of the cone do not tell what it reads: the compiler keeps every cell and says so. | `indirect_stops_pruning` in `sheetrs-compile` |
| The hidden rows of each sheet stay, because `SUBTOTAL` and `AGGREGATE` skip them. | `hidden_rows_kept` in `sheetrs-compile` |
| The pruned workbook gives what `LibreOffice` gives for the same inputs, for the first output of each synthetic workbook. | `inputs_finance`, `inputs_lookups`, `inputs_text_dates`, `inputs_math_arrays` and `inputs_chain_names_hidden` in `sheetrs-compile` (oracle) |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A workbook with one `INDIRECT` or `OFFSET` anywhere in the cone of the outputs is not pruned at all. All the private books have `OFFSET` (360 formulas in each of the two measured for this), and the detected manifest makes every formula an output, so pruning with it keeps every cell of the 9 books. | M8 | A finer rule would keep the cells that those functions can reach (the rectangle of their base reference plus the offsets that the constants of the formula allow), which is a measure of how much a real workbook gains. |
| The cone is found with the formulas the dependency graph reads; the compiler also keeps every cell when the text of a formula in the cone is not read by the parser. | M2 | The parser owns which texts it reads. |
| Pruning does not keep the cells that a formula only names for their place (`ISFORMULA(B5)`, `ROW(B5)`), because they are not in the rectangles that the cone reports; a formula that is always pending and tests such a cell can then differ from the unpruned workbook. | M4 | The cone of `sheetrs-calc` leaves the places apart (they are not read values); adding them to the kept cells is a change of the cone that no workbook measured needs. |
