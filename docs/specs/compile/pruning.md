# Pruning

There is one pruning, and every compilation does it. The compiled workbook keeps the cells of the outputs, the cells of the
inputs and every cell that an output reads, directly or through other formulas (the cone of the outputs, found with the
dependencies of `sheetrs-calc`). What the cone does not reach is dropped: constants that no formula reads, which are the
presentation of the workbook, formulas that no output depends on and the sheets that hold none of what stays.

Without a manifest the compiler detects the inputs and outputs, and the pruning with the detected manifest drops only the
constants that no formula reads and the sheets that hold only those. `sheetrs compile --manifest` prunes to the declared
outputs. `sheetrs compile` has no flag for pruning.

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
| `INDIRECT` or `OFFSET`, or a formula in the cone that the parser does not read | Every cell stays and the compiler warns. |
| A defined name, or a formula that mentions `SHEETS` or `INFO`, that the parser does not read | Every cell stays and the compiler warns. |

A formula that mentions neither `SHEETS` nor `INFO` is not read again by the compiler: the cone already read it.

## Observations

| Behaviour | Test |
| --- | --- |
| A compilation with no manifest drops the constants that no formula reads and the sheet that holds only those, and keeps what the detected inputs and outputs name. | `detected_prunes_presentation` in `sheetrs-compile` |
| With declared outputs, the outputs, what they read and the declared inputs stay; the presentation, the formulas that no output reads and the sheets nothing reads go. The outputs that remain have the values of the whole workbook. | `declared_outputs_prune_unread` in `sheetrs-compile` |
| A sheet between two that stay goes when no formula observes positions, and the compiled run gives the same value. | `middle_sheet_dropped` in `sheetrs-compile` |
| A defined name of a sheet that stays follows it to its new place, and one of a sheet that goes is dropped. | `name_of_dropped_sheet_goes` in `sheetrs-compile` |
| A sheet that a reference across sheets spans (`S1:S3!A1`) stays, with its cells that the reference reads. | `span_keeps_sheets` in `sheetrs-compile` |
| A formula that counts the sheets (`SHEETS()`) keeps every sheet, and the compiled run gives the count of the workbook; `SHEETS` with a reference keeps the sheets of the reference and drops the one after them. | `sheets_count_keeps_all` in `sheetrs-compile` |
| A defined name that counts the sheets keeps every sheet; a call is found after a text that holds the name of the function and a sheet name with a quote. | `names_that_probe_keep_what_they_cannot_tell` and `counting_call_is_found_by_the_parser` in `sheetrs-compile` |
| A formula that tests whether another cell holds a formula or reads its formula (`_xlfn.ISFORMULA`, `_xlfn.FORMULATEXT`, in any case and with spaces before the argument) keeps that cell with its formula and nothing it reads, and the compiled run gives the answers of the workbook. | `formula_probe_keeps_the_probed_cell` in `sheetrs-compile` |
| A sheet that only `ROWS`, `COLUMNS`, `ROW` or `COLUMN` name, after the last sheet that a value is read from, stays. | `sheet_named_only_for_its_place_stays` in `sheetrs-compile` |
| A defined name that looks at formulas keeps every cell and warns. | `names_that_probe_keep_what_they_cannot_tell` in `sheetrs-compile` |
| The compiled run gives what the workbook gives without compiling it for formulas that test other cells with `ISFORMULA`, `FORMULATEXT`, `ROW` or `ROWS`, with only the outputs that read them declared, built by the engine and written and read as XLSX and as ODS. | `equiv_formula_probes`, `file_formula_probes_xlsx` and `file_formula_probes_ods` in `sheetrs-compile` |
| When a formula in the cone calls `SHEET`, the sheets before the last one that stays stay, emptied, and `SHEET` gives the position it had. | `sheet_position_kept` in `sheetrs-compile` |
| An array formula stays whole when one of its cells stays, with what it reads. | `array_formula_whole` in `sheetrs-compile` |
| When a formula reads cells through `INDIRECT` or `OFFSET`, the references of the cone do not tell what it reads: the compiler keeps every cell and every sheet, and says so. | `indirect_stops_pruning` in `sheetrs-compile` |
| The hidden rows of each sheet that stays stay, because `SUBTOTAL` and `AGGREGATE` skip them. | `hidden_rows_kept` in `sheetrs-compile` |
| The pruned workbook gives what the same workbook gives without compiling it, for each synthetic workbook with its detected outputs and with only its first output. | `equiv_finance`, `equiv_lookups`, `equiv_text_dates`, `equiv_math_arrays` and `equiv_chain_names_hidden` in `sheetrs-compile` |
| `sheetrs compile` prunes with no flag, and the flag `--prune` is no longer an option. | `compile_prunes_no_prune_flag` in `sheetrs-cli` |

## Open defects

| Defect | Closes in | Depends on |
| --- | --- | --- |
| A workbook with one `INDIRECT` or `OFFSET` anywhere in the cone of the outputs is not pruned at all, and the detected manifest makes every formula an output, so a book with one such formula keeps every cell. | M8 | A measure of how much a real workbook gains from keeping only the cells that those functions can reach (the rectangle of their base reference plus the offsets that the constants of the formula allow). |
| A place rectangle (`ROW(A:A)`, `ROWS(Aux!A1:A100000)`) keeps the cells it holds, constants included, though only the sheet and the formulas are needed. | M8 | `Cone::places` of `sheetrs-calc` (M2) saying which call named each rectangle, so that only `ISFORMULA` and `FORMULA` keep cells. |
