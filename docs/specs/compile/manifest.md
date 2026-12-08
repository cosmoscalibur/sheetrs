# Manifest

The manifest says which cells of a workbook are the inputs of the compiled one and which are its outputs. It is JSON of
version 2, written by `sheetrs manifest` for the inputs and outputs it detects, and read by `sheetrs compile --manifest`
once a person has narrowed it. It is also the first part of the payload of an artifact (`<program> --manifest` prints it).

```json
{
  "version": 2,
  "inputs":  [{"name": "rate", "ref": "Data!B1"}],
  "outputs": [{"name": "total", "ref": "Calc!A1:A3"}],
  "locale": "es-CO",
  "clock": "utc"
}
```

`locale` is optional (`en_US` without it): the locale in which the workbook is calculated when it is compiled, which the compiled
form keeps; `sheetrs compile --locale` wins over it. The field is added without a new version of the manifest, so a reader of this version that precedes it refuses a manifest that has it.

`clock` is optional (`"utc"` without it, and `"local"`): the clock of the system that `TODAY` and `NOW` read when the workbook is
compiled and when the compiled form runs without a given moment. `"utc"` is UTC, which every platform has, and `"local"` is the time
zone of the system where the calculation runs, which a WebAssembly runtime does not have (a calculation there that needs the clock
is an error, see [WebAssembly](wasm.md)); a value that is neither, a time zone and an offset among them, is refused. `sheetrs compile
--local` wins over it. The compiled form keeps the choice as part of its manifest, written out even when the default was taken, so
the program of an artifact has no option for it. The field is added without a new version of the manifest, as `locale` was.

`name` is optional (the reference names the entry then). An input takes any value, and the workbook is always pruned, so the
manifest has no type and no pruning flag; a file of version 1 is refused by its version. A reference is `Sheet!A1` or `Sheet!A1:B2`; a sheet name with anything
but letters, digits and `_` (or one that starts with a digit) is written between `'`, which a quote inside it doubles.

## Observations

| Behaviour | Test |
| --- | --- |
| The manifest reads back as it was written. | `manifest_json_roundtrip` in `sheetrs-compile` |
| A field that is not part of the format (`prune`, `type` and `sheets` among them), a version other than 2, a reference that is not a cell or a range and a name used twice (as a name or as a reference) are refused; a file of version 1 is refused by its version. | `manifest_rejects_unknown` in `sheetrs-compile` |
| A reference prints as it was written, with the corners in order; `A1`, `S!`, `S!A:A` (a whole column or row), `'S!A1` and a cell outside the sheet are refused. | `reference_parse_display_roundtrip` and `reference_rejects_bad_text` in `sheetrs-compile` |
| Without a declaration, every cell with a formula is an output and every constant that a formula reads, directly or through other formulas, is an input; labels and cells that no formula reads are not. | `detect_formulas_outputs_constants_inputs` in `sheetrs-compile` |
| Neighbouring cells are one entry: the cells of a column with a formula are a range, and so are the columns that have the same rows. | `detect_formulas_outputs_constants_inputs` in `sheetrs-compile` |
| A blank cell that a formula names by itself (`=B1+1` with `B1` empty) is an input; a blank cell inside a range is not. When a formula in the cone reads cells that its text does not name (`INDIRECT`, `OFFSET`), every constant of the workbook is an input. | `detect_blank_cells_and_unknown_reads` in `sheetrs-compile` |
| `clock` is `local` or `utc`, UTC when it is absent, and a time zone or an offset is refused; a compiled workbook runs with the clock of its manifest, and its payload states the clock, the default one included. | `manifest_clock_is_utc_unless_it_is_local`, `payload_states_its_clock` and `compiled_workbook_runs_with_the_clock_it_was_compiled_with` in `sheetrs-compile` |
| An input that holds a formula is refused when the workbook is compiled. | `bad_inputs_refused` in `sheetrs-compile` |
