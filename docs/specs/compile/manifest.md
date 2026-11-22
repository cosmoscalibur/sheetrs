# Manifest

The manifest says which cells of a workbook are the inputs of the compiled one and which are its outputs. It is JSON of
version 1, written by `sheetrs inspect` for the inputs and outputs it detects, and read by `sheetrs compile --manifest`
once a person has narrowed it. It is also the first part of the payload of an artifact (`<program> --manifest` prints it).

```json
{
  "version": 1,
  "prune": true,
  "sheets": ["Data", "Calc"],
  "inputs":  [{"name": "rate", "ref": "Data!B1", "type": "number"}],
  "outputs": [{"name": "total", "ref": "Calc!A1:A3"}]
}
```

`name` is optional (the reference names the entry then), `type` is `number`, `text`, `bool` or `any` (the default), and
`prune` is `true` unless the file says otherwise. A reference is `Sheet!A1` or `Sheet!A1:B2`; a sheet name with anything
but letters, digits and `_` (or one that starts with a digit) is written between `'`, which a quote inside it doubles.
`sheets` lists the sheets of the compiled workbook, in order; the compiler writes it.

## Observations

| Behaviour | Test |
| --- | --- |
| The manifest reads back as it was written. | `manifest_json_roundtrip` in `sheetrs-compile` |
| A field that is not part of the format, a version other than 1, a reference that is not a cell or a range and a name used twice (as a name or as a reference) are refused. | `manifest_rejects_unknown` in `sheetrs-compile` |
| A reference prints as it was written, with the corners in order; `A1`, `S!`, `S!A:A` (a whole column or row), `'S!A1` and a cell outside the sheet are refused. | `reference_parse_display_roundtrip` and `reference_rejects_bad_text` in `sheetrs-compile` |
| Without a declaration, every cell with a formula is an output and every constant that a formula reads, directly or through other formulas, is an input; labels and cells that no formula reads are not. | `detect_formulas_outputs_constants_inputs` in `sheetrs-compile` |
| Neighbouring cells of the same kind are one entry: the cells of a column with a formula are a range, and so are the columns that have the same rows. A constant is `number`, `text` or `bool` by what it holds. | same |
| An input that holds a formula is refused when the workbook is compiled. | `bad_inputs_refused` in `sheetrs-compile` |
| A sheet is never dropped from the compiled workbook; `sheets` lists them all. | `declared_outputs_prune_unread` in `sheetrs-compile` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The list `sheets` is written but not read: editing it does not drop or keep sheets. | M4 | A dropped sheet moves the position of the others, which `SHEET`, references across sheets and the scope of names read, so the compiler keeps them all; a rule that drops a sheet and rewrites those uses is not decided. |
| The detection does not list as inputs the constants that formulas read through `INDIRECT` or `OFFSET` or from a formula whose text is not read, nor the blank cells that formulas read, and it does not warn. | M4 | The cone says that such reads exist (`unknown_reads`) but not which cells; the manifest of a workbook with them is narrowed by hand. |
