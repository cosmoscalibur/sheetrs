# Cells in the model

What a cell holds, and how the model differs from `LibreOffice` in it.

## Formula text

A formula keeps the text the file stores, so that its grammar is the one of the format: an XLSX
`<f>` element without `=`, the `table:formula` attribute of ODS with its namespace prefix and
`=` (`of:=SUM([.B1];2)`), and a field of a text file with its `=`.

## Observations

| Behaviour | Test |
| --- | --- |
| A value is written into an empty cell of a sheet that has shared formulas, and the groups stay. A dependent of a group is replaced like any cell and the group stays valid. Replacing the cell that carries the text of a group while dependents stay outside the rectangle is refused with `EditError::SharedFormulas`, unless `Workbook::write_block_resolving` writes those dependents out first with the caller's resolver. | `block_in_shared_sheet_free_cell`, `block_over_dependent_keeps_group`, `block_over_anchor_needs_dependents_written_out`, `block_over_anchor_resolves_dependents` in `sheetrs-core` |
| `Workbook::unshare_formulas` gives every member of a group the text of its own formula, which the caller computes (the core does not read the grammar of a formula), and forgets the groups. | `unshare_gives_own_text` in `sheetrs-core` |
