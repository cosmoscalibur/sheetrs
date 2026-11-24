# Cells in the model

What a cell holds, and how the model differs from `LibreOffice` in it.

## Formula text

A formula keeps the text the file stores, so that its grammar is the one of the format: an XLSX
`<f>` element without `=`, the `table:formula` attribute of ODS with its namespace prefix and
`=` (`of:=SUM([.B1];2)`), and a field of a text file with its `=`.

## Observations

| Behaviour | Test |
| --- | --- |
| A value is written into an empty cell of a sheet that has shared formulas, and the groups stay; a rectangle that holds a member of a group (the cell that carries its text or a dependent) is refused with `EditError::SharedFormulas`, because the others would lose their text. | `block_in_shared_sheet_free_cell` in `sheetrs-core` |
| `Workbook::unshare_formulas` gives every member of a group the text of its own formula, which the caller computes (the core does not read the grammar of a formula), and forgets the groups. | `unshare_gives_own_text` in `sheetrs-core` |

## Open defects

- Formula cells that LibreOffice recalculates on load are flagged `stale`; their value is
  the cached one until the formula engine exists.
