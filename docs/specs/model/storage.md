# Storage limits

Capacities of the cell store (`sheetrs-core`) that can make a read fail where
`LibreOffice` succeeds, or the reverse.

## Observations

| Behaviour | Test |
| --- | --- |
| An array formula covering the whole sheet (`A1:XFD1048576`) makes LibreOffice fail to load the file. | `oversized_array_formula_refused` in `sheetrs-xlsx` |
| A block can be written into a sheet that has shared formula groups: a cell that is a dependent of a group is replaced like any cell and the group keeps the rest; replacing the cell that carries the text of a group while dependents stay outside the rectangle needs their text written out first (`Workbook::write_block` refuses with `EditError::SharedFormulas`; `Workbook::write_block_resolving` gives each of those dependents the text the caller resolves, and the groups it does not touch stay shared). A rectangle that holds the anchor and every dependent of a group removes the group. | `block_in_shared_sheet_free_cell`, `block_over_dependent_keeps_group`, `block_over_anchor_needs_dependents_written_out` and `block_over_anchor_resolves_dependents` in `sheetrs-core` |

## Deliberate differences

| Difference | Reason |
| --- | --- |
| The store refuses an array formula of more than `MAX_ARRAY_CELLS` (2^27, 134217728) cells with `LimitError::ArrayCells`, and the cap is per array, not per sheet (several overlapping arrays can each fill up to it). | `LibreOffice` loads an area of 27 million cells and a table of 256 million repeated cells (3107 MiB, killed at 512 million in a 4 GiB container, `table_limit_observations.tsv`), so where it stops depends on the memory of the machine. A table of 2^27 cells takes 2258 MiB in the store of the reader, under the memory of the container. On WebAssembly (`wasm32`, `wasmtime` with 2 GiB) the cap is 2^25 (33554432): 33 million repeated cells take 856 MiB, 50 million take 963 MiB and 67 million fail with `memory allocation failed`; `cell_cap_fits_platform_memory` in `sheetrs-core` checks the constants against these peaks. The error is explicit instead of a failure of the allocator. |

## Decision: a silent failure is an explicit error

The maintainer decided during M1 that a silent failure of `LibreOffice` (a load that ends without a message, a crash)
is not reproduced: where it fails is measured, sheetrs takes a cap under it, and the cap is an explicit error recorded as
a deliberate difference, as the one above.

## Open defects

None known.
