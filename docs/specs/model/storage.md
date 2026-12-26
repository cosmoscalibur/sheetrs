# Storage limits

Capacities of the cell store (`sheetrs-core`) that can make a read fail where
`LibreOffice` succeeds, or the reverse.

## Observations

| Behaviour | Test |
| --- | --- |
| An array formula covering the whole sheet (`A1:XFD1048576`) makes LibreOffice fail to load the file. | `oversized_array_formula_refused` in `sheetrs-xlsx` |
| A block can be written into a sheet that has shared formula groups: a cell that is a dependent of a group is replaced like any cell and the group keeps the rest; replacing the cell that carries the text of a group while dependents stay outside the rectangle needs their text written out first (`Workbook::write_block` refuses with `EditError::SharedFormulas`; `Workbook::write_block_resolving` gives each of those dependents the text the caller resolves, and the groups it does not touch stay shared). A rectangle that holds the anchor and every dependent of a group removes the group. | `block_in_shared_sheet_free_cell`, `a_block_over_a_dependent_writes_its_value`, `a_block_over_a_dependent_removes_its_formula`, `a_block_over_a_dependent_leaves_the_anchor_formula`, `a_block_over_a_dependent_keeps_the_anchor_of_the_group`, `block_over_anchor_needs_dependents_written_out` and `a_block_over_an_anchor_writes_its_value`, `a_block_over_an_anchor_removes_its_formula`, `a_block_over_an_anchor_gives_its_dependents_the_formula_that_the_resolver_returns`, `a_block_over_an_anchor_leaves_the_group_without_an_anchor`, `a_resolver_that_gives_nothing_refuses_the_block`, `a_refused_block_leaves_the_anchor_as_it_was`, `a_refused_block_leaves_the_dependents_as_they_were` in `sheetrs-core` |

## Deliberate differences

| Difference | Reason |
| --- | --- |
| The store refuses an array formula, a spill or a table of more than the limit of cells with `LimitError::ArrayCells`: 2^25 (33554432, `DEFAULT_MAX_ARRAY_CELLS`) on every target, which the caller raises for the process with `set_max_array_cells` (`--max-cells` of `sheetrs` and of an artifact) up to 2^27 on a native target (`MAX_ARRAY_CELLS_CEILING`; about 2.2 GiB at the peak of a read). The cap is per array, not per sheet (several overlapping arrays can each fill up to it). | The cap is a capacity of the store, not a behaviour of the oracle: its default is the same for a native and a WebAssembly runtime so that a compiled workbook gives the same result in both, and a workbook that needs a raised limit opens on a native target only. 33 million repeated cells take 856 MiB in the reader, 50 million take 963 MiB and 67 million fail with `memory allocation failed` on WebAssembly (`wasmtime` with 2 GiB). `LibreOffice` loads a table of 256 million repeated cells (3107 MiB, killed at 512 million in a 4 GiB container, `table_limit_observations.tsv`), so where it stops depends on the memory of the machine. The error is explicit instead of a failure of the allocator. Tests: `a_raised_limit_takes_an_array_past_the_default`, `a_limit_above_the_ceiling_is_refused_and_changes_nothing` in `sheetrs-core`. |

## Decision: a silent failure is an explicit error

The maintainer decided while the readers were built that a silent failure of `LibreOffice` (a load that ends without a message, a crash)
is not reproduced: where it fails is measured, sheetrs takes a cap under it, and the cap is an explicit error recorded as
a deliberate difference, as the one above.

## Open defects

None known.
