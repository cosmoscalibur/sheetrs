# ODS cell placement

Where `sheetrs-ods` places the cells of a table.

## Observations

| Behaviour | Test |
| --- | --- |
| `number-columns-repeated` and `number-rows-repeated` are the integer their text starts with, after XML whitespace and a sign; a value that is not positive, text without a number and a number beyond 32 bits count as one. A cell with content repeats across its columns and a row repeats down its rows, up to the edge of the sheet. | `rows_columns_and_repeats_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| A cell with a formula stands for one column, whatever its repeat count says. | `formula_cells_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| A covered cell holds what it says like any other cell; a cell with only a style advances the column. | `rows_columns_and_repeats_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| `table-row-group`, `table-header-rows` and `table-rows`, nested in any way, hold rows as the table does. | `rows_columns_and_repeats_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| A row inside a row, a cell inside a cell, columns and shapes add no cells and no rows. | `rows_columns_and_repeats_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |
| A repeated cell or row that reaches the edge of the sheet is cut there. | `repeats_and_matrices_at_the_edge_of_the_sheet_are_read_as_the_oracle_reads_them` in `sheetrs-ods` |

## Deliberate differences

| Difference | Reason |
| --- | --- |
| The reader refuses a table of more cells than the limit of the store (33554432, 2^25, unless the caller raises it; see [storage limits](../../model/storage.md)), repeated and array cells included, with `Error::TooManyCells`, where `LibreOffice` loads 256 million cells. | A repeat count makes a small file stand for far more cells than it has bytes. Measured in the 4 GiB container (`table_limit_observations.tsv`): 134 million repeated cells take 2258 MiB at the peak of the reader (about 17 bytes a cell) and 128 million take 2094 MiB; `LibreOffice` loads 256 million with 3107 MiB and is killed by the memory limit at 512 million. The default is the same on every target, a choice under the memory of a WebAssembly runtime and an explicit error (see [storage limits](../../model/storage.md)). `table_repeat_past_cap_refused` in `sheetrs-ods` covers the error. |

## Open defects

None known.
