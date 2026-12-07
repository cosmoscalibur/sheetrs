# Recalculation

What `sheetrs-calc` calculates again in a workbook, and in what order. The contract is what
`LibreOffice` writes after it loads the workbook, which the writers reproduce when they write the
results of the model.

## Rules

| Behaviour | Test |
| --- | --- |
| The formulas that are flagged stale are calculated again; the other formulas keep the value the workbook holds, except those that read a volatile formula (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `OFFSET`, `INDIRECT`, `INFO`, `CELL`, `FORMULA`, `HYPERLINK`, `FILTERXML`), one that an operation flagged, or one of a loop of formulas that read each other, directly or through others, which are calculated again with it. A formula that a file leaves stale on load (a text cached by a program that `LibreOffice` does not know, an empty text, a boolean or an error that loads as a formula) does not make its readers due, whether they cache a number or a text: they keep what the file held, as the oracle keeps them. A formula that an operation flagged does (`=A1+1` over `=$S1.B1+1` after column B of `S1` is deleted). | `flagged_readers_recalculate`, `loaded_stale_readers_keep_text_and_number` and `stale_volatile_readers_recalculate` in `sheetrs-calc`, `loaded_stale_formula_keeps_number_readers` and `flagged_formula_readers_calculate_after_deletion` in `sheetrs-ops`, `stale_after_structure_edits` (oracle) and `compare` without `ALL` on private books |
| With `Options::all` every formula is calculated, as a forced calculation of the oracle does (`calculateAll`); without it, as when the oracle opens a workbook, only the stale formulas and those that read a volatile one. | `tables_calculate_reading_order` and `recalculate.rs` in `sheetrs-calc`, and `compare` with `ALL=1` on private books |
| The formulas of an ODS workbook are read without their `of:=` prefix and its names that are ranges as addresses, and recalculate as those of XLSX do. | `compare` on the same private books saved in both formats, with `ALL=1` |
| The readers flag as stale the formulas that `LibreOffice` calculates on load, among them the volatile ones (`TODAY`, `NOW`, `OFFSET`, `INDIRECT`), which reach cells that the formula does not name; the graph also finds the volatile functions a formula calls, directly or through the names it reads, to make its readers due. | [xlsx formulas](../io/xlsx/formulas.md) |
| A formula is calculated when another reads it, or in turn, so each formula reads the results of those it reads. | `range_reads_after_formulas` and `sheet_range_reads_after_formulas` in `sheetrs-calc` |
| Hiding or showing rows flags as stale the formulas that call `SUBTOTAL` or `AGGREGATE` in a way that leaves hidden rows out and read some of the rows that changed, and the formulas that read them, directly or through others, which are calculated again with them; the graph tells them with `sheetrs_calc::formulas_that_read_rows`. | [hide and show rows](../ops/show-rows.md) |
| A formula that reads itself, directly or through others, is `Err:522`, and what reads it gets that error. | `self_reading_circular` in `sheetrs-calc` |
| A formula with a branch that reads itself, and takes the other one, is a number: the cycle is found when the cells are read. | `untaken_self_branch_not_circular` in `sheetrs-calc` |
| A lookup (`MATCH`, `VLOOKUP`, `HLOOKUP`) reads the cells of its key row or column until it finds the value, and the conditional sums (`SUMIF`, `SUMIFS`, `AVERAGEIFS`) read the cells of their sum range that the criteria pick: a formula that depends on the one that looks is not circular for the cells that are not read. | `lookup_stops_found_value` and `conditional_sum_reads_only_picked_cells` in `sheetrs-calc` |
| `find_circular_references` gives the circular references of a workbook without calculating it or changing it: the groups of formulas that read each other in the graph that the calculation builds (the walk that finds which formulas are due), through ranges, other sheets, defined names and arrays, with each group sorted by sheet, row and column. It reads every reference written in a formula, so it lists the loops that the oracle finds through `OFFSET(A9,0,0)` in `A9`, and it also lists the ones that the calculation never closes: a branch of `IF` that is not taken and the cells past the key of a lookup are not `Err:522` in the oracle or here. A loop through a cell that `INDIRECT` or `OFFSET` point to and do not name (`INDIRECT("A8")` in `A8`, `SUM(OFFSET(B10,0,-1))` in `A10`) is `Err:522` in the oracle and here, and in no group. With iteration on, the groups are the same and the calculation iterates them (`iteration_observations.tsv`). Each of the four private books measured in [profile](profile.md) has one group of 10 469 to 11 297 formulas (on `TC2025` most of them call `IF`, `SUM`, `IFERROR`, `HLOOKUP` or `LOOKUP`), of which the calculation finds none circular. | `circular.rs` in `sheetrs-calc` and `circular_references_found_as_oracle` (oracle) |
| Formulas that read each other are calculated again when any of them is stale. | `mutual_readers_recalculate_stale` in `sheetrs-calc` |
| `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `ISFORMULA` and `FORMULA` take the place of a reference, or its formula, and the cells of a reference written as their argument are not read: a formula with `COLUMN(B:D)` in column `D` is not circular. | `reference_position_not_read` in `sheetrs-formula` and `tables_calculate_reading_order` in `sheetrs-calc` |
| A `Session` keeps the dependencies of the formulas from one question to the next. Brought up to date, it reads the stale marks again and drops the formulas that were replaced by values; the formulas it says read a rectangle are those that reading them one by one finds, the references of `ROW` and its kin included, and the formulas that are due are those that a graph read again finds. | `readers_match_one_by_one` and `refresh_follows_values` in `sheetrs-calc` |
| A name is read as the cells its expression reads. | `formula_reads_name_target` in `sheetrs-calc` |
| The cells of an array formula get the items of its result. | `array_formula_fills_each_cell` in `sheetrs-calc` |
| A formula whose text is not read keeps its value and is counted. | `unread_text_keeps_value` in `sheetrs-calc` |
| A chain of formulas of 100000 that read each other is calculated. | `long_chain_calculates` in `sheetrs-calc` |
| An array formula over an area bigger than its result repeats a result of one row over the rows and a result of one column over the columns, and gives `#N/A` to any other cell it does not reach (`array_formula_extent` in `sheetrs-calc`, 12 formulas by 9 shapes against the oracle). | `array_formula_extent` in `sheetrs-calc` |
| The formulas of the tables of the oracle, put in a workbook where they read each other, give what the oracle observed. | `tables_calculate_reading_order` in `sheetrs-calc` |
| The cone of a formula lists apart (`Cone::places`) the rectangles it names in `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `ISFORMULA` and `FORMULA`, written directly, inside groups (`ROW((A1:A3))`) or as a name whose expression is a reference: their values are not read, so they are not in `Cone::areas` and the formulas they hold are not followed, but those cells have to exist with the formula they hold for the result to be the same, in the sheet of the formula or in another. | `places_apart_from_reads`, `places_through_formulas` in `sheetrs-calc` and `position_through_group_and_name` in `sheetrs-formula` |
| A reference that only gives its place (`ROW(A5)`, `COLUMNS(A5:C6)`, `ISFORMULA(A5)`, `FORMULA(A5)`) is a reader of the cell it names when that cell changes: `Dependencies::recalculate_changed` calculates the formula again, as `readers_of` lists it and as the office does (a cached value of `ROW(A5)` is replaced when `A5` is typed over, and a formula that reads another cell keeps its cached value). The result of `ROW` does not change with the cell, but `ISFORMULA` and `FORMULA` do when the cell goes from a value to a formula, and one rule for the whole family costs a calculation of a cheap formula. The pruning of the compilation reads `Cone::places` apart, because there the cell has to exist but its value is not an input. | `changed_cell_calculates_position_readers` in `sheetrs-calc` and `position_readers_follow_changed_cell` (oracle) |

`TODAY` and `NOW` are the moment of `Options::now`, a `Clock`: `Fixed` is a serial date of the date
system of the workbook, and `System` is the time of the system in the time zone that the caller gives
as minutes east of UTC, converted to a serial date of that date system. On the machine where the
oracle was compared it gave the local time (`UTC-5`), so `compare` sets the zone with
`UTC_OFFSET_MINUTES`. Tests: `system_clock_uses_time_zone`,
`today_follows_time_zone` and `clock_outside_dates_errors`
in `sheetrs-calc`.

The oracle evaluates `NOW` and `TODAY` when each cell is read, which is minutes after the file is
loaded, so a comparison always differs on the cells that depend on them, by the time between the
two runs; those cells are not defects.

The time and the memory of a recalculation are measured with
`crates/sheetrs-calc/examples/recalc.rs`.

## Open defects

| Defect | Stage | Evidence and depends on |
| --- | --- | --- |
| The values of a recalculation are compared with those of the oracle on the private books. | M2 | That comparison is the closure.  |
| A formula that depends on a name whose expression is not read loses that dependency, and the report counts only the formulas whose text is not read. | M2 | The names that are not read are those of the closure of the private books.  |
| A loop of formulas that cache numbers, and what reads one that reads itself, are calculated again here (`Err:522`), where the oracle keeps the cached numbers in every fabricated file that was measured: XLSX with and without `iterate`, ODS with a styled cell, a loop of two formulas, a formula that reads itself, a loop through a range, a loop a branch leaves, with readers that have no cache and readers that cache a number (`observe_xlsx_open.py`, `observe_ods_open.py`: `A1=A2+1` caching 7 and `A2=A1+1` caching 8 stay 7 and 8, a reader without cache gives 7 and 8, `A1=A1` caching 5 stays 5). The rule of the graph came from the comparison with the private books, where the oracle calculates the loops again, and no fabricated structure that reproduces it was found. | M2 | Depends on the comparison with the private books (not run): it tells which property of the books (a calculation chain, an array, a defined name, a table) makes the oracle interpret the loop. The cached error of an ODS cell is calculated again, as the rule of the readers says (`#DIV/0!` and `#N/A` cached in a styled cell give `Err:532` and `#N/A`), and a cached number next to an error stays (`A7+1` caching 4 over `NA()` is 4). |
| A formula reads the cells of a range one by one in the graph, so a column of running totals (`SUM($A$1:A_n)`) has a number of links that grows with the square of the rows, and each formula is read twice, in the graph and in its calculation. | M2 | Depends on M7: The vectorized core keeps the links once, as intervals, and calculates by levels.  |
| The cells of a range, the names and the formulas are copied or read again for each formula that calculates them. | M2 | Depends on M7: The vectorized core replaces the closures that cost it.  |
| A formula that reads a chain of more than 1100000 formulas is an error of the recalculation (`ChainTooLong`), which is more than the rows of a column and fits the stack of 2 GiB of the calculation. A thread that cannot be started with that stack is an error of the recalculation too. Where there are no threads (WASM) the calculation runs on the stack of the caller, of 256 MiB in the tests under `wasm32-wasip1`, in which a chain of 1000000 was calculated and one of 1099999 aborted the test binary, so the limit there is 400000. | M2 | Depends on M7: The vectorized core calculates by levels and does not follow chains inside each other.  |

## Open defects of the shown text

A difference that remains after the attempt to reproduce it: the text that the oracle shows depends on
the width of a column and the metrics of a font, which the model does not keep.

| Defect | Options | Why it stays |
| --- | --- | --- |
| A number whose text is wider than its cell is shown by the oracle as `###` when the text is written as shown; the model keeps no width of a cell and the writers write the value. | (1) The writer fits the width of each cell to what it writes, so that the text is always complete and agrees with the value. (2) The writer ignores the width: it writes the whole text of the value whatever the size of the cell. (3) The model keeps the widths it reads and writes them back, and the text is written complete. | The width is adjusted by the user in the interface, and the mechanism that calculates is the interest of the project. Option 2 is the one that costs the least and agrees with the model, and is the behavior that stands; it is a doubt for the maintainer, because reproducing `###` needs the metrics of the fonts that the oracle uses. |
