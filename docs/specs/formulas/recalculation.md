# Recalculation

What `sheetrs-calc` calculates again in a workbook, and in what order. The contract is what
`LibreOffice` writes after it loads the workbook, which the writers reproduce when they write the
results of the model.

## Rules

| Behaviour | Test |
| --- | --- |
| The formulas that are flagged stale are calculated again; the other formulas keep the value the workbook holds, except those that read a volatile formula (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `OFFSET`, `INDIRECT`, `INFO`, `CELL`, `FORMULA`, `HYPERLINK`, `FILTERXML`), one that an operation flagged, or one of a loop of formulas that read each other, directly or through others, which are calculated again with it. A formula that a file leaves stale on load (a text cached by a program that `LibreOffice` does not know, an empty text, a boolean or an error that loads as a formula) does not make its readers due, whether they cache a number or a text: they keep what the file held, as the oracle keeps them. A formula that an operation flagged does (`=A1+1` over `=$S1.B1+1` after column B of `S1` is deleted). | `the_readers_of_a_flagged_cell_are_calculated_again_and_the_others_keep_their_values`, `the_readers_of_a_stale_cell_loaded_from_a_file_keep_their_text_and_number` and `the_readers_of_a_stale_cell_and_of_a_volatile_one_are_calculated_again` in `sheetrs-calc`, `loaded_stale_formula_keeps_number_readers` and `flagged_formula_readers_calculate_after_deletion` in `sheetrs-ops`, `formulas_are_stale_after_structure_edits_as_in_the_oracle` (oracle) and `compare` without `ALL` on private books |
| With `Options::all` every formula is calculated, as a forced calculation of the oracle does (`calculateAll`); without it, as when the oracle opens a workbook, only the stale formulas and those that read a volatile one. | `table_formulas_that_read_each_other_calculate_as_the_oracle_does` and `recalculate.rs` in `sheetrs-calc`, and `compare` with `ALL=1` on private books |
| The formulas of an ODS workbook are read without their `of:=` prefix and its names that are ranges as addresses, and recalculate as those of XLSX do. | `compare` on the same private books saved in both formats, with `ALL=1` |
| The readers flag as stale the formulas that `LibreOffice` calculates on load, among them the volatile ones (`TODAY`, `NOW`, `OFFSET`, `INDIRECT`), which reach cells that the formula does not name; the graph also finds the volatile functions a formula calls, directly or through the names it reads, to make its readers due. | [xlsx formulas](../io/xlsx/formulas.md) |
| A formula is calculated when another reads it, or in turn, so each formula reads the results of those it reads. | `a_range_is_read_after_the_formulas_of_its_cells` and `a_range_of_sheets_is_read_after_the_formulas_of_its_cells` in `sheetrs-calc` |
| Hiding or showing rows flags as stale the formulas that call `SUBTOTAL` or `AGGREGATE` in a way that leaves hidden rows out and read some of the rows that changed, and the formulas that read them, directly or through others, which are calculated again with them; the graph tells them with `sheetrs_calc::formulas_that_read_rows`. | [hide and show rows](../ops/show-rows.md) |
| A formula that reads itself, directly or through others, is `Err:522`, and what reads it gets that error. | `formulas_that_read_each_other_give_err_522` in `sheetrs-calc` |
| A formula with a branch that reads itself, and takes the other one, is a number: the cycle is found when the cells are read. | `a_branch_that_reads_its_own_cell_and_is_not_taken_is_not_circular` in `sheetrs-calc` |
| A lookup (`MATCH`, `VLOOKUP`, `HLOOKUP`) reads the cells of its key row or column until it finds the value, and the conditional sums (`SUMIF`, `SUMIFS`, `AVERAGEIFS`) read the cells of their sum range that the criteria pick: a formula that depends on the one that looks is not circular for the cells that are not read. | `a_lookup_that_finds_its_value_does_not_read_the_cells_after_it` and `a_conditional_sum_reads_only_the_cells_it_picks` in `sheetrs-calc` |
| `find_circular_references` gives the circular references of a workbook without calculating it or changing it: the groups of formulas that read each other in the graph that the calculation builds (the walk that finds which formulas are due), through ranges, other sheets, defined names and arrays, with each group sorted by sheet, row and column. It reads every reference written in a formula, so it lists the loops that the oracle finds through `OFFSET(A9,0,0)` in `A9`, and it also lists the ones that the calculation never closes: a branch of `IF` that is not taken and the cells past the key of a lookup are not `Err:522` in the oracle or here. A loop through a cell that `INDIRECT` or `OFFSET` point to and do not name (`INDIRECT("A8")` in `A8`, `SUM(OFFSET(B10,0,-1))` in `A10`) is `Err:522` in the oracle and here, and in no group. With iteration on, the groups are the same and the calculation iterates them (`iteration_observations.tsv`). Each of the four private books measured in [profile](profile.md) has one group of 10 469 to 11 297 formulas (on `TC2025` most of them call `IF`, `SUM`, `IFERROR`, `HLOOKUP` or `LOOKUP`), of which the calculation finds none circular. | `circular.rs` in `sheetrs-calc` and `circular_references_are_the_ones_the_oracle_finds` (oracle) |
| Formulas that read each other are calculated again when any of them is stale. | `formulas_that_read_each_other_are_calculated_again_when_stale` in `sheetrs-calc` |
| `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `ISFORMULA` and `FORMULA` take the place of a reference, or its formula, and the cells of a reference written as their argument are not read: a formula with `COLUMN(B:D)` in column `D` is not circular. | `a_function_that_gives_only_a_position_does_not_read_the_cells` in `sheetrs-formula` and `table_formulas_that_read_each_other_calculate_as_the_oracle_does` in `sheetrs-calc` |
| A `Session` keeps the dependencies of the formulas from one question to the next. Brought up to date, it reads the stale marks again and drops the formulas that were replaced by values; the formulas it says read a rectangle are those that reading them one by one finds, the references of `ROW` and its kin included, and the formulas that are due are those that a graph read again finds. | `the_readers_of_a_rectangle_are_those_of_its_cells_one_by_one` and `the_refresh_of_the_graph_follows_the_cleared_and_stale_formulas` in `sheetrs-calc` |
| A name is read as the cells its expression reads. | `a_formula_that_reads_a_name_is_calculated_after_the_cell_the_name_points_at` in `sheetrs-calc` |
| The cells of an array formula get the items of its result. | `an_array_formula_fills_each_cell_of_its_area` in `sheetrs-calc` |
| A formula whose text is not read keeps its value and is counted. | `a_text_that_cannot_be_read_keeps_its_cached_value` in `sheetrs-calc` |
| A chain of formulas of 100000 that read each other is calculated. | `a_chain_of_a_hundred_thousand_formulas_calculates` in `sheetrs-calc` |
| An array formula over an area bigger than its result repeats a result of one row over the rows and a result of one column over the columns, and gives `#N/A` to any other cell it does not reach (`an_array_formula_area_has_the_cells_of_the_oracle_whatever_the_shape_of_its_result` in `sheetrs-calc`, 12 formulas by 9 shapes against the oracle). | `an_array_formula_area_has_the_cells_of_the_oracle_whatever_the_shape_of_its_result` in `sheetrs-calc` |
| The formulas of the tables of the oracle, put in a workbook where they read each other, give what the oracle observed. | `table_formulas_that_read_each_other_calculate_as_the_oracle_does` in `sheetrs-calc` |
| The cone of a formula lists apart (`Cone::places`) the rectangles it names in `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `ISFORMULA` and `FORMULA`, written directly, inside groups (`ROW((A1:A3))`) or as a name whose expression is a reference: their values are not read, so they are not in `Cone::areas` and the formulas they hold are not followed, but those cells have to exist with the formula they hold for the result to be the same, in the sheet of the formula or in another. | `a_reference_that_gives_its_place_is_a_place_of_the_cone_and_not_an_area`, `the_places_of_the_cone_are_reached_through_formulas` in `sheetrs-calc` and `a_position_function_over_a_group_or_a_name_does_not_read_the_cells` in `sheetrs-formula` |
| A reference that only gives its place (`ROW(A5)`, `COLUMNS(A5:C6)`, `ISFORMULA(A5)`, `FORMULA(A5)`) is a reader of the cell it names when that cell changes: `Dependencies::recalculate_changed` calculates the formula again, as `readers_of` lists it and as the office does (a cached value of `ROW(A5)` is replaced when `A5` is typed over, and a formula that reads another cell keeps its cached value). The result of `ROW` does not change with the cell, but `ISFORMULA` and `FORMULA` do when the cell goes from a value to a formula, and one rule for the whole family costs a calculation of a cheap formula. The pruning of the compilation reads `Cone::places` apart, because there the cell has to exist but its value is not an input. | `changed_cell_calculates_position_readers` in `sheetrs-calc` and `position_readers_calculate_as_the_oracle_after_a_cell_changes` (oracle) |

`TODAY` and `NOW` are the moment of `Options::now`, a `Clock`: `Fixed` is a serial date of the date
system of the workbook that every call gives, `Utc` is the time of the system in UTC, `Offset` is the time of the system at a
fixed offset from UTC (an `Offset`, whole minutes under a day) and `Local` is the time of the system in the time zone that the
system where the calculation runs has at that instant. The clocks of the system are read in each call of `NOW` and `TODAY`, as the
oracle does, at a resolution of a microsecond, and converted to a serial date of the date system. The oracle reads the clock in each
call, inside one cell as well: `NOW()-NOW()` is a few microseconds below zero, the two calls that a formula of some milliseconds
separates are that far apart, and `NOW()=NOW()` and `TODAY()=TODAY()` are `TRUE` because the comparison of two numbers takes those
that differ by the last bits as equal (measured by `observe_clock.py` on a created document and on XLSX and ODS loads and
recalculations). On WebAssembly, which has no zone to read (measured in
[WebAssembly](../compile/wasm.md)), `Local` reads UTC and `Report::warnings` says so. Tests: `utc_clock_is_the_system_time`,
`offset_clock_is_the_system_time_in_utc_plus_the_offset`, `local_clock_is_the_system_time_in_the_zone_of_the_system`,
`local_clock_gives_no_warning_where_the_system_has_a_zone`, `local_clock_reads_utc_and_warns_on_webassembly`,
`each_call_of_now_reads_the_system_clock`, `two_calls_in_one_formula_are_two_readings_that_compare_equal`,
`every_call_gives_the_moment_that_is_given`, `the_clock_is_read_only_by_now_and_today` and `an_offset_is_under_a_day` in `sheetrs-calc`, and
`calls_of_now_read_the_clock_apart` (oracle).

The oracle evaluates `NOW` and `TODAY` when each cell is read, which is minutes after the file is
loaded, so a comparison always differs on the cells that depend on them, by the time between the
two runs; those cells are not defects.

The time and the memory of a recalculation are measured with
`crates/sheetrs-calc/examples/recalc.rs`.

## Open defects

| Defect | Stage | Evidence and depends on |
| --- | --- | --- |
| The values of a recalculation are compared with those of the oracle on the private books. | calculation graph | That comparison is the closure.  |
| A formula that depends on a name whose expression is not read loses that dependency, and the report counts only the formulas whose text is not read. | calculation graph | The names that are not read are those of the closure of the private books.  |
| A loop of formulas that cache numbers, and what reads one that reads itself, are calculated again here (`Err:522`), where the oracle keeps the cached numbers in every fabricated file that was measured: XLSX with and without `iterate`, ODS with a styled cell, a loop of two formulas, a formula that reads itself, a loop through a range, a loop a branch leaves, with readers that have no cache and readers that cache a number (`observe_xlsx_open.py`, `observe_ods_open.py`: `A1=A2+1` caching 7 and `A2=A1+1` caching 8 stay 7 and 8, a reader without cache gives 7 and 8, `A1=A1` caching 5 stays 5). The rule of the graph came from the comparison with the private books, where the oracle calculates the loops again, and no fabricated structure that reproduces it was found. | calculation graph | Depends on the comparison with the private books (not run): it tells which property of the books (a calculation chain, an array, a defined name, a table) makes the oracle interpret the loop. The cached error of an ODS cell is calculated again, as the rule of the readers says (`#DIV/0!` and `#N/A` cached in a styled cell give `Err:532` and `#N/A`), and a cached number next to an error stays (`A7+1` caching 4 over `NA()` is 4). |

## Open defects of the shown text

A difference that remains after the attempt to reproduce it: the text that the oracle shows depends on
the width of a column and the metrics of a font, which the model does not keep.

| Defect | Options | Why it stays |
| --- | --- | --- |
| A number whose text is wider than its cell is shown by the oracle as `###` when the text is written as shown; the model keeps no width of a cell and the writers write the value. | (1) The writer fits the width of each cell to what it writes, so that the text is always complete and agrees with the value. (2) The writer ignores the width: it writes the whole text of the value whatever the size of the cell. (3) The model keeps the widths it reads and writes them back, and the text is written complete. | The width is adjusted by the user in the interface, and the mechanism that calculates is the interest of the project. Option 2 is the one that costs the least and agrees with the model, and is the behavior that stands; it is a doubt for the maintainer, because reproducing `###` needs the metrics of the fonts that the oracle uses. |
