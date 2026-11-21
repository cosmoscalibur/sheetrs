# Recalculation

What `sheetrs-calc` calculates again in a workbook, and in what order. The contract is what
`LibreOffice` writes after it loads the workbook, which the writers reproduce when they write the
results of the model.

## Rules

| Behaviour | Test |
| --- | --- |
| The formulas that are flagged stale are calculated again; the other formulas keep the value the workbook holds, except those that read a volatile formula (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `OFFSET`, `INDIRECT`, `INFO`, `CELL`, `FORMULA`, `HYPERLINK`, `FILTERXML`) or one of a loop of formulas that read each other, directly or through others, which are calculated again with it. A stale formula that is not volatile does not make its readers due, except those that cached a text and read it, directly or through others: they are calculated again; this last rule is provisional, fitted to private books (see the open defects). | `stale_cells_are_calculated_and_those_that_read_a_volatile_one_with_them` and `a_text_cached_by_a_formula_that_a_stale_one_reaches_is_calculated_and_a_number_is_not` in `sheetrs-calc`, and `compare` without `ALL` on private books |
| With `Options::all` every formula is calculated, as a forced calculation of the oracle does (`calculateAll`); without it, as when the oracle opens a workbook, only the stale formulas and those that read a volatile one. | `the_formulas_of_the_tables_are_calculated_in_the_order_they_read_each_other` and `recalculate.rs` in `sheetrs-calc`, and `compare` with `ALL=1` on private books |
| The formulas of an ODS workbook are read without their `of:=` prefix and its names that are ranges as addresses, and recalculate as those of XLSX do. | `compare` on the same private books saved in both formats, with `ALL=1` |
| The readers flag as stale the formulas that `LibreOffice` calculates on load, among them the volatile ones (`TODAY`, `NOW`, `OFFSET`, `INDIRECT`), which reach cells that the formula does not name; the graph also finds the volatile functions a formula calls, directly or through the names it reads, to make its readers due. | [xlsx formulas](../io/xlsx/formulas.md) |
| A formula is calculated when another reads it, or in turn, so each formula reads the results of those it reads. | `a_range_is_read_after_every_formula_in_it` and `a_range_of_sheets_is_read_after_the_formulas_in_it` in `sheetrs-calc` |
| Hiding or showing rows flags as stale the formulas that call `SUBTOTAL` or `AGGREGATE` in a way that leaves hidden rows out, and the formulas that read them, directly or through others, which are calculated again with them; the graph tells them with `sheetrs_calc::formulas_that_read_hidden_rows`. | [hide and show rows](../ops/show-rows.md) |
| A formula that reads itself, directly or through others, is `Err:522`, and what reads it gets that error. | `formulas_that_read_themselves_are_a_circular_reference` in `sheetrs-calc` |
| A formula with a branch that reads itself, and takes the other one, is a number: the cycle is found when the cells are read. | `a_branch_that_would_read_itself_and_is_not_taken_is_not_circular` in `sheetrs-calc` |
| A lookup (`MATCH`, `VLOOKUP`, `HLOOKUP`) reads the cells of its key row or column until it finds the value, and the conditional sums (`SUMIF`, `SUMIFS`, `AVERAGEIFS`) read the cells of their sum range that the criteria pick: a formula that depends on the one that looks is not circular for the cells that are not read. | `a_lookup_reads_the_cells_until_it_finds_the_value` and `a_conditional_sum_reads_only_the_cells_that_the_criteria_pick` in `sheetrs-calc` |
| Formulas that read each other are calculated again when any of them is stale. | `formulas_that_read_each_other_are_calculated_again_when_one_is_stale` in `sheetrs-calc` |
| `ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `ISFORMULA` and `FORMULA` take the place of a reference, or its formula, and the cells of a reference written as their argument are not read: a formula with `COLUMN(B:D)` in column `D` is not circular. | `the_position_of_a_reference_is_not_a_cell_that_is_read` in `sheetrs-formula` and `the_formulas_of_the_tables_are_calculated_in_the_order_they_read_each_other` in `sheetrs-calc` |
| A name is read as the cells its expression reads. | `a_formula_that_reads_a_name_reads_what_the_name_stands_for` in `sheetrs-calc` |
| The cells of an array formula get the items of its result. | `an_array_formula_gives_each_of_its_cells_an_item` in `sheetrs-calc` |
| A formula whose text is not read keeps its value and is counted. | `a_formula_whose_text_is_not_read_keeps_its_value` in `sheetrs-calc` |
| A chain of formulas of 100000 that read each other is calculated. | `a_long_chain_of_formulas_is_calculated` in `sheetrs-calc` |
| The formulas of the tables of the oracle, put in a workbook where they read each other, give what the oracle observed. | `the_formulas_of_the_tables_are_calculated_in_the_order_they_read_each_other` in `sheetrs-calc` |

`TODAY` and `NOW` are the moment of `Options::now`, a `Clock`: `Fixed` is a serial date of the date
system of the workbook, and `System` is the time of the system in the time zone that the caller gives
as minutes east of UTC, converted to a serial date of that date system. On the machine where the
oracle was compared it gave the local time (`UTC-5`), so `compare` sets the zone with
`UTC_OFFSET_MINUTES`. Tests: `the_clock_of_the_system_is_shown_in_the_time_zone_that_is_set`,
`today_changes_day_with_the_time_zone` and `a_clock_that_is_not_a_date_of_the_workbook_is_an_error`
in `sheetrs-calc`.

The oracle evaluates `NOW` and `TODAY` when each cell is read, which is minutes after the file is
loaded, so a comparison always differs on the cells that depend on them, by the time between the
two runs; those cells are not defects.

The time and the memory of a recalculation are measured with
`crates/sheetrs-calc/examples/recalc.rs`.

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The open of an XLSX workbook calculates again some formulas that cache a text and that the oracle keeps as they were, and keeps others that the oracle calculates: the rule for texts that a stale formula reaches is fitted to private books and the mechanism of the oracle that picks which texts it calculates is not known. | M4 | `compare` without `ALL` on the private books measures it; no probe has told apart the texts the oracle calculates from the ones it keeps. |
| The zone of `Clock::System` is a fixed offset that the caller gives; it does not read the zone of the machine, nor follow its changes of summer time. | M4 | Reading the zone and its rules needs the time zone data of the project (an allowed source) with the locale data of [localization](../model/l10n.md). |
| The values of a recalculation are compared with those of the oracle on the private books. | M4 | That comparison is the closure. |
| A formula that depends on a name whose expression is not read loses that dependency, and the report counts only the formulas whose text is not read. | M4 | The names that are not read are those of the closure of the private books. |
| `ROW`, `COLUMN` and the others of their kind read the cells of a reference that is inside a group (`ROW((A1:A3))`) or is a name. | M4 | They are measured with the cells of the private books that use them. |
| A formula reads the cells of a range one by one in the graph, so a column of running totals (`SUM($A$1:A_n)`) has a number of links that grows with the square of the rows, and each formula is read twice, in the graph and in its calculation. | M7 | The vectorized core keeps the links once, as intervals, and calculates by levels. |
| The cells of a range, the names and the formulas are copied or read again for each formula that calculates them. | M7 | The vectorized core replaces the closures that cost it. |
| A formula that reads a chain of more than 1100000 formulas is an error of the recalculation (`ChainTooLong`), which is more than the rows of a column and fits the stack of 2 GiB of the calculation. A thread that cannot be started with that stack is an error of the recalculation too. | M7 | The vectorized core calculates by levels and does not follow chains inside each other. |

## Intentional open defects

Differences that stay open on purpose, with no stage that closes them: they belong to how a result
is shown, which is not what the project automates.

| Defect | Options | Why it stays |
| --- | --- | --- |
| An array formula gives `#N/A` to the cells that its result does not reach and its single value to all of them, as the oracle shows an array that is smaller than its area; the oracle is not observed on this beyond what `an_array_formula_gives_each_of_its_cells_an_item` checks. | None: the values of the cells that the result does not reach are the ones the model stores. | What the cells of a larger area show is decided by the user in the interface, and no private book is known to hold one. |
| A number whose text is wider than its cell is shown by the oracle as `###` when the text is written as shown; the model keeps no width of a cell and the writers write the value. | (1) The writer fits the width of each cell to what it writes, so that the text is always complete and agrees with the value. (2) The writer ignores the width: it writes the whole text of the value whatever the size of the cell. (3) The model keeps the widths it reads and writes them back, and the text is written complete. | The width is adjusted by the user in the interface, and the mechanism that calculates is the interest of the project. Option 2 is the one that costs the least and agrees with the model, and is the behavior that stands. |

