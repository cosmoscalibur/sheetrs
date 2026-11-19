# Recalculation

What `sheetrs-calc` calculates again in a workbook, and in what order. The contract is what
`LibreOffice` writes after it loads the workbook, which the writers reproduce when they write the
results of the model.

## Rules

| Behaviour | Test |
| --- | --- |
| The formulas that are flagged stale are calculated again, and so are the formulas that read them, directly or through others; the other formulas keep the value the workbook holds. | `stale_cells_and_those_that_read_them_are_calculated_and_the_rest_keep_their_value` in `sheetrs-calc` |
| With `Options::all` every formula is calculated, as a forced calculation of the oracle does (`calculateAll`); without it, as when the oracle opens a workbook, only the stale formulas and those that read them. | `the_formulas_of_the_tables_are_calculated_in_the_order_they_read_each_other` and `recalculate.rs` in `sheetrs-calc`, and `compare` with `ALL=1` on private books |
| The formulas of an ODS workbook are read without their `of:=` prefix and its names that are ranges as addresses, and recalculate as those of XLSX do. | `compare` on the same private books saved in both formats, with `ALL=1` |
| The readers flag as stale the formulas that `LibreOffice` calculates on load, among them the volatile ones (`TODAY`, `NOW`, `OFFSET`, `INDIRECT`), which reach cells that the formula does not name; the recalculation does not decide volatility. | [xlsx formulas](../io/xlsx/formulas.md) |
| A formula is calculated when another reads it, or in turn, so each formula reads the results of those it reads. | `a_range_is_read_after_every_formula_in_it` and `a_range_of_sheets_is_read_after_the_formulas_in_it` in `sheetrs-calc` |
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

`TODAY` and `NOW` are the moment given in the options of the recalculation, as a serial date of the
date system of the workbook.

The time and the memory of a recalculation are measured with
`crates/sheetrs-calc/examples/recalc.rs`.

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The values of a recalculation are compared with those of the oracle on the private books. | M2.6 | That comparison is the closure. |
| A formula that depends on a name whose expression is not read loses that dependency, and the report counts only the formulas whose text is not read. | M2.6 | The names that are not read are those of the closure of the private books. |
| `ROW`, `COLUMN` and the others of their kind read the cells of a reference that is inside a group (`ROW((A1:A3))`) or is a name. | M2.6 | They are measured with the cells of the private books that use them. |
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

