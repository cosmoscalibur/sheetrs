# ODS formulas

Formula cells read by `sheetrs-ods`. The reader keeps the text of `table:formula` as it is, with
its namespace prefix: the grammar is the one the prefix names (`of:` is OpenFormula).

## Observations

| Behaviour | Test |
| --- | --- |
| Of the cached results of formula cells only a `string` with a non-empty `office:string-value` is kept; numbers, booleans, dates, errors and strings without that attribute are recalculated. | `formula_cells_over_ods` in `sheetrs-ods` |
| A text that is not a formula, a `table:formula` with an unknown prefix included, makes the cell an error; the text is kept as the formula. | `formula_cells_over_ods` in `sheetrs-ods` |
| An array formula is a formula cell with both `table:number-matrix-columns-spanned` and `table:number-matrix-rows-spanned`, each an integer after the rules of repeat counts. It fills the area they give, from the cell, with its text, as the area of an XLSX array formula is filled, and an area that reaches past the edge of the sheet is cut there. A size that is missing in one of them, a column count over 32767 and a count that is not positive drop the cell. | `matrix_formulas_fill_their_area_over_ods` and `repeats_and_matrices_at_the_edge_of_the_sheet_over_ods` in `sheetrs-ods` |
| An array formula of one cell whose cached result is the error `#SPILL!` (`calcext:value-type="error"` and the paragraph `#SPILL!`) is dynamic: `LibreOffice` calculates it again as a dynamic array, which gives `#SPILL!` again on a calculation of everything when the cells next to it are as the document saved them, and with the cached result changed to a number gives the first item of its result. | `a_one_cell_matrix_that_caches_a_blocked_spill_is_dynamic` in `sheetrs-ods` |

## Behaviour of the model

A formula cell is flagged `stale` when LibreOffice recalculates it; its value is the cached one
until the formula engine exists.

## Open defects

- A formula that does not compile (`of:=1+`), or that is volatile (`of:=NOW()`), is
  recalculated by LibreOffice even with a cached string; the reader keeps the string. Closes in
  M2.7.
- The attributes of `table:calculation-settings` that the format defines (null year, precision as
  shown, regular expressions and wildcards, and others) say nothing about calculating on load,
  and no other flag of the document that does so is known; whether one exists is not measured,
  and a workbook that asks for it in XLSX (`fullCalcOnLoad`) is loaded as any other. Closes in
  M2.7: the opening of ODS moved there from M2.6, whose closure keeps the forced calculation.
- A workbook of ODS that `LibreOffice` saved after loading an XLSX keeps the cached number of
  part of its formulas on load: in a private book, a cache changed on purpose was kept in about
  two of every five formulas that cache a number, by whole columns, and the rest were
  recalculated; in a document written from scratch with a few formulas every cached number is
  recalculated, and which of the two cases a document is was not found (not the generator, not the
  size up to 60 000 formulas, not the order of the sheets). The reader flags every formula that
  does not cache a text, so a formula that reads an empty cell and caches a 0 is empty for the
  formulas that read it, where the oracle keeps the number 0 (`R<>""` is true). Closes in M2.7.
- A formula that reads a volatile one (`NOW()`, `OFFSET`) is recalculated even with a cached
  string, as in XLSX; a formula that reads a formula without cache is not recalculated in XLSX
  in a document of a few formulas, but is in the private books, so the reader and the
  recalculation keep the formulas that read a stale one as due. Closes in M2.7.
