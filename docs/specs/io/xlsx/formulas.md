# XLSX formulas

Formula elements read by `sheetrs-xlsx`: types, cached results, shared groups and array formulas.

## Observations

| Behaviour | Test |
| --- | --- |
| Of the cached results of formula cells only a plain formula's number is trusted on load, and the non-empty text of a plain or shared formula when the package names Excel or `LibreOffice` as the program that saved it; booleans, errors, dates, empty text, the numbers of shared formulas, array formulas, and missing caches are recalculated, and a data table is an empty cell. | `plain_number_cache_trusted`, `text_cache_trusted_known_apps_only` and `shared_formula_text_cache_trusted` in `sheetrs-xlsx` |
| When the plain formulas of the workbook cache zeros and no non-zero number or trusted text, every formula is flagged stale; a workbook that caches a text alone is trusted. The program is read from the first `<Application>` of `docProps/app.xml`, and a part that cannot be read or has a prefix on that element names none. | `zero_only_caches_make_every_formula_stale` in `sheetrs-xlsx` |
| What the workbook says about calculating on load (`fullCalcOnLoad`, `forceFullCalc`, a manual `calcMode`) changes nothing: `LibreOffice` loads it as any other, so the reader flags the same formulas. | `full_calc_load` in `sheetrs-xlsx` |
| An array formula of one cell whose `<c>` has a `cm` attribute is dynamic, whatever the attribute holds, and the reader keeps that mark for the recalculation; an array of several cells is not marked. | `one_cell_array_cm_dynamic` in `sheetrs-xlsx` |
| The `t` of a formula is `normal`, `shared`, `array` or `dataTable`, written exactly; any other value, and a shared group below zero, drops the formula and keeps the cell value as a constant. The group number is an integer prefix and a shared formula without a group is an ordinary one. | `formula_types_shared_groups` in `sheetrs-xlsx` |
| An array formula fills every cell of its `ref` with its text, as cells to recalculate: later cells that hold a formula replace it, later constants do not, and earlier cells in the area are replaced. The `ref` has to start at the cell that holds the formula, in the grammar of the shared `ref`, or the cell is dropped with its cached value; a range whose end is a column alone or an incomplete row fills only its first row, and a reversed range counts as its normalized form. An empty text fills the area too. Areas are cut at the sheet. | `array_formulas_fill_area` in `sheetrs-xlsx` |
| A shared formula group is kept only when one of its anchors (a cell with formula text or a `ref`) has a `ref` that covers the anchor itself; otherwise the anchor and every dependent of the group are empty cells, a dependent whose group has no anchor included. One valid anchor keeps the whole group, whichever order the anchors come in. A member of a dropped group writes nothing: where it shared an address with another cell, in either order, that cell stays. | `formula_types_shared_groups` in `sheetrs-xlsx` |
| A `ref` is a cell, or two corners (cells, columns or rows) in either order, followed by spaces only (a tab, line feed or no-break space, written as a character reference, rejects it); letters in any case, `$` before a column or a row, a `+` before a row, leading zeros, and rows beyond the sheet are accepted in the end corner. The end corner is lenient: with a column valid in the sheet followed by a digit or a sign and a row that is zero, negative or beyond the sheet, anything after the column is ignored and the range runs to the last row; a row inside the sheet must be followed by nothing. The end corner may be a column alone, with or without `$`; a column alone or a row alone is not a cell reference on its own. | `formula_types_shared_groups` in `sheetrs-xlsx` |
| A formula that is exactly `#REF!`, in any case, is a name that is not found (`#NAME?`) and is kept as `#ref!`, and so is a `#REF!` inside a longer formula that no sheet name goes before; `S1!#REF!` is the error of a reference and is kept as it is, and so is `#REF!` in the formula of a name. The one exception is a formula that is exactly `#REF!` and comes after a formula in its column that is exactly the name of a sheet of the workbook, `!` and `#REF!`: `LibreOffice` reads it, and each one that follows without another formula between them, as the error of a reference. A cell without formula does not end the run; the run does not go from a column to the next or from a sheet to the next. | `reference_error_alone_follows_sheet_error` (oracle) and `reference_errors_read_and_written_as_libreoffice` in `sheetrs-xlsx` |

## Open defects

- `Missing!#REF!`, where `Missing` is not a sheet of the workbook, is `#NAME?` in `LibreOffice` and
  `#REF!` in the engine, which keeps the error of a reference without the name of its sheet
  (`ReferenceError` of `sheetrs-formula`); it closes with the reading of the sheet names by the parser
  (M7).
- A plain formula with a number cached is flagged as trusted, but LibreOffice
  recalculates it when its text does not compile (`<f>  </f>` is `Err:520`), when it is volatile
  (`NOW()`) and when it is circular or evaluates to an error.
- An array formula over the whole sheet (`A1:XFD1048576`) makes LibreOffice fail to load the
  file, and the reader refuses it; see [storage limits](../../model/storage.md).
