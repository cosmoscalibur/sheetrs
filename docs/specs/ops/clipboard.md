# Copy, Cut and Paste

`Operation::Copy`, `Operation::Cut` and `Operation::Paste` of `sheetrs-ops` act on a reference (cells,
rows, columns or a whole sheet; a defined name is `Error::UnsupportedReference`). The clipboard is
state of the executor, as the selection is: `apply_in` takes a `Clipboard` and `execute` keeps one
for the whole plan. Observed through `sheetrs-testkit` with LibreOffice 26.8 (`.uno:Copy`, `.uno:Cut`
and `.uno:Paste`).

- `Copy { target }` and `Cut { target }` put the cells that `target` covers on the clipboard: values,
  formulas, styles, formatted texts and array formulas.
- `Paste { target }` writes the clipboard with its first cell at the first cell of `target`, in any
  sheet. For a row (or a column) it is the first cell of the row (or column).
- What `Paste` writes replaces what it covers: the cells that the clipboard holds empty empty the
  cells they cover, and the styles are those of the clipboard.

## Observations

| Behaviour | Test |
| --- | --- |
| A copy pastes its formulas as they read from the new place: relative references move with the cells, absolute ones stay, and the sheet of a reference is kept. | `a_copy_pastes_its_formulas_as_they_read_from_the_new_place_as_the_oracle_does` (scenario `copy_same_sheet`) in `sheetrs-ops` (oracle) and `a_copy_pastes_its_formulas_as_they_read_from_the_new_place` in `sheetrs-ops` |
| Pasted in another sheet, a reference that names no sheet reads the cell of the sheet it is pasted in; one that names a sheet keeps it and moves with the cells. | scenario `copy_other_sheet` of the same oracle test, and `a_copy_to_another_sheet_reads_that_sheet_where_it_named_none` in `sheetrs-ops` |
| A copy that overlaps its own source pastes the cells as they were copied; the clipboard stays after a paste, so it pastes again, in any sheet. | scenarios `copy_overlap` and `copy_twice` of the same oracle test |
| A copy keeps the source as it was and what reads it. | `a_copy_pastes_its_formulas_as_they_read_from_the_new_place` in `sheetrs-ops` |
| A cut empties its cells at once, with their styles and formatted texts; the formulas that read them keep their text until the paste, and every formula of the workbook is marked to calculate again. | scenario `cut_same_sheet` of `a_cut_empties_the_cells_and_the_formulas_that_read_them_follow_at_the_paste` in `sheetrs-ops` (oracle) and `a_cut_empties_the_cells_at_once_and_what_reads_them_follows_at_the_paste` in `sheetrs-ops` |
| At the paste of a cut, the references that cover only cells of the cut follow them, absolute ones included, in the formulas of every sheet and in the defined names; one that covers other cells too, or a range of sheets, stays. | same oracle test (scenarios `cut_same_sheet`, `cut_one_cell`, `cut_a_range_of_sheets`, `cut_a_cell_inside_a_range_of_sheets`) |
| The cells that were cut keep their references to cells outside the cut; the references they have to cells of the cut follow the cells. | scenario `cut_same_sheet` of the same oracle test |
| Cut to another sheet, the references that follow name the sheet the cells go to, and a formula that moves to another sheet names the sheet it was in where its reference named none. | scenarios `cut_other_sheet` and `cut_a_formula_to_another_sheet` of the same oracle test, and `a_cut_to_another_sheet_names_the_sheet_where_a_reference_is_no_longer_in_its_own` and `a_formula_that_is_cut_to_another_sheet_keeps_reading_the_cells_it_read` in `sheetrs-ops` |
| A second paste of what was cut is a copy of the cells as they were cut, with their formulas as they were then; what reads the cells followed them once. | scenario `cut_same_sheet` (paste at `A12`) of the same oracle test, and `a_second_paste_of_what_was_cut_is_a_copy_of_the_cells_as_they_were_cut` in `sheetrs-ops` |
| Cutting onto the same place changes nothing; a destination that overlaps the source moves the cells. | scenarios `cut_in_place` and `cut_overlapping` of the same oracle test |
| A formula that reads a cell that a paste overwrites keeps reading it. | scenario `cut_over_a_cell_that_is_read` of the same oracle test |
| A paste replaces the cells it covers, the ones that the clipboard holds empty included, and their styles; a source without a style takes the style off what it covers; a cut moves the styles. | `a_paste_replaces_what_it_covers_and_the_styles_and_cuts_move_the_styles` in `sheetrs-ops` (oracle) and `a_paste_replaces_the_cells_it_covers_the_empty_ones_of_the_copy_and_the_styles_too` in `sheetrs-ops` |
| Rows and columns copied or cut are pasted whole from the first cell of the line; a paste that does not fit the sheet from where it starts is refused as `Error::OutOfRange`, the oracle does nothing, and the workbook stays as it was. | `whole_rows_and_columns_are_pasted_from_their_first_cell_and_a_paste_that_does_not_fit_is_refused` in `sheetrs-ops` (oracle, with scenario `paste_beyond_the_sheet` in `hidden_rows_are_not_changed_by_a_paste_and_a_paste_beyond_the_sheet_is_refused`) and `whole_lines_are_pasted_from_their_first_cell_and_refused_elsewhere` and `a_paste_that_does_not_fit_the_sheet_is_refused` in `sheetrs-ops` |
| A cut of whole rows or columns makes the references to whole lines that lie inside them follow, and the ones to other lines stay. | scenarios `cut_a_column`, `cut_a_row` and `cut_cells_that_read_whole_lines` of the same oracle test |
| The hidden rows of the source are copied and cut with the rest, and no row of the destination is hidden or shown by a paste. | scenarios `copy_over_hidden_rows` and `cut_hidden_rows` of `hidden_rows_are_not_changed_by_a_paste_and_a_paste_beyond_the_sheet_is_refused` in `sheetrs-ops` (oracle) |
| A whole array formula is copied or cut with its area; a paste over a whole array replaces it, and one over a part of it is refused (`Error::ArrayFormula`, the oracle does nothing). | `ranges_of_sheets_and_array_formulas_are_copied_and_cut_as_the_oracle_does` in `sheetrs-ops` (oracle) and the two array tests of `sheetrs-ops` |
| A copy shifts the relative references of a range of sheets as it does the others, and a cut leaves them as they are. | scenarios `copy_a_range_of_sheets` and `cut_a_range_of_sheets` of the same oracle test |
| The shared formulas that are copied or cut are read as the formulas they stand for; the sheet that a cut empties or that a paste writes is written out without shared groups. | `shared_formulas_are_copied_and_cut_as_the_formulas_they_stand_for` in `sheetrs-ops` |
| A reference that leaves the sheet when copied is `#REF!`. | `a_reference_that_leaves_the_sheet_when_copied_is_an_error` in `sheetrs-ops` |
| A paste with an empty clipboard, and a copy of a reference that covers no cell, change nothing; a reference to a sheet that is not there, or a defined name, is refused and the clipboard keeps what it held. | `the_clipboard_is_empty_until_something_is_copied_and_an_empty_one_pastes_nothing` and `a_missing_sheet_or_a_name_is_refused_and_the_clipboard_keeps_what_it_held` in `sheetrs-ops` |
| `execute` calculates before a replacement by values that follows a paste, and `Cut` and `Paste` make the next replacement calculate again. | `a_plan_calculates_what_a_paste_wrote_before_it_turns_it_into_values` in `sheetrs-ops` |
| `Workbook::write_block` replaces a rectangle by a block of cells, styles, formatted texts and arrays, and changes nothing when the rectangle cuts an array or the block holds a shared formula. | `crates/sheetrs-core/tests/blocks.rs` |
| `relocate` rewrites the references that follow a rectangle that moves. | `relocate::tests` in `sheetrs-formula` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| There is no special paste (only values, only formats, transposed, without empty cells, with an operation): `Paste` always writes everything. | M3 | The oracle's `.uno:PasteSpecial` takes flags and the shape of an operation that carries them is not decided. |
| A rectangle that covers only a part of an array formula is `Error::ArrayFormula` for `Copy` and `Cut`; in the oracle the clipboard takes the whole array. | M3 | The rectangle has to grow to the arrays it touches, and a cut of a part of an array was not measured against that growth. |
| The widths of copied columns and the heights of copied rows are not carried to the destination, and neither the ones of a cut. | M3 | The model keeps the widths in the `<cols>` text and the heights in the attributes of the rows, and ODS keeps no columns (see [Hide and Show Columns](hide-columns.md)). |
| The selection does not follow the cells of a cut: a reference that was selected stays where it was. | M3 | The shape of the operations on a selection is open (see [Select](select.md)). |
| The references that the model carries without reading (conditional formats, data validations and what else the part of the sheet around its cells holds) do not follow a cut. | M3 | They need `relocate` over the formulas of that text, as `frame::adjust` does for insertions and deletions. |
| A relative reference that leaves the sheet when pasted is `#REF!` in the model; the oracle writes the error for each coordinate of the reference, and no test compares that text. | M3 | The printer has no form for a reference with one coordinate lost. |
| A target that is a range larger than the clipboard is read only at its first cell; no test measures what the oracle does with it. | M3 | It needs a probe of the repeat of the clipboard over a selection and a decision on how a plan names it. |
| Notes, merged cells, conditional formats and validations of the cells copied or cut are outside the model, so they are not copied or moved. | M3 | The model has no counterpart for them. |
| The formulas of every sheet are marked to calculate after a cut or a paste, where the oracle calculates only the dependents of the cells. | M7 | It needs the dependency graph to mark only the dependents (see the same defect in [Clear](clear.md)). |
| A paste of a cut whose text does not fit the tables of the workbook (`Error::Limit`) leaves the workbook as it was; no test makes the limit fail. | M3 | The limits are reached only with a workbook of that size, which the tests do not build. |
| Operations between a cut and its paste (an insertion above the cut cells, a sheet renamed or deleted and made again with the same name) are not measured: the clipboard keeps the coordinates, the sheet name and the formula texts of the moment of the copy. | M3 | The probe has to run the operations between the two commands. |
| A formula text that cannot be read (not parsed, or an ODS text without `of:=`) stays as it is in a cut or a copy, without an error. | M3 | It needs a decision on whether such texts exist in a loaded workbook. |
| A paste of a cut moves the names it rewrites to the end of the list of names, and reads the references without sheet of a name of the workbook as of the first sheet; the oracle is not compared on either. | M3 | The bench has no case with names that read cells of the cut block without a sheet. |
| No test cuts cells into or from a sheet whose name needs quotes (`My Sheet`, `O'Brien`). | M3 | The filter of the formulas that follow depends on the quoted text, and no case builds one. |
