# Copy, Cut and Paste

`Operation::Copy`, `Operation::Cut` and `Operation::Paste` of `sheetrs-ops` act on a reference (cells,
rows, columns or a whole sheet; a defined name is `Error::UnsupportedReference`). Observed through
`sheetrs-testkit` with LibreOffice 26.8 (`.uno:Copy`, `.uno:Cut` and `.uno:Paste`), in one document
and, with two documents open, from one to the other.

## The clipboard

`Clipboard` is a handle to a clipboard. `Clipboard::global()` is a handle to the one of the process,
which every workbook, thread and plan shares, and `Clipboard::new()` is one that no other handle
reaches (tests and independent plans). A clone of a handle is another handle to the same clipboard.
`apply` and `execute` use the global one; `apply_in` and `execute_with` take the handle to use.
Tests and plans that run at the same time use `execute_with` or `apply_in` with `Clipboard::new()`,
or they overwrite each other's snapshot.

What `Copy` and `Cut` put on the clipboard is a snapshot that holds what a paste reads and nothing of
the workbook it came from: the values, formulas as text, styles, formatted texts and array formulas
of the cells, the names of the sheets of the workbook and of its defined names as text, and the
grammar of its formulas. A paste in another workbook, or of a copy, reads only the snapshot, so the
workbook it came from can change or be gone (tests: `source_edit_after_copy_keeps_paste`).
A cut also keeps `Workbook::structure_fingerprint` of its workbook right after the cells were
emptied; it covers the names and order of the sheets, the places and texts of the formulas, array
areas and defined names, and not the values the cells hold nor the cells without a formula, so a
calculation, or a value written or emptied, does not change it. A paste in that workbook rewrites the formulas that read the cells only while the fingerprint
is still the one of the workbook. Otherwise (rows inserted or deleted, a sheet moved, a formula
replaced, any other change of that structure between the `Cut` and the `Paste`) it writes the
block with the styles, formatted texts and arrays it had, the references that cover only cells of
the block following them and every other reference reading what it read, and rewrites no formula of
the workbook. It never fails for a reference or a name (tests:
`cut_after_rows_change_arrives_intact`,
`cut_after_change_keeps_outside_reads_styles`,
`cut_keeps_reading_outside_after_change` and
`plan_cut_follows_after_calculation_or_find`).
The next `Copy` or `Cut`, in any workbook, replaces the snapshot; a paste does not empty it.

- `Copy { target }` and `Cut { target }` put the cells that `target` covers on the clipboard: values,
  formulas, styles, formatted texts and array formulas.
- `Paste { target }` writes the clipboard with its first cell at the first cell of `target`, in any
  sheet of any workbook. For a row (or a column) it is the first cell of the row (or column).
- What `Paste` writes replaces what it covers: the cells that the clipboard holds empty empty the
  cells they cover, and the styles are those of the clipboard when the workbook is the one the cells
  come from (a copy, or a cut whether or not the workbook changed since); in another workbook the
  styles are not written.
- Pasting in the workbook the cells come from is as described in the first rows of the table below.
  Pasting in another workbook (`Workbook::identity` tells them apart; a clone is another workbook)
  is described in the rows that start with "In another workbook".

## What can make a paste fail

The clipboard keeps its snapshot after a refused paste, and a cut keeps waiting for its paste. The
cells that a `Cut` emptied stay empty: a refused paste does not undo the cut. The errors that are
found before anything is written leave the workbook that is pasted into as it was; the two found
while writing are marked below.

| Error | When | What the workbook holds |
| --- | --- | --- |
| `PasteOutOfRange` | The cells do not fit the sheet from the first cell of `target`. | Unchanged. |
| `ArrayFormula` | The rectangle the cells would cover cuts an array formula of the destination. | Unchanged. |
| `NoSuchSheet` | The sheet of `target` is not in the workbook. | Unchanged. |
| `UnsupportedReference` | `target` is a defined name. | Unchanged. |
| `SharedFormula` | A shared formula that the paste has to read (the formulas that follow a cut) cannot be read; found before writing. | Unchanged. |
| `SharedFormula` | The shared formulas of a sheet that the paste writes in cannot be written out; found while writing. | A paste that makes the formulas follow a cut puts back a copy of the workbook taken before writing; any other paste may have written some shared formulas out as the text they stand for, which keeps the content. No test reaches it. |
| `ExternalReference` | Only in another workbook: a formula reads a sheet other than the one the cells came from, or that sheet outside the block, or a defined name that the destination does not define. Never in the workbook the cells come from. | Unchanged. |
| `Limit` | A text does not fit the tables of the workbook (the capacities that `sheetrs_core::LimitError` names); found while writing. | As for the second `SharedFormula`. No test reaches it. |

A paste refused after a `Cut` leaves the snapshot on the clipboard, so the cells that the cut emptied
can be pasted again elsewhere, in the workbook they came from or in another one.

The other errors are tested in `ops.rs`: `oversized_paste_refused`,
`missing_target_refused_clipboard_kept`, the two array tests,
and `another_workbook_refuses_sheet_or_name_reads` (which
also shows that the cut stays pending). The failures of `SharedFormula` and `Limit` have no test.

## Observations

| Behaviour | Test |
| --- | --- |
| A copy pastes its formulas as they read from the new place: relative references move with the cells, absolute ones stay, and the sheet of a reference is kept. | `copy_formulas_read_new_place` (scenario `copy_same_sheet`) in `sheetrs-ops` (oracle) and `copy_formulas_read_new_place` in `sheetrs-ops` |
| Pasted in another sheet, a reference that names no sheet reads the cell of the sheet it is pasted in; one that names a sheet keeps it and moves with the cells. | scenario `copy_other_sheet` of the same oracle test, and `copy_other_sheet_reads_sheet` in `sheetrs-ops` |
| A copy that overlaps its own source pastes the cells as they were copied; the clipboard stays after a paste, so it pastes again, in any sheet. | scenarios `copy_overlap` and `copy_twice` of the same oracle test |
| A copy keeps the source as it was and what reads it. | `copy_formulas_read_new_place` in `sheetrs-ops` |
| A cut empties its cells at once, with their styles and formatted texts; the formulas that read them keep their text until the paste, and every formula of the workbook is marked to calculate again. | scenario `cut_same_sheet` of `cut_empties_cells_readers_follow_paste` in `sheetrs-ops` (oracle) and `cut_empties_cells_readers_follow_paste` in `sheetrs-ops` |
| At the paste of a cut, the references that cover only cells of the cut follow them, absolute ones included, in the formulas of every sheet and in the defined names; one that covers other cells too, or a range of sheets, stays. | same oracle test (scenarios `cut_same_sheet`, `cut_one_cell`, `cut_a_range_of_sheets`, `cut_a_cell_inside_a_range_of_sheets`) |
| The cells that were cut keep their references to cells outside the cut; the references they have to cells of the cut follow the cells. | scenario `cut_same_sheet` of the same oracle test |
| Cut to another sheet, the references that follow name the sheet the cells go to, and a formula that moves to another sheet names the sheet it was in where its reference named none. | scenarios `cut_other_sheet` and `cut_a_formula_to_another_sheet` of the same oracle test, and `cut_other_sheet_names_sheet` and `cut_formula_other_sheet_keeps_reading` in `sheetrs-ops` |
| A second paste of what was cut is a copy of the cells as they were cut, with their formulas as they were then; what reads the cells followed them once. | scenario `cut_same_sheet` (paste at `A12`) of the same oracle test, and `second_cut_paste_copies` in `sheetrs-ops` |
| Cutting onto the same place changes nothing; a destination that overlaps the source moves the cells. | scenarios `cut_in_place` and `cut_overlapping` of the same oracle test |
| A formula that reads a cell that a paste overwrites keeps reading it. | scenario `cut_over_a_cell_that_is_read` of the same oracle test |
| A paste replaces the cells it covers, the ones that the clipboard holds empty included, and their styles; a source without a style takes the style off what it covers; a cut moves the styles. | `paste_replaces_cells_moves_styles` in `sheetrs-ops` (oracle) and `paste_replaces_cells_styles` in `sheetrs-ops` |
| Rows and columns copied or cut are pasted whole from the first cell of the line; a paste that does not fit the sheet from where it starts is refused as `Error::PasteOutOfRange`, the oracle does nothing, and the workbook stays as it was. | `whole_rows_columns_paste_first_cell` in `sheetrs-ops` (oracle, with scenario `paste_beyond_the_sheet` in `paste_leaves_hidden_rows_unchanged`) and `whole_lines_paste_first_cell` and `oversized_paste_refused` in `sheetrs-ops` |
| A cut of whole rows or columns makes the references to whole lines that lie inside them follow, and the ones to other lines stay. | scenarios `cut_a_column`, `cut_a_row` and `cut_cells_that_read_whole_lines` of the same oracle test |
| The hidden rows of the source are copied and cut with the rest, and no row of the destination is hidden or shown by a paste. | scenarios `copy_over_hidden_rows` and `cut_hidden_rows` of `paste_leaves_hidden_rows_unchanged` in `sheetrs-ops` (oracle) |
| A whole array formula is copied or cut with its area; a paste over a whole array replaces it, and one over a part of it is refused (`Error::ArrayFormula`, the oracle does nothing). | `sheet_ranges_arrays_copy_cut` in `sheetrs-ops` (oracle) and the two array tests of `sheetrs-ops` |
| A copy shifts the relative references of a range of sheets as it does the others, and a cut leaves them as they are. | scenarios `copy_a_range_of_sheets` and `cut_a_range_of_sheets` of the same oracle test |
| The shared formulas that are copied or cut are read as the formulas they stand for; the sheet that a cut empties or that a paste writes is written out without shared groups. | `shared_formulas_copy_cut_expanded` in `sheetrs-ops` |
| A reference that leaves the sheet when copied is `#REF!`. | `reference_leaving_sheet_errors` in `sheetrs-ops` |
| A paste with an empty clipboard, and a copy of a reference that covers no cell, change nothing; a reference to a sheet that is not there, or a defined name, is refused and the clipboard keeps what it held. | `empty_clipboard_pastes_nothing` and `missing_target_refused_clipboard_kept` in `sheetrs-ops` |
| `execute` calculates before a replacement by values that follows a paste, and `Cut` and `Paste` make the next replacement calculate again. | `plan_calculates_paste_before_values` in `sheetrs-ops` |
| In another workbook, a copy and a cut write the formulas as they read from the new place: the references to cells outside the block move as in a copy (relative ones with the cells, absolute ones stay), a reference that covers only cells of the block follows them, absolute ones included, and a reference that names a sheet and covers only cells of the block names the sheet the cells are pasted in. | scenarios `copy_to_another_document`, `cut_to_another_document`, `copy_what_reads_outside_the_block` and `a_sheet_of_the_block_in_the_other_document` of `copy_or_cut_into_another_document` and `block_sheet_name_becomes_paste_sheet` in `sheetrs-ops` (oracle), and `copy_into_another_workbook_rereads_references` and `block_sheet_name_becomes_paste_sheet` in `sheetrs-ops` |
| In another workbook, a formula that reads a defined name keeps reading the name of that workbook when it has one. | scenario `a_name_that_the_other_document_has` of the same oracle test, and `another_workbook_refuses_sheet_or_name_reads` in `sheetrs-ops` |
| A cut pasted in another workbook leaves the cells it was taken from empty and every formula that read them as it was, which keeps reading the empty cells; what was cut is then a copy, so a paste in the workbook it came from changes no formula that read the cells. | scenarios `cut_to_another_document` and `paste_back_in_the_source_after_a_cut_to_another_document` of the same oracle test, and `cut_into_another_workbook_leaves_source` in `sheetrs-ops` |
| A cut pasted first in its own workbook makes the formulas that read the cells follow them, and a later paste in another workbook writes the cells as they were cut. | scenario `paste_in_another_document_after_a_cut_pasted_in_the_source` of the same oracle test |
| What happens to the workbook the cells come from after the `Copy` does not change what is pasted, and the workbook may be dropped. | `source_edit_after_copy_keeps_paste` in `sheetrs-ops` |
| A sheet renamed between the `Cut` or `Copy` and the `Paste` does not stop the formulas from following a cut, and a copy and a cut name the sheet by its new name; the snapshot of the clipboard, and the structural fingerprint that tells whether the workbook is as the cut left it, follow the rename of a sheet of the workbook the cells come from (see [Rename](rename.md)). | `copied_block_follows_sheet_rename` in `sheetrs-ops` (oracle) and `cut_follows_after_sheet_rename` in `sheetrs-ops` |
| A cut pasted in its own workbook, left as the cut left it, makes the formulas follow; after rows were inserted or deleted, or a sheet moved, the paste rewrites no formula and writes the block with its styles and the references it had. A calculation, or a `Find` in a plan, between the cut and the paste does not stop the formulas from following. | `cut_left_workbook_still_follows` and `cut_after_rows_change_arrives_intact`, `cut_after_change_keeps_outside_reads_styles`, `cut_keeps_reading_outside_after_change` and `plan_cut_follows_after_calculation_or_find` in `sheetrs-ops` (not compared with the oracle) |
| In another workbook, a formula that names a sheet the cells did not have in their workbook is `#REF!`; the oracle gives `#REF!` as the result (its text, `''#$''.A10`, has no form in the model), and does not read the sheet of that name that the other workbook has. | `unknown_sheet_errors_other_workbook` in `sheetrs-ops`; the oracle result is read with a probe, not by a test |
| Sheet names are compared without regard to case. | `sheet_names_compare_ignoring_case` in `sheetrs-ops` |
| Every handle of the global clipboard reaches the same snapshot, a new clipboard is its own, and two workbooks of two threads can paste the same clipboard. | `global_clipboard_handles_share_contents` and `two_workbooks_share_clipboard` in `sheetrs-ops` |
| `Workbook::identity` is the same for a workbook while it is edited and put back, and different for each workbook and clone. | `restore_keeps_identity_clone_new` in `sheetrs-core` |
| `Workbook::write_block` replaces a rectangle by a block of cells, styles, formatted texts and arrays, and changes nothing when the rectangle cuts an array or the block holds a shared formula. | `crates/sheetrs-core/tests/blocks.rs` |
| `relocate` rewrites the references that follow a rectangle that moves. | `relocate::tests` in `sheetrs-formula` |
| After a paste of a cut that makes the formulas follow, the references of the selection that lie inside the cut block move with the cells to the sheet and place they are pasted at, and those that lie only partly in it stay. This is a decision of SheetRS: the oracle has no selection that outlives an operation. | `selection_follows_cut_cells` in `sheetrs-ops` |
| `PasteSpecial` with the flags of strings, numbers, formulas and formats, and with `skip_empty`, leaves what the oracle leaves (`.uno:InsertContents` with `Flags` and `SkipEmptyCells`): the cells the flags do not take keep what they hold; a formula whose value is taken and whose formula is not becomes its value; the empty cells of the clipboard empty the cells they cover when numbers are taken and they are not skipped; formats alone change no value. | `everything_pastes_all`, `values_drop_formulas`, `values_formulas_both`, `formulas_only_keep_constants`, `text_only`, `numbers_only_empty_cells`, `dates_alone_paste_nothing`, `formats_only_keep_values`, `values_formats`, `skip_empty_keeps_cells` and `skip_empty_values` in `sheetrs-ops` |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| Special paste is not modelled with an operation (`Add`, `Subtract`, `Multiply`, `Divide`), transposed, or shifting the cells it covers, and dates are not told from numbers (they need number formats). Measured (`sheetrs-testkit/data/paste_special_observations.tsv`): a number over a number gives the operation; a text over a text stays; an empty cell of the clipboard counts as 0 (`600/empty` is `Err:519`); a formula of the clipboard over a number is the formula `7+(A6+B6)`, and over an empty cell `(SUM(A6:A7))+0`; transposed, the references of the formulas that point inside the block are transposed with it (`A1+B1` becomes `A6+A7`); shifting inserts the cells where the paste goes. | M4 | Transposing references needs a rewrite of references in `sheetrs-formula` that no other operation uses; the operations and the shifts are measured but not written. |
| A special paste over or of an array formula is `Error::UnsupportedPaste`. | M4 | It needs a probe of what the oracle leaves of a partly pasted array. |
| A rectangle that covers only a part of an array formula is `Error::ArrayFormula` for `Copy` and `Cut`; in the oracle the clipboard takes the whole array. | M3 | The rectangle has to grow to the arrays it touches, and a cut of a part of an array was not measured against that growth. |
| The widths of copied columns and the heights of copied rows are not carried to the destination, and neither the ones of a cut. | M3 | The model keeps the widths in the `<cols>` text and the heights in the attributes of the rows, and ODS keeps no columns (see [Hide and Show Columns](hide-columns.md)). |
| The references that the model carries without reading (conditional formats, data validations and what else the part of the sheet around its cells holds) do not follow a cut. | M3 | They need `relocate` over the formulas of that text, as `frame::adjust` does for insertions and deletions. |
| A relative reference that leaves the sheet when pasted is `#REF!` in the model; the oracle writes the error for each coordinate of the reference, and no test compares that text. | M3 | The printer has no form for a reference with one coordinate lost. |
| A target that is a range larger than the clipboard is read only at its first cell; no test measures what the oracle does with it. | M3 | It needs a probe of the repeat of the clipboard over a selection and a decision on how a plan names it. |
| Notes, merged cells, conditional formats and validations of the cells copied or cut are outside the model, so they are not copied or moved. | M3 | The model has no counterpart for them. |
| The formulas of every sheet are marked to calculate after a cut or a paste, where the oracle calculates only the dependents of the cells. | M3 | `Clear` and `ToValues` already flag only the readers of the cells they change (`sheetrs_calc::formulas_that_read`); a cut and a paste also move formulas and rewrite what reads them, and the rule of the oracle for those has no scenario with results that no formula gives (as `stale_after_structure_edits` has for lines, sheets, clears and conversions). |
| A paste whose text does not fit the tables of the workbook (`Error::Limit`) leaves the workbook with the content it had, as the table of errors says (a paste that makes no formula follow may leave the shared formulas of the sheet written out as text); no test makes the limit fail. | M3 | The capacities are those that `sheetrs_core::LimitError` names, fixed by the types of the store; no workbook a test can build reaches them, and making them configurable for a test would add a setting that nothing else needs. |
| What the oracle does with a paste after operations between the `Cut` or `Copy` and the `Paste` (rows inserted or deleted, sheets moved or deleted) is not measured; the model pastes the snapshot and, for a cut whose workbook changed, rewrites no formula. A deletion of a sheet has no operation yet, so only insertions, deletions and a sheet move are tested; a rename of a sheet is measured (see below). | M3 | The probe has to run the operations between the two commands, and the plan needs an operation that deletes sheets. |
| In another workbook the styles of the cells are not written, where the oracle writes them (a background of the copied cells is on the pasted ones). | M3 | The styles are numbers of the package they come from; carrying them needs the definitions of those styles added to the styles of the package that is pasted into. |
| A paste of a cut in its own workbook after a change of the structure does not examine the defined names the formulas read: a name that was scoped to the sheet the cells came from, or deleted since the cut, is read as it is by the text of the formula in the sheet pasted into. | M3 | No test builds a name scoped to a sheet, or deletes one, between the two commands, and the oracle has not been probed for them. |
| `Workbook::structure_fingerprint` is a pass over every cell, run by each `Cut` and by each paste of a cut in its own workbook. | M7 | The vectorized core can keep a counter of the changes that move coordinates, which a pass over the cells does not need; the cost has not been measured on the production workbook. |
| In another workbook a formula that reads another sheet, or its own sheet outside the block, or a defined name that the workbook lacks, is `Error::ExternalReference`: the oracle pastes it, writing the reference as one to a document with no name (`''#$'S2'.A10`, whether the other workbook has a sheet `S2` or not) and creating the name in the other document, over the cells of the block when it reads them. | M3 | The formula tree has no reference to another document, and a name created in the other workbook needs the same rule for the names that read cells outside the block, which no test measures. |
| A reference that covers only cells of the block and has one absolute axis (`$A1`) is made to follow them in another workbook; no test measures it. | M3 | The probe has to read a reference with one absolute axis. |
| Cells pasted between a workbook in XLSX grammar and one in ODS grammar are translated by reading and printing each formula; no test pastes between the two. | M3 | The bench needs a workbook loaded from ODS in the pair. |
| A formula text that cannot be read (not parsed, or an ODS text without `of:=`) stays as it is in a cut or a copy, without an error. | M3 | It needs a decision on whether such texts exist in a loaded workbook. |
| A paste of a cut moves the names it rewrites to the end of the list of names, and reads the references without sheet of a name of the workbook as of the first sheet; the oracle is not compared on either. | M3 | The bench has no case with names that read cells of the cut block without a sheet. |
| No test cuts cells into or from a sheet whose name needs quotes (`My Sheet`, `O'Brien`). | M3 | The filter of the formulas that follow depends on the quoted text, and no case builds one. |
