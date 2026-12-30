# References

What an operation of `sheetrs-ops` acts on is a reference, and the kind of the reference decides
which operations take it. `find`, `take_part` and `offset` are not kinds of reference and are not
operations that change the workbook: they are methods that take a reference and return references,
so they are not in the table of what each kind supports (see [Methods that return
references](#methods-that-return-references)).

| Kind | Type | What it names |
| --- | --- | --- |
| Sheet | `SheetRef` | a whole sheet |
| Columns | `ColumnsRef` | `count` columns from `first` of a sheet |
| Rows | `RowsRef` | `count` rows from `first` of a sheet |
| Cells | `CellsRef` | the rectangle from `first` to `last` of a sheet |
| Name | `NameRef` | a defined name, as the range it points at |

## What each kind supports

| Operation | Sheet | Columns | Rows | Cells | Name |
| --- | --- | --- | --- | --- | --- |
| `Delete` | the sheet goes | the columns go | the rows go | `UnsupportedReference` | the name goes, not the cells it points at |
| `Insert` | `UnsupportedReference` (`AddSheet` adds a sheet) | as many columns as it covers, before its first | as many rows as it covers, before its first | `UnsupportedReference` | `UnsupportedReference` (`AddName` defines a name) |
| `Hide`, `Show` | the sheet | the columns | the rows | `UnsupportedReference` | `UnsupportedReference` |
| `Clear`, `ToValues` | every cell | its cells | its cells | its cells | the cells of its range |
| `Copy` (one or several references, see [clipboard](clipboard.md)) | every cell | its cells | its cells | its cells | the cells of its range |
| `Cut` | every cell | its cells | its cells | its cells | `UnsupportedReference` |
| `Paste`, `PasteSpecial` | its first cell, `A1` | its first cell | its first cell | its first cell | the first cell of its range |
| `FindReplace`, where it looks | its cells | its cells | its cells | its cells | the cells of its range |

An operation checks the kind of every reference that an expression gives before anything changes.
A kind it does not take is `Error::UnsupportedReference`, which names the operation and the kind.

## Methods that return references

None of them changes the workbook, and each takes the references it works on and gives references.

| Method | What it does with a reference | What it gives |
| --- | --- | --- |
| `find` | looks for a text inside the cells that the reference covers, in the text that the edit line of each cell shows (a number is looked at as its digits, a date as its date): the search is narrowed to the reference | references to cells (`CellsRef`, one per cell that matches), whatever it looked in. See [Find](find.md) |
| `take_part` | widens the reference to a part of what it spans: its sheet (`Part::Sheet`), its columns (`Part::Columns`) or its rows (`Part::Rows`) | the reference to that part |
| `offset` | moves the reference a number of rows and columns, with the same size | the reference at the place it moved to |
| `used_range` | takes the sheet of the reference | the rectangle of cells that holds a value or a formula, from the first to the last of them in rows and columns; none for an empty sheet |
| `span` | takes two references of the same kind (both columns, both rows or both cells) in the same sheet | the reference from the start of the first to the end of the second, whichever comes first: the columns, the rows or the rectangle that holds both |

`take_part` takes also the line at an end of what the reference spans: `Part::FirstColumn`, `Part::LastColumn`,
`Part::FirstRow` and `Part::LastRow`, each as one column or one row. So `take_part(used_range(sheet), LastColumn)`
is the column where the data ends.

`take_part` spans every row of its columns and every column of its rows, and a sheet spans all of
both; a defined name is the range it points at, and its part is that of the range.

`offset` moves cells, and the range a defined name points at, in both directions; columns only
sideways and rows only up and down, since they span all of the other lines. A sheet has nowhere to
move (`UnsupportedReference`), and a result that leaves the sheet, or columns moved down or rows
moved sideways, is `Error::OffsetOutOfRange`.

A composition is the use of these methods one after the other: `find` over the row that holds the
headers, `take_part` of the columns of the cell it found, `offset` of that column to the one some places
after it, and `span` from there to the end of the data. [Production flow](flow.md) is one.

`span` of references of different kinds is `UnsupportedReference`, of different sheets
`Error::SpanAcrossSheets`; in an expression each side has to give exactly one reference
(`Error::NotOneReference`).

## Shortcuts

`Operation::delete_rows`, `delete_columns`, `insert_rows`, `insert_columns`, `hide_rows`,
`hide_columns`, `show_rows`, `show_columns` and `to_values` take addresses, written as those of a
[chained edit](pipeline.md#addresses); `delete_sheet`, `hide_sheet`, `show_sheet` and `delete_name`
take a name. None is another operation: each builds a reference and gives it to the operation of its
verb (`Delete`, `Insert`, `Hide`, `Show`, `ToValues`). One address, or several that act all at once
(`Addresses`): `Operation::delete_rows("S1!3:5")?` is
`Operation::Delete { target: RowsRef { sheet: "S1", first: 2, count: 3 }.into() }`, and
`Operation::hide_rows(["S1!3:5", "S1!8"])?` hides two runs in one operation. An address counts rows
and columns from one, as the office writes them; `RowsRef`, `ColumnsRef` and `CellsRef` count from
zero.

## Expressions

An operation takes an expression that gives references (`Refs`), which it acts on in the order
they come:

| Expression | Gives |
| --- | --- |
| `Refs::One` | the reference |
| `Refs::Many` | the references of each expression, one after the other: an extension |
| `Refs::take_part(of, part)` | the part of every reference of `of` |
| `Refs::offset(of, rows, columns)` | every reference of `of` moved |
| `Refs::used(of)` | the used range of the sheet of every reference of `of` |
| `Refs::span(from, to)` | the reference from the start of the one `from` gives to the end of the one `to` gives |
| `Refs::find(within, search)` | the cells that match in the cells that `within` covers |

An expression that gives no reference changes nothing. A reference is not its own operation: with
no action after it, it is what the expression gives.

Everything an expression names is read when its operation runs, in the workbook as the operations
before it left it. A `find` reads the calculated cells, so a plan calculates before an operation
whose expression has one, and the planner does not move anything across it. The rest of an
expression, a literal reference and a part or an offset of one, needs nothing of the workbook, and
the planner reads what it names to fuse the operations.

## Observations

| Behaviour | Test |
| --- | --- |
| `take_part` gives the sheet, the columns or the rows that a rectangle spans, with its corners in either order. | `select_gives_the_part_of_a_reference` in `sheetrs-ops` |
| A reference spans all of the other lines, and a sheet spans all of both. | `a_reference_spans_all_of_the_other_lines` in `sheetrs-ops` |
| A defined name is the range it points at. | `a_defined_name_is_the_range_it_points_at` in `sheetrs-ops` |
| `find` gives references to cells. | `find_gives_references_to_cells` in `sheetrs-ops` |
| An expression gives its references in order. | `an_expression_gives_its_references_in_order` in `sheetrs-ops` |
| Only a search or a defined name needs the workbook to say what an expression gives. | `a_literal_reference_needs_nothing_of_the_workbook`, `a_search_needs_the_workbook`, `a_name_needs_the_workbook_without_being_a_search` in `sheetrs-ops` |
| `Delete` takes the lines of a search, and several references of a sheet delete as one operation. | `delete_takes_the_lines_of_a_search` and `several_references_of_a_sheet_delete_as_one` in `sheetrs-ops` |
| `Hide`, `Show` and `Insert` take the kinds of the table. | `hide_takes_rows_columns_and_sheets`, `show_takes_rows_columns_and_sheets` and `insert_takes_the_lines_it_covers` in `sheetrs-ops` |
| `Delete` takes a defined name and leaves the cells it pointed at. | `delete_takes_a_defined_name` in `sheetrs-ops` |
| `Copy` takes a sheet as every cell and a name as the cells of its range, `Paste` starts at the first cell of a sheet or of a name, and `Cut` of a name is `UnsupportedReference`. | `a_sheet_pasted_into_a_sheet_starts_at_its_first_cell`, `a_sheet_copied_is_every_cell_of_it`, `a_name_pasted_into_a_name_starts_at_the_first_cell_of_its_range`, `a_name_copied_is_every_cell_of_its_range`, `a_name_is_not_cut`, `a_refused_cut_of_a_name_changes_nothing` in `sheetrs-ops` |
| `take_part` takes the line at an end of what a reference spans. | `select_takes_the_first_column_of_a_block`, `select_takes_the_last_column_of_a_block`, `select_takes_the_first_row_of_a_block`, `select_takes_the_last_row_of_a_block`, `select_takes_the_last_column_of_columns`, `select_takes_the_last_row_of_columns_as_the_last_row_of_the_sheet`, `select_takes_the_last_column_of_a_sheet_as_the_last_column_of_the_sheet` in `sheetrs-ops` |
| The used range is the rectangle that holds a value or a formula; an empty sheet has none. | `the_used_range_is_where_the_sheet_holds_something` in `sheetrs-ops` |
| `span` reaches from the start of one reference to the end of the other, whichever comes first, and refuses other kinds and other sheets. | `a_span_of_columns_reaches_from_the_start_of_one_to_the_end_of_the_other`, `a_span_of_columns_is_the_same_whichever_comes_first`, `a_span_of_rows_reaches_from_the_start_of_one_to_the_end_of_the_other`, `a_span_of_cells_is_the_block_that_holds_both`, `a_span_of_references_of_other_kinds_is_unsupported`, `a_span_across_sheets_is_refused` and `a_span_from_an_offset_to_the_used_range_resolves_to_the_columns_between`, `a_span_from_an_offset_to_the_used_range_does_not_search`, `each_side_of_a_span_has_to_give_one_reference`, `a_literal_span_needs_nothing_of_the_workbook` in `sheetrs-ops` |
| `find` matches the text of the edit line of a cell, whatever its format: a number and a text that read the same are found alike. | `find_reads_a_number_and_a_text_alike_and_ignores_a_format_that_writes_decimals`, `find_reads_a_percentage_with_its_sign`, `find_does_not_read_the_decimals_that_a_format_shows`, `the_rows_of_the_matches_of_a_find_are_an_expression_that_finds`, `the_rows_of_the_matches_of_a_find_resolve_to_the_rows_that_match`, `find_in_a_missing_sheet_is_refused` in `sheetrs-ops` and `searching_values_looks_at_the_edit_line` in `sheetrs-ops` (oracle) |
| `offset` moves a reference with its size, the range of a name included, and refuses a sheet and what leaves the sheet. | `offset_moves_cells_down_and_right`, `offset_moves_cells_up_and_left`, `offset_moves_columns`, `offset_moves_rows`, `offset_moves_the_range_that_a_name_points_at_and_gives_cells`, `offset_refuses_a_sheet`, `offset_refuses_to_leave_the_sheet`, `an_offset_beyond_what_a_number_holds_is_out_of_range_not_an_overflow`, `offset_refuses_a_name_that_is_not_defined` and `an_offset_of_a_search_needs_the_workbook_and_is_a_search`, `an_offset_of_a_search_resolves_to_the_cells_moved` in `sheetrs-ops` |
| `Clear` and `ToValues` act on every reference, searches included. | `clear_empties_the_cell_of_the_first_reference`, `clear_empties_the_first_cell_that_the_search_finds`, `clear_empties_the_last_cell_that_the_search_finds`, `clear_leaves_a_cell_that_the_search_does_not_find`, `clear_changes_the_workbook` in `sheetrs-ops` |
| An expression that gives nothing changes nothing. | `an_expression_that_gives_nothing_changes_nothing` in `sheetrs-ops` |
| The kinds an operation does not take are `Error::UnsupportedReference` and the workbook does not change, whatever came before them. | `the_kind_of_a_reference_decides_what_an_operation_takes` in `sheetrs-ops` |
| A sheet that is not there changes nothing; a sheet is found without regard to case in the operations on sheets. | `an_unknown_sheet_changes_nothing` and `deleting_a_missing_sheet_is_reported_and_changes_nothing`, `a_sheet_is_deleted_by_its_name_whatever_its_case`, `the_last_sheet_is_not_deleted` in `sheetrs-ops` |
| `Paste` and `PasteSpecial` take exactly one reference, from whose first cell they start: any other number is `Error::NotOneReference`. `Copy` and `Cut` take several references, as [clipboard](clipboard.md) says. | `a_paste_over_no_reference_is_refused`, `a_paste_over_two_references_is_refused`, `a_refused_paste_changes_nothing`, `a_search_that_finds_one_cell_gives_the_one_reference_to_paste_into` in `sheetrs-ops` (`Paste` and `PasteSpecial`), and the tests of [clipboard](clipboard.md) |
| In a plan, the error of an operation comes as `Error::Operation` with its place. | `an_error_in_a_plan_names_the_operation` in `sheetrs-ops` |
| A part of a literal reference fuses with the lines it names, and a search is a boundary the planner does not cross. | `a_part_of_a_literal_fuses_with_the_lines_it_names` and `a_search_is_a_boundary_of_the_plan` in `sheetrs-ops` |
| The planned run leaves what the run in order leaves, on random plans whose references come from literals, parts, extensions and searches. | `a_short_plan_gives_what_the_operations_in_order_give` and `a_long_plan_gives_what_the_operations_in_order_give` in `sheetrs-ops` |

## Open defects

None known.
