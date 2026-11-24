# References

What an operation of `sheetrs-ops` acts on is a reference, and the kind of the reference decides
which operations take it. `find`, `select` and `offset` are not kinds of reference and are not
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
| `Copy` | every cell | its cells | its cells | its cells | the cells of its range |
| `Cut` | every cell | its cells | its cells | its cells | `UnsupportedReference` |
| `Paste`, `PasteSpecial` | its first cell, `A1` | its first cell | its first cell | its first cell | the first cell of its range |
| `FindReplace`, where it looks | its cells | its cells | its cells | its cells | the cells of its range |

An operation checks the kind of every reference that an expression gives before anything changes.
A kind it does not take is `Error::UnsupportedReference`, which names the operation and the kind.

## Methods that return references

None of them changes the workbook, and each takes the references it works on and gives references.

| Method | What it does with a reference | What it gives |
| --- | --- | --- |
| `find` | looks for a text inside the cells that the reference covers: the search is narrowed to the reference | references to cells (`CellsRef`, one per cell that matches), whatever it looked in. See [Find](find.md) |
| `select` | widens the reference to a part of what it spans: its sheet (`Part::Sheet`), its columns (`Part::Columns`) or its rows (`Part::Rows`) | the reference to that part |
| `find_number` | looks for a number inside the cells that the reference covers: only a cell whose value is a number with the same bits matches (a text that reads as the number does not, a formula matches by the number it caches) | references to cells, like `find` |
| `offset` | moves the reference a number of rows and columns, with the same size | the reference at the place it moved to |
| `used_range` | takes the sheet of the reference | the rectangle of cells that holds a value or a formula, from the first to the last of them in rows and columns; none for an empty sheet |
| `span` | takes two references of the same kind (both columns, both rows or both cells) in the same sheet | the reference from the start of the first to the end of the second, whichever comes first: the columns, the rows or the rectangle that holds both |

`select` takes also the line at an end of what the reference spans: `Part::FirstColumn`, `Part::LastColumn`,
`Part::FirstRow` and `Part::LastRow`, each as one column or one row. So `select(LastColumn, used_range(sheet))`
is the column where the data ends.

`select` spans every row of its columns and every column of its rows, and a sheet spans all of
both; a defined name is the range it points at, and its part is that of the range.

`offset` moves cells, and the range a defined name points at, in both directions; columns only
sideways and rows only up and down, since they span all of the other lines. A sheet has nowhere to
move (`UnsupportedReference`), and a result that leaves the sheet, or columns moved down or rows
moved sideways, is `Error::OffsetOutOfRange`.

A composition is the use of these methods one after the other: `find` over the row that holds the
headers, `select` of the columns of the cell it found, `offset` of that column to the one some places
after it, and `span` from there to the end of the data. [Production flow](flow.md) is one.

`span` of references of different kinds is `UnsupportedReference`, of different sheets
`Error::SpanAcrossSheets`; in an expression each side has to give exactly one reference
(`Error::NotOneReference`).

## Shortcuts

`Operation::delete_rows`, `delete_columns`, `add_rows`, `hide_columns`, `to_values` and the others
that name a sheet and numbers are not other operations: each builds the reference those numbers
name (`RowsRef`, `ColumnsRef` or `CellsRef`) and gives it to the operation of its verb (`Delete`,
`Insert`, `Hide`, `ToValues`). `Operation::delete_rows("S1", 2, 3)` is
`Operation::Delete { target: RowsRef { sheet: "S1", first: 2, count: 3 }.into() }`.

## Expressions

An operation takes an expression that gives references (`Refs`), which it acts on in the order
they come:

| Expression | Gives |
| --- | --- |
| `Refs::One` | the reference |
| `Refs::Many` | the references of each expression, one after the other: an extension |
| `Refs::select(part, of)` | the part of every reference of `of` |
| `Refs::offset(rows, columns, of)` | every reference of `of` moved |
| `Refs::used(of)` | the used range of the sheet of every reference of `of` |
| `Refs::span(from, to)` | the reference from the start of the one `from` gives to the end of the one `to` gives |
| `Refs::find_number(within, number)` | the cells that hold the number in the cells that `within` covers |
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
| `select` gives the sheet, the columns or the rows that a rectangle spans, with its corners in either order. | `select_gives_the_part_of_a_reference` in `sheetrs-ops` |
| A reference spans all of the other lines, and a sheet spans all of both. | `a_reference_spans_all_of_the_other_lines` in `sheetrs-ops` |
| A defined name is the range it points at. | `a_defined_name_is_the_range_it_points_at` in `sheetrs-ops` |
| `find` gives references to cells. | `find_gives_references_to_cells` in `sheetrs-ops` |
| An expression gives its references in order. | `an_expression_gives_its_references_in_order` in `sheetrs-ops` |
| Only a search or a defined name needs the workbook to say what an expression gives. | `only_a_search_or_a_name_needs_the_workbook` in `sheetrs-ops` |
| `Delete` takes the lines of a search, and several references of a sheet delete as one operation. | `delete_takes_the_lines_of_a_search` and `several_references_of_a_sheet_delete_as_one` in `sheetrs-ops` |
| `Hide`, `Show` and `Insert` take the kinds of the table. | `hide_and_show_take_rows_columns_and_sheets` and `insert_takes_the_lines_it_covers` in `sheetrs-ops` |
| `Delete` takes a defined name and leaves the cells it pointed at. | `delete_takes_a_defined_name` in `sheetrs-ops` |
| `Copy` takes a sheet as every cell and a name as the cells of its range, `Paste` starts at the first cell of a sheet or of a name, and `Cut` of a name is `UnsupportedReference`. | `the_clipboard_takes_a_sheet_and_a_name` in `sheetrs-ops` |
| `select` takes the line at an end of what a reference spans. | `select_takes_the_line_at_an_end` in `sheetrs-ops` |
| The used range is the rectangle that holds a value or a formula; an empty sheet has none. | `the_used_range_is_where_the_sheet_holds_something` in `sheetrs-ops` |
| `span` reaches from the start of one reference to the end of the other, whichever comes first, and refuses other kinds and other sheets. | `a_span_reaches_from_the_start_of_one_to_the_end_of_the_other` and `a_span_composes_with_offset_and_the_used_range` in `sheetrs-ops` |
| `find_number` matches numbers and not texts that read as them. | `find_number_matches_numbers_and_not_texts` in `sheetrs-ops` |
| `offset` moves a reference with its size, the range of a name included, and refuses a sheet and what leaves the sheet. | `offset_moves_a_reference_without_changing_its_size`, `offset_refuses_what_cannot_move` and `offset_follows_a_search_in_an_expression` in `sheetrs-ops` |
| `Clear` and `ToValues` act on every reference, searches included. | `clear_and_to_values_act_on_every_reference` in `sheetrs-ops` |
| An expression that gives nothing changes nothing. | `an_expression_that_gives_nothing_changes_nothing` in `sheetrs-ops` |
| The kinds an operation does not take are `Error::UnsupportedReference` and the workbook does not change, whatever came before them. | `the_kind_of_a_reference_decides_what_an_operation_takes` in `sheetrs-ops` |
| A sheet that is not there changes nothing; a sheet is found without regard to case in the operations on sheets. | `an_unknown_sheet_changes_nothing` and `a_sheet_is_found_without_regard_to_case` in `sheetrs-ops` |
| The clipboard operations take exactly one reference: any other number is `Error::NotOneReference`. | `clipboard_operations_take_one_reference` in `sheetrs-ops` |
| In a plan, the error of an operation comes as `Error::Operation` with its place. | `an_error_in_a_plan_names_the_operation` in `sheetrs-ops` |
| A part of a literal reference fuses with the lines it names, and a search is a boundary the planner does not cross. | `a_part_of_a_literal_fuses_with_the_lines_it_names` and `a_search_is_a_boundary_of_the_plan` in `sheetrs-ops` |
| The planned run leaves what the run in order leaves, on random plans whose references come from literals, parts, extensions and searches. | `short_plans_match_order`, `long_plans_match_order` and `the_planned_run_leaves_what_the_run_in_order_leaves` in `sheetrs-ops` |

## Open defects

| Stage | Depends on | Why it is open |
| --- | --- | --- |
| M3 operations | the clipboard | `Copy`, `Cut`, `Paste` and `PasteSpecial` take exactly one reference, and LibreOffice 26.8 takes several: areas that share their rows, or share their columns, are copied as one block with the areas side by side (those that share rows) or one under the other (those that share columns); areas that share neither are refused and the clipboard stays as it was. Probe: `.uno:Copy` over a `SheetCellRanges` selection of `A1:A3` and `C1:C3` pastes two columns, of `A1:C1` and `A3:C3` two rows, and of `A1:B2` and `D5:E7` pastes nothing. |
