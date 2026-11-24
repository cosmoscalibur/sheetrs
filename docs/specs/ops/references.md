# References

What an operation of `sheetrs-ops` acts on is a reference, and the kind of the reference decides
which operations take it. `select` and `find` are not kinds of reference and are not operations:
they are methods that return references.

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
| `Copy`, `Cut` | `UnsupportedReference` | its cells | its cells | its cells | `UnsupportedReference` |
| `Paste`, `PasteSpecial` | `UnsupportedReference` | its first cell | its first cell | its first cell | `UnsupportedReference` |
| `find` and `FindReplace`, where they look | its cells | its cells | its cells | its cells | the cells of its range |

An operation checks the kind of every reference that an expression gives before anything changes.
A kind it does not take is `Error::UnsupportedReference`, which names the operation and the kind.

## Methods that return references

`find` always returns references to cells (`CellsRef`, one per cell that matches), whatever it
looked in. See [Find](find.md).

`select` takes a reference and returns a part of it: its sheet (`Part::Sheet`), the columns it spans
(`Part::Columns`) or the rows it spans (`Part::Rows`). A reference spans every row of its columns
and every column of its rows, and a sheet spans all of both; a defined name is the range it
points at, and its part is that of the range.

## Expressions

An operation takes an expression that gives references (`Refs`), which it acts on in the order
they come:

| Expression | Gives |
| --- | --- |
| `Refs::One` | the reference |
| `Refs::Many` | the references of each expression, one after the other: an extension |
| `Refs::select(part, of)` | the part of every reference of `of` |
| `Refs::find(within, search)` | the cells that match in the cells that `within` covers |

An expression that gives no reference changes nothing. A reference is not its own operation: with
no action after it, it is what the expression gives.

Everything an expression names is read when its operation runs, in the workbook as the operations
before it left it. A `find` reads the calculated cells, so a plan calculates before an operation
whose expression has one, and the planner does not move anything across it. The rest of an
expression, a literal reference and a part of one, needs nothing of the workbook, and the planner
reads what it names to fuse the operations.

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
| The clipboard operations refuse a whole sheet. | `the_clipboard_takes_no_whole_sheet` in `sheetrs-ops` |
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
| M3 operations | the clipboard | `Copy`, `Cut`, `Paste` and `PasteSpecial` take exactly one reference: a clipboard that holds several areas is not modelled. |
