# Row and column attributes

What a row or a column has apart from its cells, in the model of every format: whether it is
hidden, the height or width it was given, and, for an XLSX package, the attributes the model does
not interpret. `sheetrs_core::LineAttrs` holds them by run of consecutive rows or columns; the
readers fill it, the operations of `sheetrs-ops` change it, and both writers write it.

A size is kept in the unit of the format it was read from (`Size::Points` for a row height and for
every size read from ODS, `Size::Characters` for an XLSX column width) and converted only when a
writer needs the other unit, so a package written in the format it was read from keeps its numbers. A
width that goes through the other format and comes back does not: the ODS writer gives it in
centimeters with four decimals, so 8.43 characters come back as 8.4302 (`a_width_that_goes_through_ods_and_back_drifts_in_the_fourth_decimal` in `sheetrs-ops`).

## Observations

| Behaviour | Test |
| --- | --- |
| The `<row>` attributes `hidden`, `ht` and `customHeight` are read as such and the others, except `r` and `spans`, are kept as text in `extra`; the elements `<col>` are read as runs of columns with `width`, `customWidth`, `hidden` and the rest in `extra`, and the `<cols>` is no longer part of the text around the cells. | `the_columns_of_a_part_are_read_and_written_with_their_other_attributes` in `sheetrs-xlsx` and `what_the_model_does_not_hold_is_written_back_over_xlsx` in `sheetrs-xlsx` |
| The XLSX writer writes the `<cols>` before the cells and the attributes of the rows for any workbook, and the text in `extra` only for a workbook read from an XLSX package. A column with attributes but no width of its own is written with the `defaultColWidth` of its part, or 8.43 when it has none. | `the_attributes_of_rows_and_columns_are_written_whatever_the_package` and `the_columns_of_a_part_are_read_and_written_with_their_other_attributes` in `sheetrs-xlsx` |
| The ODS reader takes a row or column as hidden when its `table:visibility` is `collapse` or `filter`, reads the `table:table-column` elements inside `table-columns`, `table-header-columns` and `table-column-group`, honours `number-columns-repeated` and `number-rows-repeated`, and keeps a size only when its style says it is not fitted to the contents (`use-optimal-row-height` or `use-optimal-column-width` is not `true`). | `rows_and_columns_keep_their_visibility_and_the_sizes_that_were_set` in `sheetrs-ods` |
| The ODS writer writes a `table:table-column` for every run of columns that has attributes, with `table:visibility="collapse"` for a hidden one and a `co` style for its width, and a `table:table-row` for every run of rows that has attributes, even without cells, with the `ro` style for its height. | `hidden_columns_are_written_and_read_again_by_both_formats` and `hiding_rows_and_columns_changes_what_the_writer_of_ods_writes` in `sheetrs-ops` |
| A workbook changed only in the hidden state or the size of a row or column is written from the model, because [`Workbook::fingerprint`](../../../crates/sheetrs-core/src/workbook.rs) covers them. | `hiding_rows_and_columns_changes_what_the_writer_of_ods_writes` in `sheetrs-ops` |
| A workbook built in memory, read from ODS or read from XLSX is written to ODS and XLSX with the hidden rows and columns that the oracle has after the same operations (hide, show, add and delete rows and columns), and reopened by `LibreOffice` with the heights that rows had to the hundredth of a millimeter and, written from a package built by the writer, the widths that columns had too. | `hidden_rows_and_columns_and_their_sizes_written_after_the_operations_are_as_the_oracle_has_them` in `sheetrs-ops` (oracle) |
| The files that `LibreOffice` saves as ODS and as XLSX are read with the hidden rows and columns it has, the heights of its rows and, in ODS, the widths of its columns. | `the_files_the_oracle_saves_are_read_with_the_hidden_lines_and_the_sizes_it_has` in `sheetrs-ops` (oracle) |
| Hiding or showing rows past the last row is `Error::SpanBeyondSheet`, as for columns, and a run is one run of the model however many rows it has. | `rows_out_of_the_sheet_are_refused_and_change_nothing_and_a_long_run_is_one_run` in `sheetrs-ops` |
| A negative zero is read and written as zero, and sizes that are equal hash alike. | `a_negative_zero_width_is_the_same_as_zero` in `sheetrs-xlsx` and `sizes_that_are_equal_hash_alike` in `sheetrs-core` |
| A column width of 1 digit is 5.5 points in a package whose default font is Calibri 11, which is the font of the package that the XLSX writer builds; the conversion between points and characters uses that number. | the same oracle test as the one above on the writers, with widths that go through the conversion |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The width of an XLSX column is converted with 5.5 points per digit, which is what `LibreOffice` 26.8 gives for Calibri 11. A package whose default font is another one gives another number: in the files `LibreOffice` saves (its own default font) 3000 hundredths of a millimeter are read as 3300, so such a column is written to ODS 10% wider. The oracle test of the saved files compares no XLSX widths for this reason. | M3 | The factor depends on the default font of `styles.xml`, which the model carries without reading; reading that font into the model is a change of the style model. |
| The styles of rows and columns (`s` and `customFormat` of a row, `style` of a column) are part of `extra`, so they are kept in an XLSX package written in XLSX and lost in any other format. | Roadmap after M7 | They are the first kind of opaque content to interpret (see [opaque content](opaque.md)). |
| The styles of rows and columns of ODS (`table:default-cell-style-name` and the named styles of `styles.xml`) are not read, and only the automatic styles of `content.xml` give sizes. | Roadmap after M7 | Same as above. |
| `table:visibility="filter"` is read as hidden and every hidden row or column is written as `collapse`; the oracle is not compared on the rows that an automatic filter hides. | M3 | The bench has no case with an automatic filter. |
| A row whose height is not set (an XLSX `ht` without `customHeight`) is written to ODS with its height and `use-optimal-row-height` true, and an ODS row with a fitted height is read without one; no case compares them with the oracle. | M3 | The bench sets heights only through the interface, which marks them as set. |
| An element `<col>` without `min` and `max` that are numbers of columns of the sheet is dropped when the part is read; where the elements overlap the first one that has attributes other than `customWidth` keeps the columns (`where_columns_overlap_the_first_element_that_has_attributes_keeps_them` in `sheetrs-xlsx`). The oracle was not compared on them. | M3 | The bench has no case that loads malformed or overlapping columns. |
| Only the first `<cols>` of the part is read, and a part that is not UTF-8 is read with replacement characters. | M3 | The schema allows one `<cols>`; no case loads more. |
| The XLSX writer writes a `<row>` for every row of a run of rows that has attributes, so a run of a million hidden rows (an ODS `number-rows-repeated` of 1048576) is a million elements. Rows whose attributes are the default are not recorded and write nothing. | Not closed | XLSX has no repeated rows: every row that is hidden or has a height must be a `<row>` of its own. |
| The oracle observes the hidden state and the size of the rows and columns of the used area only. | M3 | The bench reports by used area (`SheetState`); a case that needs more adds what it needs. |
