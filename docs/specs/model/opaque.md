# Opaque content

What a workbook carries from its package without interpreting it, so that the writer of the same
format puts it back. A workbook read from an XLSX package holds the package entries the model does
not interpret (styles, drawings, themes, macro projects, external links, document properties), the
text of the workbook part around its list of sheets, and for each sheet the text of its part around
the cells and the style of each cell, including the cells that hold only a style. The hidden state
and the sizes of rows and columns are not opaque: they are [row and column attributes](lines.md),
with the XLSX attributes that the model does not interpret kept in them as text.

An ODS package carries every entry but `content.xml`, and `content.xml` itself as it was read: a
writer puts it back while the workbook still has the fingerprint it had when it was read.

## Observations

| Behaviour | Test |
| --- | --- |
| A package written after being read keeps its unread entries byte for byte, the workbook part around `sheets` and the sheet parts around `sheetData` (without the `<cols>`, which the model writes from the attributes of the columns), the attributes of the rows except `r` and `spans` and those of the columns (written again in the order `ht`, `customHeight`, `hidden`, the rest, not as they were), and the style of every cell, including a cell without a value. | `unmodelled_parts_are_written_back_as_they_were`, `the_workbook_part_keeps_its_names`, `the_workbook_part_keeps_its_sheet_ids`, `the_workbook_part_keeps_its_calculation_properties`, `the_head_of_the_sheet_part_gives_the_width_in_digits_of_the_default_font`, `the_sheet_part_keeps_what_follows_the_cells`, `the_sheet_part_keeps_the_attributes_of_a_row`, `the_sheet_part_keeps_a_hidden_row`, `the_sheet_part_keeps_the_styles_of_the_cells_with_a_value`, `the_sheet_part_keeps_the_style_of_an_empty_cell` in `sheetrs-xlsx` |
| The formatting runs of a shared string stay with the cell that holds the string while its text is as it was; the value of the cell is the text without formatting. | `a_formatted_text_is_read_as_its_plain_text`, `a_plain_text_is_read_as_its_text`, `a_formatted_text_is_written_with_its_formatting`, `a_plain_text_is_written_with_its_spaces_preserved` in `sheetrs-xlsx` |
| `LibreOffice` drops the cell attributes `cm`, `vm` and `ph` when it saves a workbook that has them. | `cell_metadata_is_not_saved` in `sheetrs-xlsx` |
| `LibreOffice` loads a package that was read and written back with the same cells as the original. | `the_oracle_loads_a_package_written_back` in `sheetrs-xlsx` |
| A part of the package whose elements have a namespace prefix (`<x:worksheet xmlns:x=...>`, or a prefix declared below the root) is read rewritten without prefixes, each element of the namespace of spreadsheets unprefixed and every other element in the namespace it had (`namespaced_parts` tests), so that the readers and the writer know its elements by name and the package is carried and written back like any other. Entries that the model does not interpret that add up to more than 512 MiB are not carried: the workbook says why (`Workbook::uncarried`) and the writer of XLSX refuses to write it with `Error::Unsupported`, instead of writing a package without what it did not keep; the cells can be written to the other formats. A workbook part whose root is in no namespace of spreadsheets has nothing to carry (the oracle loads an empty `Sheet1`), and the writer builds a new package for it. | `parts_read_as_the_oracle` and `written_parts_read_as_the_source` in `sheetrs-xlsx` (oracle), `a_prefixed_package_leaves_no_part_uncarried`, `a_prefixed_number_is_read`, `a_prefixed_number_is_written_and_read_again`, `a_prefixed_inline_text_is_written_and_read_again`, `a_prefixed_name_is_written_and_read_again` in `sheetrs-xlsx`, `prefixed_elements_lose_their_prefix` and `foreign_children_keep_their_namespace` in `namespaces.rs` |

`LibreOffice` writes none of the cell attributes `cm`, `vm` and `ph` of a cell it loaded, nor the row
attribute `spans` it can derive, so not writing them is what it does.

## Open defects

An object the model does not interpret travels as opaque content and survives only when the
workbook is written in the format it was read from; written in another format it is lost.
Interpreting such objects in a neutral form, one kind at a time, is work of the model and the writers: it changes no other part of the design, because opaque content sits beside the cells and not in them. A kind of object moves out of the opaque content earlier when a
workbook of the private sets needs it for correct behaviour.

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| A workbook written in a format other than the one it was read from loses its opaque content: the fonts (but their color), fills (but the background color), borders and alignment of styles, the passwords, allowed actions and protected ranges of protected sheets, the conditional formats of an ODS written as XLSX (those of an XLSX are written as ODS, see [ODS](../io/ods/workbook.md)), the fonts, borders and bar settings of the styles and data bars of conditional formats, the conditional formats that only `x14:conditionalFormattings` of an XLSX holds (such as the icon set `3Stars`), the drawings, the themes and the document properties. The number formats and the styles of cells, rows and columns are in the model and are written (see [ODS](../io/ods/styles.md) and [XLSX](../io/xlsx/styles.md) number formats). | XLSX and ODS writers (0.5.0) | the model of each kind of content | See above. |
| The formatting of a text that was changed after it was read is dropped. | operations | the opaque content of the model | Which formatting a changed text keeps is what the operations that edit cells define. |
| Rows and columns deleted or inserted move the merged areas, conditional formats and validations, in the model and in the text of an XLSX package, with the hyperlinks, filters and DrawingML anchors of that text; the automatic filter of the model and the anchors of the legacy drawings of controls stay. | operations | the references of those objects in the model | The adjustment is the semantics of those operations. |

## Deliberate differences

| Difference | Reason |
| --- | --- |
| A date system that differs from the package's is refused with `Error::Unsupported`. A sheet without a part in the package gets one when it is written (see [Sheets](../ops/sheets.md)). | XLSX has no flag for a date system other than the two it counts from. |
