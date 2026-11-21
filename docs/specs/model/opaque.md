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
| A package written after being read keeps its unread entries byte for byte, the workbook part around `sheets` and the sheet parts around `sheetData` (without the `<cols>`, which the model writes from the attributes of the columns), the attributes of the rows except `r` and `spans` and those of the columns (written again in the order `ht`, `customHeight`, `hidden`, the rest, not as they were), and the style of every cell, including a cell without a value. | `what_the_model_does_not_hold_is_written_back_over_xlsx` in `sheetrs-xlsx` |
| The formatting runs of a shared string stay with the cell that holds the string while its text is as it was; the value of the cell is the text without formatting. | `formatted_text_keeps_its_formatting_over_xlsx` in `sheetrs-xlsx` |
| `LibreOffice` drops the cell attributes `cm`, `vm` and `ph` when it saves a workbook that has them. | `metadata_attributes_of_a_cell_are_not_saved_over_xlsx` in `sheetrs-xlsx` |
| `LibreOffice` loads a package that was read and written back with the same cells as the original. | `a_package_written_back_loads_as_it_reads_over_xlsx` in `sheetrs-xlsx` |

`LibreOffice` writes none of the cell attributes `cm`, `vm` and `ph` of a cell it loaded, nor the row
attribute `spans` it can derive, so not writing them is what it does.

## Open defects

An object the model does not interpret travels as opaque content and survives only when the
workbook is written in the format it was read from; written in another format it is lost.
Interpreting such objects in a neutral form, one kind at a time, is roadmap work after M7 (a
version after 0.5.1): it changes no other part of the design, because opaque content sits beside
the cells and not in them. A kind of object moves out of the opaque content earlier when a
workbook of the private sets needs it for correct behaviour.

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| A workbook written in a format other than the one it was read from loses its opaque content. | Roadmap after M7 | See above. |
| The formatting of a text that was changed after it was read is dropped. | M3 | Which formatting a changed text keeps is what the operations that edit cells define. |
| The styles of rows and columns and of cells are kept as XLSX text and ids, so they are lost on conversion although Calc models them. | Roadmap after M7 | Their neutral form is the first kind to interpret; it needs the stage that defines the style model. |
| The calculation chain is copied as it was read and no longer matches a workbook whose cells changed. | M3 | The operations that change cells decide whether to drop or rebuild it. |
| Opaque references to cells (defined names, merged cells, conditional formats, data validations, hyperlinks, drawing anchors) are not adjusted when rows, columns or sheets are deleted. | M3 | The adjustment is the semantics of those operations. |
| A date system that differs from the package's is refused with `Error::Unsupported`. A sheet without a part in the package gets one when it is written (see [Sheets](../ops/sheets.md)). | M3 | XLSX has no flag for a date system other than the two it counts from. |
| A package whose workbook, sheet or shared strings part names its elements with a namespace prefix is not carried: it is written from the model, as a workbook that was not read from a package. | Roadmap after M7 | `LibreOffice` and Excel do not write such parts, and carrying them needs the writer to build every element with the prefix of the part. |
| Package entries that add up to more than 512 MiB are not carried. | Roadmap after M7 | The alternative is to keep the compressed entries, as ODS does for `content.xml`, and copy them when writing; it changes the reader of every part and the limit has not been reached by any workbook of the private sets. |
