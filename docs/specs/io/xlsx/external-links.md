# XLSX external links

## Observations

| Behaviour | Test |
| --- | --- |
| A workbook refers to the documents that the `externalLink` parts listed by its `externalReferences` point at: the target of the relationship of type `externalLinkPath` that the `externalBook` names. An empty target, a relationship of another type, a missing relationship, an `oleLink` and a `ddeLink` name no document, and neither does a part that `externalReferences` does not list. | `external_links_are_read_as_the_oracle_reads_them` in `sheetrs-xlsx` |
| A document that two links name counts once. | `external_links_are_read_as_the_oracle_reads_them` in `sheetrs-xlsx` |
| A link that cannot be read does not stop the workbook from loading: a relationships part that is not well-formed names no document, and a link part that goes wrong after its `externalBook` element still names its document. | `external_links_are_read_as_the_oracle_reads_them` in `sheetrs-xlsx` |
| `LibreOffice` names the document by an address (`ExternalDocLinks`, `external_name_observations.tsv`), and the reader gives the target as that address: a path of Windows is a `file` address (`C:\x\a.xlsx` and `C:/x/a.xlsx` are `file:///C:/x/a.xlsx`, `\\server\share\a.xlsx` is `file://server/share/a.xlsx`), an absolute path is a `file` address, the scheme is in lower case, a space, `[`, `]`, a character that is not ASCII and the `?` of a `file` address are escaped (`%20`, `%5B`, `%5D`, `%C3%A4`, `%3F`), an escape that is there stays, `#` and `&` stay, and the segments `.` and `..` are removed. | `the_names_of_external_documents_are_the_observed_ones` in `sheetrs-xlsx` and `external_links_are_read_as_the_oracle_reads_them` in `sheetrs-xlsx` (oracle) |
| A formula of a cell or of a name that refers to a document by its number (`[1]Sheet1!A1`, `'[3]My Sheet'!A1`) makes the office list that number as the name of a document when no link of the package names it: the number is not listed in the package, or its link names no document (an empty target, a part that goes wrong in the tag of `externalBook`). A number between the quotes of a text is no reference, `[0]` is the number `0`, and the documents that the package names are listed whether or not a formula uses them. | `external_documents_named_by_number` in `sheetrs-xlsx` (oracle) and `names_are_found_by_their_number` in `sheetrs-xlsx` |
| An `externalBook` whose tag is not well formed (`<externalBook r:id="rId1"</externalLink>`) names no document. | `external_links_are_read_as_the_oracle_reads_them` in `sheetrs-xlsx` (oracle) |
| The number of a reference (`[n]`) is the place, from 1, of its link in `externalReferences`: the office shows the formula with the address of the document that link names, the same for two links to one document (`[3]` and `[2]` of links to `b.xlsx`, `a.xlsx` and `a.xlsx` read `b.xlsx` and `a.xlsx`), and keeps the text of a reference whose number no link names (`[5]sheet1!a1`, in lower case). | `formulas_name_their_documents_as_the_office` (oracle) and `formulas_name_documents_by_their_link` in `sheetrs-xlsx` |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| A target that is a path relative to the workbook (`other.xlsx`, `sub/other.xlsx`) stays relative, with its separators and escapes as the office has them, where the office names it by its address in the folder of the workbook. | XLSX reader (0.5.0) | the caller giving the folder of the workbook | A reader of a stream does not know the folder. `sheetrs_io::external_document_in(name, folder)` gives the name of the office for the folder of the workbook (`file:///folder`); the oracle test compares the end of the address. |
