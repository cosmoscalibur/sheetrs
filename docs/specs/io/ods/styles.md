# ODS number formats and cell styles

The number format of each cell of an ODS, which `sheetrs-ods` reads from the number styles and cell
styles of `styles.xml` and of the automatic styles of `content.xml` into the model
(`Workbook::number_formats`, `Workbook::number_format_of`) as the code that the office shows, and
writes back from the model. The oracle is the office loading the file that the office saves
(`write_formats.py`, `write_line_formats.py`) and the file that `sheetrs` writes
(`dump_formats.py`, `dump_cells.py`).

## Observations

| Behaviour | Test |
| --- | --- |
| A cell takes the number format of the cell style it names (`table:style-name`), which is the number style its `style:data-style-name` names or, when it names none, the one of the style that `style:parent-style-name` names, and so on up the chain. A cell that names a style without a number style is `General`. | `formats_survive_both_formats` in `sheetrs-compile` (oracle) |
| A row or a column gives the cells that have no style the one its `table:default-cell-style-name` names, the row first; the model keeps it in the attributes of the line (`LineAttrs::style`), and a cell that names `General` inside such a line says so with the style 0. | `line_formats_survive_both_formats` in `sheetrs-compile` (oracle) |
| `number:number` without `number:decimal-places` is `General`. The integer part is `0` for each of `number:min-integer-digits` less those that `loext:max-blank-integer-digits` marks, which are `?` placed before them; with `number:grouping` it has at least four places and a comma before every three (`#,##0`, `#,#??`, `00,000`); `number:display-factor` adds a comma per thousand; the decimals are `0` for `number:min-decimal-places` and `#` for the rest, or `?` when `number:decimal-replacement` is a space. | same |
| A text inside the digits (`number:embedded-text`) is placed in the integer part before as many places from the right as its positive `number:position` says, and in the decimals after as many places as its negative position says less one (`000"-"00"-"0000`, `#.#"."#`). | same |
| The style that holds the sections of a format is the last one: each `style:map` names the style of an earlier section, in order, with the condition `value()>=0` for the first of two sections, which the code leaves out (`#,##0_);(#,##0)`), and `value()>0`, `value()<0` and `value()=0` for the first three of four sections, of which the code writes the first two and leaves out the third (`[>0]0.0;[<0]-0.0;"";@`); every other condition is written as a mark (`[>100]0.0;0.00`). The color of a section is `fo:color` of its `style:text-properties` and the names are the eight of the office (`[RED]`). | same |
| A text is written bare when it is made of `-`, `+`, `/`, `:`, a space, `(`, `)` or `%`, and between quotes otherwise; in the currency and date styles `,` and `.` are bare too. A text with a blank (`loext:blank-width-char`) is `_` and the character, with the rest between quotes, and an empty text is `""`. | same |
| `number:currency-symbol` is the symbol of the locale of its style when it is empty, `[$symbol-LCID]` with the language of its `number:language` and `number:country` otherwise (`[$€-407]`, and `[$€-1]` for a language alone). | same |
| Day names are `NN` (short) and `NNN` (long); the month is `M`, `MM`, `MMM` or `MMMM` for `number:style` and `number:textual`; hours, minutes and seconds with `number:truncate-on-overflow="false"` are in brackets (`[H]:MM:SS`); `number:calendar` other than the Gregorian is `[~jewish]`; a transliteration is `[NatNum0]`. | same |
| The writer gives each number format of the model a `number:*-style` named `NF` and its number, and a cell style `ce` and its number that names it; a cell, row or column with a style names that cell style. A file with styles written this way loads in the office with the same kind and the same text in every cell as the file the model was read from, in ODS and in XLSX. | same |
| A number format of the office, written in a package and read again, shows the number as the office shows it in the format that was written, whichever way the code is spelled back (a quoted text, a condition that a section implies); the formats that the table of deliberate differences lists, and `##`, are the exceptions. | `the_formats_of_the_office_show_the_same_after_writing` in `sheetrs-ods` |
| The office applies the default style of a column only to the cells of the row that exist as elements: a row with no `table:table-cell` shows `General` in the cells of a styled column. A sheet with row or column styles is written with cells across every row (`table:number-columns-repeated` up to the last column, and the rows to the last row), as the office writes it. | `line_formats_survive_both_formats` in `sheetrs-compile` (oracle) |

## Deliberate differences

| Difference | Reason |
| --- | --- |
| The reader gives the cells of a row that has no cell elements the style of their column, where the office shows `General`. | The model holds the style of a line and not of each cell, so the cells of such a row cannot be told from those of a row that has cell elements. |
| The system long date and time (`number:format-source="language"`) are read as the elements they list, and the office reads them as the pattern of the locale (`NNNNMMMM D, YYYY`, not `NNN, MMMM DD, YYYY`). | The pattern of the locale is not in the data of `sheetrs-core`. |
| The colors of the palette (`[COLOR3]`) are read without the mark. | The names of the palette are not in the reader. |
| A transliteration (`[DBNum1]`) is read as `[NatNum0]` whatever its number. | The office shows `[NatNum0]` for the three numbers it was given in `en_US`; the others were not measured. |
| The first letter of a month (`MMMMM`), the short am/pm (`A/P`) and the year of an era (`E`, `EE`, `GE.M.D`) are written as text in ODS. | ODS has no element for them. |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| The fonts (but the color of the text), fills (but the color of the background), borders and alignment of a cell style are not in the model, and its protection and colors (which the model reads, see [data for the linter](lint-data.md)) are not written: a workbook changed after it was read and written as ODS has the number formats and the sizes of its rows and columns, and not those. | ODS writer (0.5.0) | the model of fonts, fills and borders | The unchanged workbook is written as it was read. |
| The format `##` is written as a number style without grouping and read back as `#`, so it shows 1235 where the office shows 1,235. | ODS writer (0.5.0) | the ODS writer | The reason that the office groups the digits of `##` was not measured. |
