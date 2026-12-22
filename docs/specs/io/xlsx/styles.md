# XLSX number formats

The number format of each cell, which `sheetrs-xlsx` reads from the styles part into the model
(`Workbook::number_format_of`) as the office shows its code, and `sheetrs-io` converts
(`office_number_format`, `built_in_number_format`, `number_format_kind`).

## Observations

| Behaviour | Test |
| --- | --- |
| The style of a cell is the `s` of the cell, an index of `cellXfs`; its `numFmtId` is a built-in format (0 to 49, which the office has as its own codes: 14 is `M/D/YYYY`, 5 is `$#,##0_);($#,##0)`, 49 is `@`, and the ones that Excel leaves to the locale, 23 to 26, are `General`) or one that `numFmts` defines. A style with no `numFmtId` or one that is neither is `General`. | `number_formats_are_shown_as_the_office_shows_them` in `sheetrs-io`, `styles_give_the_number_formats_the_office_shows` in `sheetrs-xlsx` |
| The office shows a code of XLSX with the letters of dates and times and the names of colors in capitals (`yyyy-mm-dd` is `YYYY-MM-DD`, `[Red]` is `[RED]`, `[h]` is `[H]`, `AM/PM` stays, a `y` alone is not a letter of a date), `General` as it is, a backslash before a space as the space (`0\ "x"` is `0 "x"`), and the locale bracket `[$-409]` (any but `[$-F800]` and `[$-F400]`, the long date and the long time) dropped. 114 custom codes and the 50 built-in ones, with 15 more that no observation had. | same, and `formats_read_as_the_oracle`, `format_kinds_read_as_the_oracle` in `sheetrs-xlsx` (oracle) |
| The kind of a format (`NumberFormat` of the office, without the bit that says it is not a standard one) follows its sections: a date, a time, both, a currency (`$` or `[$symbol-...]` outside quotes; `€0` and `"$"0` are numbers), a number, scientific, a fraction, a percentage, text (`@`); sections that disagree (`[<=1]0%;0.0`, `0;-0;"zero"`) have no kind. | same |
| The office reads the commas of a code as separators of thousands and writes the code its own way, which the sweep of every code of up to five of `#`, `0`, `?`, `,` and `.` (3 905 codes) fixes: a comma between placeholders of the integer part makes the code group its placeholders by threes from the right (`#,#` is `##`, `##,#0` is `#,##0`, `##,0#` is `#,#0#`), commas before the first placeholder and after the last stay, a comma between placeholders of the part after a point is dropped, a comma twice between placeholders or right before a point that has placeholders after it makes the code `General`. | `digit_codes_are_shown_and_typed_as_the_office_does` in `sheetrs-io` |

| The style of a row is its `s` when `customFormat` is set, and the style of a column is its `style`; the cells of the line that have no style of their own take it (the office applies the row before the column). A cell with `s="0"` in a line that has a style is recorded with the style 0, so that it stays `General`. A row with an `s` and no `customFormat` keeps the `s` as an attribute that the model does not interpret. | `line_formats_survive_both_formats` in `sheetrs-compile` (oracle), `columns_are_read_with_their_attributes_and_an_element_that_is_not_a_span_is_dropped`, `columns_keep_other_attributes` in `sheetrs-xlsx` |
| A workbook that has no XLSX package is written with a styles part made from the number formats of the model: each format is a style of `cellXfs` in the order of the model, with the built-in `numFmtId` when its code is the one of a built-in format and a `numFmt` from 164 otherwise, and every cell, row and column with a style names its number. The office loads the package with the kind and the text that it showed for the workbook read from ODS or XLSX, for every cell. | `formats_survive_both_formats`, `line_formats_survive_both_formats` in `sheetrs-compile` (oracle), `formats_that_repeat_are_numbered_once`, `a_custom_format_is_numbered_from_164`, `each_style_has_an_xf`, `a_builtin_format_keeps_its_own_id` in `sheetrs-xlsx` |
| A code that the office writes with a backslash before a hyphen (`d\-mmm\-yy`) is shown without it, and before a point in a date (`d\.m\.yyyy`) too. | `formats_survive_both_formats` in `sheetrs-compile` (oracle) |
| Without that package, the protection of a style and the colors of its text and background are written from the model, and a protected sheet without the XML around its cells has `<sheetProtection>`, without password. The protection and colors of the default style of the model, those of the `Default` of an ODS, are not written. | `the_protection_and_colors_of_cells_and_the_protection_of_a_sheet_come_back` in `sheetrs-xlsx` |

## Deliberate differences

| Difference | Reason |
| --- | --- |
| The model keeps the code of a format in the form that the office shows with the system locale `en_US`. | With another locale the office shows the same format in the language (`observed with SHEETRS_ORACLE_LOCALE` for `es_CO`, `de_DE`, `fr_FR` and `ja_JP`, 164 formats): the separators swap (`#.##0,00`, `#\u{a0}##0,00`), the letters of the dates are the language's (`DD/MM/AAAA` for `es_CO`, `TT.MM.JJJJ` for `de_DE`, `JJ/MM/AAAA` for `fr_FR`), the word `General` is `Estandar` or `Standard`, and the built-in formats 5 to 8 and 14 to 16, 22 and 23 to 26 are the currency and the short date of the locale. The kind is the same except for the built-in currencies (a `$` that is not the currency of the locale makes them numbers), so the code of a locale is a rendering of the model, not data. |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| The fonts (but the color of the text), fills (but the color of the background), borders and alignment of a style are not in the model: they travel as opaque text of the XLSX package, so a workbook converted to ODS, or written as XLSX without the package it was read from, has the default font, size and border. | XLSX writer (0.5.0) | the model of fonts, fills and borders | The writers of the number formats and of the style ids of cells, rows and columns are done; the rest of a style was not modelled. |
