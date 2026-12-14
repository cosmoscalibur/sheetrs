# CSV writing

How `LibreOffice` 26.8 exports a sheet with the text filter (`Text - txt - csv (StarCalc)`) and the options of its dialog,
which the string of filter options carries as tokens separated by commas. `WriteOptions` has a field for each token
that changes the export; `WriteOptions::default` is what the dialog starts with: a comma, `"` as text delimiter, UTF-8,
cells as shown.

| Token | Option of the dialog | `WriteOptions` |
| --- | --- | --- |
| 1 | Field delimiter (the code of the character) | `separator` |
| 2 | String delimiter; empty for none | `delimiter` (`None` quotes no field) |
| 3 | Character set: 76 UTF-8 (0, the system, is UTF-8 in the oracle), 1 Windows 1252, 11 ASCII, 12 ISO 8859-1, 65535 UTF-16 | `charset` |
| 7 | Quote all text cells | `text_quotes` (`TextQuotes::Always`) |
| 9 | Save cell contents as shown | `contents` (`Contents::AsShown`; `AsEdited` without it) |
| 10 | Save cell formulas | `formula_cells_are_read_as_the_oracle_reads_them` (`FormulaCells::Formulas`) |
| 12 | Sheets: `N` the sheet `N` from 1, `-1` every sheet | the sheet that `write` is given; the files of several are the caller's (see [the run](../../compile/run.md)) |
| 14 | Include a byte order mark | `byte_order_mark` |

The tokens of the import (8, 11, 13, 15) and the language (6, `9226` or empty) change nothing in an export, and a name of
a character set instead of its code (`UTF-8`, `MS_1252`) is the system's, UTF-8: the oracle writes the same bytes as with
the options the dialog starts with (`the_export_options_write_what_the_oracle_writes_with_them` in `sheetrs-csv`). No token is about the end of a line, which is
`\n` in every case.

## Decision: the options of the export

The maintainer decided on 2026-12-06 that the writer mirrors the options of the export of LibreOffice, as the rest of
the interface mirrors the office: `WriteOptions` has the field of each token in the table above and no option of its
own. What the office writes and the writer does not is an open defect below.

## Observations

| Behaviour | Test |
| --- | --- |
| A line per row, from the first row to the last one that has a cell, ended by `\n`; every line has a field for each column up to the last one that has a cell. | `the_text_export_is_the_one_the_oracle_writes` in `sheetrs-csv` |
| Text is quoted only when it holds the separator, the delimiter or a line break, and a delimiter inside it is doubled. | same |
| Numbers of the format General show with 15 significant digits, from `1E-4` to `1E+15` in full, in full from `1E-9` when the decimals do not pass 16, and as `1.5E+016` or `1E-10` otherwise. The first digit of a number below `1E+16` that has 16 integer digits is not rounded. | same |
| The 15 digits come from the shortest decimal that reads back as the number, rounded half up at the sixteenth digit: `3395.843825702095` shows as `3395.8438257021`. | same |
| With the option to quote every text cell, text, the text result of a formula, errors and, with the formulas saved, the text of a formula are quoted; numbers, booleans and the text a number format writes are quoted only when they need it (`3.00 kg` is not, `"1,234.50"` is); with the option of a byte order mark, text of UTF-8 starts with U+FEFF. | `the_text_export_is_the_one_the_oracle_writes`, `the_export_options_write_what_the_oracle_writes_with_them` in `sheetrs-csv` |
| Booleans are `TRUE` and `FALSE` and errors their text, `Err:502` among them. | `the_text_export_is_the_one_the_oracle_writes` in `sheetrs-csv` |
| As shown, a number is the text its number format writes (`1,234.50`, `-$1,234.50`, `12.50%`, `1 1/2`, `(3)`, `3.00 kg`, `1.3E+00`, `03/15/2023 12:00`, `612:00`, `03/15/23`), and a text goes through the text section of the format (`"<"@">"` writes `<text>`). | `the_export_options_write_what_the_oracle_writes_with_them` in `sheetrs-csv` |
| Not as shown, a number is the text of its edit line: the General digits for a number whatever its format (`1234.5`, `-3`, `3`), the hundredths and `%` for a percentage (`12.5%`), and for a date or a time the form the edit line gives it (`2023-03-15` for `YYYY-MM-DD`, `03/15/2023` for `MM/DD/YY`, `03/15/2023 12:00:00`, `12:00:00 PM`, `612:00:00`); a text is itself. | same |
| With the formulas saved, a cell with a formula is `=` and the formula in the syntax the office shows (`=SUM(A1,A7)`, `=TRUE()`, `=$First.A7` for a formula of another sheet), quoted when it needs it (`"=""x,y"""`), whether the cells are as shown or not; the other cells are written as without the option. A formula that the engine cannot read is written as its result. | same |
| Without a string delimiter no field is quoted: a field that holds the separator is written as it is. | same |
| A character that the set has no byte for is `?`, one for each character (a character outside the plane of 16 bits too). In ISO 8859-1, Windows 1252 and ASCII the characters U+F100 to U+F1FF are the byte of their last two hexadecimal digits (U+F181 is 0x81, U+F100 is 0x00), and U+F0FF and U+F200 are `?`. | same |
| UTF-16 is little endian and starts with its byte order mark, with the option of a byte order mark or without it; the option adds nothing to ISO 8859-1. | same |
| The sheet `N` is written to a file named after the path given, `-` and the name of the sheet (`out-Sec ond.csv` for `out.csv`), and every sheet is written that way, a file each. The sheet chosen holds what `write` writes for it. | same (the files of tokens `2` and `-1`) |

The writer exports the sheet at the index it is given: the choice of the sheet is the caller's. The locale of the
export is that of the workbook (see [localization](../../model/l10n.md)), where the office follows its system locale: a
number of the format General is written with the decimal comma of `es-CO` (`1,5`, `0,0000001`,
`1,23456789012346E+017`) as the office started in `es-CO` writes it (`exported_numbers_follow_the_locale` in
`sheetrs-csv`). The other formats and the edit line in a locale other than `en_US` are not compared.

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| In a locale whose language is not English, the oracle writes booleans in the language (`VERDADERO` in `es_CO`) and the formulas with its separators (`=SUM(A1;A2)`, `=1,5&""`); the writer writes `TRUE`, `FALSE` and the syntax of `en_US`. | CSV writer (0.5.0) | the words of the booleans and the syntax of formulas of each locale in the model | Measured with the office started in `es_CO` (`SHEETRS_ORACLE_LOCALE`); the model has no boolean words or formula syntax of other locales. |
| The command line (`--output-book FILE.csv`) writes with the options the dialog starts with and takes none of the others. | CSV writer (0.5.0) | a decision of the maintainer on how the command line takes them (one flag each, the string of filter options, or none) | The writer takes every option; the command line has no flag for them. |
| The option of fixed column widths (`FIX` as the first token) is not written: each field is padded to the width of its column in characters, numbers to the right, and a number wider than its column is `###`. | CSV writer (0.5.0) | the widths of the columns in characters of the font of the cells | Measured once (a probe of the dialog's options); the width in characters of a column depends on the font, which the model does not hold beyond the digit of the default font. |
