# Localization in the office: the file or the settings

What `LibreOffice` 26.8 takes from an XLSX, an ODS or a delimited text, and what it takes from its own settings, when
a result depends on a locale. This page measures the office; what the engine does is in [localization](l10n.md).

## Summary

- The locale that changes results is the one of the office: `ooSetupSystemLocale` of its profile, or, when that is
  empty, the locale variables of the environment (`LC_ALL` and `LANG` set together to `de_DE.UTF-8`).
- It is the same for XLSX, ODS and a new document: `VALUE`, `DATEVALUE`, `FIXED`, `DOLLAR`, a number joined to a
  text, a date read from a text and the separators of a formula in the interface change with the office, and none of
  them changes with the file; `TEXT` with a plain format does too, in a cell whose number format has no language.
- The language of the default style of an ODS (`fo:language`, `fo:country`) and the `dc:language` of an XLSX or ODS
  are read and saved again, but they change no result: they are the language of the text (spelling) and a field of
  the properties of the document.
- The file fixes one thing: a language written inside a number format, `[$-407]` in XLSX or `number:language` in a
  data style of ODS. It decides what the cell shows and what `TEXT` gives in that cell.
- A cell saved as text stays text when the file is loaded, in both formats. What a program writes through the API
  (`setFormula`) is read in English whatever the locale of the office.
- A delimited text follows the language of its import options, and the locale of the office when they name none.
- When it saves, the office writes the locale of the system as the `dc:language` of an XLSX that had none, and the
  language of the text of the document as the default style of an ODS.
- So the localization is fixed neither by the XLSX nor by the ODS: it depends on the settings of the office, except
  for the number formats that carry a language.

## How it was measured

`observe_l10n_office.py <output-dir>` (`scripts/oracle-run.sh`) builds the files, starts the office once for each
profile, loads each file, calculates it, writes entries through UNO, saves it again as XLSX and as ODS, and writes
`l10n_office_observations.tsv`, `l10n_office_saved.tsv` and `l10n_office_config.tsv` (`crates/sheetrs-testkit/data`).
Each row is `profile`, `source`, `item`, `value`. An item of a formula ends in the column of its cell: `@A` has the
default style; `@B` has `[$-407]General` in XLSX and a cell style with `fo:language="de"` `fo:country="DE"` in ODS;
`@C` has `[$-240A]General` in XLSX and a data style with `number:language="de"` `number:country="DE"` in ODS.

| Profile | Setting of the profile | Environment |
| --- | --- | --- |
| `sys-en-US`, `sys-es-CO`, `sys-de-DE` | `/org.openoffice.Setup/L10N/ooSetupSystemLocale` | `C.UTF-8` |
| `env-C` | none | `C.UTF-8` |
| `env-de-DE` | none | `LC_ALL` and `LANG` `de_DE.UTF-8` |
| `sys-en-US+doclang-de-DE` | `ooSetupSystemLocale` `en-US` and `/org.openoffice.Office.Linguistic/General/DefaultLocale` `de-DE` (the default language of documents) | `C.UTF-8` |
| `sys-en-US+ui-de` | `ooSetupSystemLocale` `en-US` and `/org.openoffice.Setup/L10N/ooLocale` `de` (the language of the interface) | `C.UTF-8` |

| Source | What it holds |
| --- | --- |
| `xlsx` | No locale. |
| `xlsx-dclang-de-DE` | `dc:language` `de-DE` in `docProps/core.xml`. |
| `ods-none`, `ods-en-US`, `ods-es-CO`, `ods-de-DE` | The default style of cells without `fo:language` and `fo:country`, or with the locale of its name. |
| `ods-dclang-de-DE` | `dc:language` `de-DE` in `meta.xml`, no language in the default style. |
| `new` | A new document (`private:factory/scalc`) with the same formulas written by `setFormula`. |
| `csv-nolang`, `csv-1033`, `csv-9226` | A delimited text whose import options name no language, `1033` (`en-US`) or `9226` (`es-CO`). |

## What the file fixes and what the office decides

"Office" is the locale of the office (`ooSetupSystemLocale`, or the environment when it is empty). In every row
where only the office decides, the value is the same for all the sources of one profile; in every row where a file
decides, it is the same for all the profiles.

The language of the default style of an ODS (`fo:language` and `fo:country`) is, in the office, only the language of the text
(`CharLocale` below): no result of the table changes with it, and the engine does not calculate with it (see
[localization](l10n.md)).

| Behaviour | XLSX | ODS | CSV | Decided by | Evidence (`l10n_office_observations.tsv` unless named) |
| --- | --- | --- | --- | --- | --- |
| `TEXT` with a format of dates or numbers without a language (names of days and months, `AM/PM`, the separators of `#,##0.00`) | office | office | — | the office; the language of the format of the cell when it has one (`[$-407]` in XLSX, `number:language` in ODS), not `fo:language` of a cell style nor of the default style | `text_dddd@A` is `Tuesday`, `martes`, `Dienstag` by profile in every source; `@B` of `xlsx` and `@C` of the ODS are `Dienstag` in every profile; `@B` of the ODS equals `@A` |
| How `TEXT` reads its format code | office | office | — | the same locale as above: in `es-CO` and `de-DE` the point of `"0.0"` groups (`02`), and in `de-DE` `"[$-407]dddd"` gives `dddd` | `text_0.0@A`, `text_[$-407]dddd@A` |
| `TEXT` with `[$-LCID]` in the format | the formula | the formula | — | the prefix, in `en-US` and `es-CO` | `text_[$-407]dddd@A` is `Dienstag` in `sys-en-US`, `sys-es-CO`, `env-C` |
| `VALUE`, a text in arithmetic (`"1,5"+0`), `DATEVALUE` | office | office | — | the office only; the format of the cell changes only the string shown | `value_1,5`, `value_5/3/2024`, `text1,5+0`, `datevalue_5-Mär-2024` (the value of `@A`, `@B` and `@C` is the same) |
| `NUMBERVALUE` with one argument | — | — | — | nothing: it reads with no separator (see [values](../formulas/values.md)), so `"1,5"` and `"1.5"` are `#VALUE!` in every profile and source | `numbervalue_1,5`, `numbervalue_1.5` |
| `FIXED`, `DOLLAR`, a number joined to a text (`1.5&""`) | office | office | — | the office only (`1.234,50 €` in `de-DE`, `$1.234,50` in `es-CO`) | `fixed`, `dollar`, `number&text` (`@A`, `@B` and `@C` equal) |
| A date or a boolean joined to a text (`DATE(2024,3,5)&""`, `TRUE()&""`) | — | — | — | nothing: `45356` and `1` everywhere | `date&text`, `bool&text` |
| Order of texts (`"a"<"B"`, `"ñ"<"o"`, `"ä"<"b"`, `"z"<"ä"`, `"ch"<"d"`) | — | — | — | the same in `en-US`, `es-CO` and `de-DE`; only the word shown for the boolean follows the format | `a<B`, `ñ<o`, `ä<b`, `z<ä`, `ch<d` |
| What a number format without a language shows (`dddd`, `#,##0.00`, `General`; in XLSX also the built-in formats 4 and 14) | office | office | — | the office; the default style of an ODS does not change it | `display_dddd`, `display_#,##0.00`, `display_general_1.5`, and for XLSX `display_builtin4`; the short date of XLSX (format 14) is `3/5/2024`, `05/03/2024`, `05.03.2024` by profile (`display_short_date`) |
| What a date style of ODS with its parts in a written order shows (`number:automatic-order="true"`) | — | file | — | the file: `5/3/2024` in every profile | `display_short_date` of the ODS sources |
| What a number format with a language shows | file | file | — | the file | `display_[$-407]dddd`, `display_[$-407]#,##0.00` are the same in every profile |
| A cell saved as text that looks like a number or a date | file | file | — | the file: it stays text | `text_5/3/2024@typed`, `text_1,5@typed`; `@untyped` (ODS cell without `office:value-type`) |
| A delimited field that looks like a number, a date or a boolean | — | — | options, else office | the language of the import options; the office when they name none | the type and value of `csv_*` of `csv-1033` and `csv-9226` are the same in every profile (the string shown follows the office); those of `csv-nolang` change with the profile |
| An entry written by `setFormula` (`5/3`, `1,5`, `TRUE`) and by `setString` | API | API | — | nothing: `setFormula` reads `en-US` (`1,5` and `VERDADERO` are texts, `5/3` is the 3rd of May of the year of the run, 2026 in the TSV), `setString` is always a text | `entry_formula_*`, `entry_string_*` |
| Grammar of `setFormula` and `getFormula` | API | API | — | nothing: `;` between arguments, `.` as the decimal point, English names; `SUM(1,2)`, `SUMME(1;2)` and `SUMA(1;2)` are `#NAME?` | `*@getFormula`, `entry_formula_=SUM*` |
| Grammar of the interface (`FormulaLanguage.NATIVE`) | office | office | — | the office: `,` and `.` in `en-US`, `;` and `,` in `es-CO` and `de-DE`; English names; the interface is English (below) | `*@native`, `separators_NATIVE/*`; `separators_API/*`, `separators_ODFF/*` and `separators_OOXML/*` are the same in every profile |
| Language of the text of the document and of its cells (`CharLocale`) | office (`DefaultLocale`, else the system) | file, else office | office | the default style of an ODS; otherwise `DefaultLocale` of the profile, otherwise the office | `doc.CharLocale`, `cellA1.CharLocale`, `cellB1.CharLocale` |
| Language of the properties of the document | file | file | — | `dc:language` of `docProps/core.xml` (XLSX) or of `meta.xml` (ODS); empty otherwise | `DocumentProperties.Language` |
| Standard formats of a new document | office | office | office | the office (`MM/DD/YY`, `DD/MM/AA`, `TT.MM.JJ`) | `standard_DATE_format` |

## What a save writes (`l10n_office_saved.tsv`)

| Saved as | Locale written |
| --- | --- |
| XLSX | `dc:language` in `docProps/core.xml`: the `dc:language` the source had, else the locale of the office (not `DefaultLocale`: `sys-en-US+doclang-de-DE` writes `en-US`). The prefixes `[$-LCID]` of an XLSX source are kept; an ODS source with three data styles of `de`/`DE` gets `[$-407]` in two formats of `xl/styles.xml`. No other part names a locale. |
| ODS | `fo:language` and `fo:country` of the default style in `styles.xml`: the language of the text of the document (`CharLocale` above), with `style:language-asian` `zh`/`CN` and `style:language-complex` `hi`/`IN`; the `fo:language` and `fo:country` of a cell style of an ODS source, in `content.xml`; `dc:language` in `meta.xml` only when the source had one; `number:language` and `number:country` in each data style that had a language (`[$-407]` is written as `de`/`DE`, `[$-240A]` as `es`/`CO`). |

## Settings of the profile (`l10n_office_config.tsv`)

| Key | What the probe shows |
| --- | --- |
| `/org.openoffice.Setup/L10N/ooSetupSystemLocale` | Rules every result above. Empty, the office takes the environment (`env-de-DE` gives the results of `sys-de-DE`, `env-C` those of `sys-en-US`); the image has no `de_DE.UTF-8` of glibc, so only the name of the variable reaches the office. |
| `/org.openoffice.Office.Linguistic/General/DefaultLocale` | Changes only the language of the text of a document without one and the default style it saves in ODS; no result changes. |
| `/org.openoffice.Setup/L10N/ooLocale` | The interface. Set to `de`, the office reads `en-US` back and nothing changes. |
| `/org.openoffice.Office.Calc/Formula/Syntax/SeparatorArg`, `SeparatorArrayRow`, `SeparatorArrayCol`, `Grammar` | Empty in every profile, before and after the run: the separators of the interface come from the locale of the office. `EnglishFunctionName` is `false`. |
| `ooSetupCurrency`, `DecimalSeparatorAsLocale`, `DateAcceptancePatterns` | Not set; read as empty, `true` and empty. |

## Not measured

| Case | Why |
| --- | --- |
| A language of the interface other than English, and the names of functions it would show | The image of the oracle has only the English language pack; `ooLocale` `de` is read back as `en-US`. |
| The locale of the system on Windows and macOS | The oracle runs only in the Linux container. |
| Separators of the interface set by hand (`SeparatorArg`), `ooSetupCurrency`, `DateAcceptancePatterns` | Not set in any profile. |
| Which of `LC_ALL` and `LANG` wins | `env-de-DE` sets both to the same locale. |
| The standard formats of an ODS | The ODS sources have no format that stands for a standard one. |
| Which German data style of an ODS loses its prefix when saved as XLSX | The saved file was not compared format by format. |
| A locale whose order of texts differs from these three (`sv-SE`, where `ä` follows `z`) | The probe runs `en-US`, `es-CO` and `de-DE`, which order the pairs the same. |
| `number:automatic-order` of a date style of ODS | The style shows `5/3/2024` in every profile, the order written in the style; whether the attribute is read is not established. |
