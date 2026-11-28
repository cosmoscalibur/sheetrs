# Macros and external links

The model lists the macro code and the documents a workbook refers to; it never runs the code
and never opens the documents.

## Behaviour of the model

- `Workbook::macro_modules` lists each module as the library (or project) it is in, its name and
  its kind, `Basic` or `Vba`, and `Workbook::macro_code` gives its code as the file stores it (see
  [XLSX](../io/xlsx/macros.md) and [ODS](../io/ods/macros.md)), or nothing when it could not be read.
- `Workbook::external_links` lists each document once, with the target as the file writes it. A
  path relative to the workbook stays relative, because a reader of a stream does not know where
  the workbook is.

## Observations

| Behaviour | Test |
| --- | --- |
| Loading a document that holds a Basic library through the API raises no confirmation request at any of the four macro security levels, whatever the way of loading (no handler, a handler that approves or refuses, `MacroExecutionMode` never or always), and the library can be loaded (`macro_observations.tsv`). The strings of the office for a document whose macros are disabled are the title `Macros disabled` and the message `Macros are disabled due to the Macro Security settings.`; `Workbook::security_warning` gives that title and message when the workbook holds a macro module. | `macros_give_security_warning` in `sheetrs-core`; `modules_listed_project_name` and `no_vba_project_no_modules` (VBA) in `sheetrs-xlsx`; `basic_code_gives_security_warning` (Basic) in `sheetrs-ods` |
| LibreOffice names the documents a workbook refers to and the modules it holds, which the oracle reports for every case after the workbook is loaded. | every test of `tests/oracle.rs` in `sheetrs-xlsx`, `sheetrs-ods` and `sheetrs-csv` |

## Open defects

- The mapping of the strings `Macros disabled` and `Macros are disabled due to the Macro Security
  settings.` to the information bar of the interface is an inference from the strings of the
  library of the office 26.8: only the API was driven, which shows no bar. The model gives the warning
  (`Workbook::security_warning`, a `SecurityWarning` with title and message, `None` without
  macros) for both readers; the compilation and the execution of a workbook (`sheetrs-compile`,
  `sheetrs-cli`) show it when a cell that stays after the pruning uses a macro (see
  [the compiled form](../compile/compiled-form.md)). The linter (M6) reads the inventory as it is (see
  [data for the linter](lint-data.md)).
- That the calculation behaves as if a macro did not exist has not been compared with the oracle.
