# Macros and external links

The model lists the macro code and the documents a workbook refers to; it never runs the code
and never opens the documents.

## Behaviour of the model

- `Workbook::macro_modules` lists each module as the library (or project) it is in, its name and
  its kind, `Basic` or `Vba`, and `Workbook::macro_code` gives its code as the office gives it and `Workbook::macro_stored_code` as the file stores it (see
  [XLSX](../io/xlsx/macros.md) and [ODS](../io/ods/macros.md)), or nothing when it could not be read.
- `Workbook::external_links` lists each document once, with the target as the file writes it. A
  path relative to the workbook stays relative, because a reader of a stream does not know where
  the workbook is.

## Observations

| Behaviour | Test |
| --- | --- |
| Loading a document that holds a Basic library through the API raises no confirmation request at any of the four macro security levels, whatever the way of loading (no handler, a handler that approves or refuses, `MacroExecutionMode` never or always), and the library can be loaded (`macro_observations.tsv`). The strings of the office for a document whose macros are disabled are the title `Macros disabled` and the message `Macros are disabled due to the Macro Security settings.`; `Workbook::security_warning` gives that title and message when the workbook holds a macro module. | `workbook_with_macros_gives_a_security_warning` and `workbook_without_macros_gives_no_security_warning` in `sheetrs-core`; `the_modules_of_the_project_are_listed_with_its_name`, `a_workbook_with_a_vba_project_gives_the_macro_warning`, `a_package_without_a_vba_project_has_no_modules` and `a_package_without_a_vba_project_gives_no_security_warning` (VBA) in `sheetrs-xlsx`; `a_workbook_with_basic_code_gives_a_security_warning` (Basic) in `sheetrs-ods` |
| LibreOffice names the documents a workbook refers to and the modules it holds, which the oracle reports for every case after the workbook is loaded. | every test of `tests/oracle.rs` in `sheetrs-xlsx`, `sheetrs-ods` and `sheetrs-csv` |

## Macro warning: state and options

Information for a decision of the maintainer on the macro warning (`MACRO_WARNING`, `Workbook::security_warning`,
the information bar); nothing here is decided.

### What `LibreOffice` 26.8 does

- A new profile has the macro security level 2, High (`MacroSecurityLevel` of
  `/org.openoffice.Office.Common/Security/Scripting`), and `DisableMacrosExecution` false
  (`macro_warning_observations.tsv`, `observe_macro_warning.py`).
- An ODS document whose Basic library holds `TWICE`, loaded hidden through the API, has `AllowMacroExecution` false
  (the property of `XEmbeddedScripts` of the document) at every level from 0 to 3, without `MacroExecutionMode` and
  with it 0 (never) or 2; with 4 (always, without warning) it is true. Its cell `=TWICE(2)` is `#MACRO?` when the
  macros are not allowed and `#NAME?` with 4 (same table). The load raises no request to the interaction handler at
  any level (`macro_observations.tsv`).
- No information bar is reported in that load: `XInfobarProvider.hasInfobar` of the controller is false for every id
  that `observe_macro_warning.py` asks (`macro`, `macros`, `macrosecurity`, `readonly`, `signature`, `securitywarn`,
  `hiddentrackchanges`, `whatsnew`). The oracle runs without a screen (`--headless`), so what the interface shows was
  not observed.
- The English strings of the office about disabled macros, found in `program/libmergedlo.so` of the installation (its
  bytes, not its source; `string` and `resource` lines of `macro_warning_observations.tsv`): `Macros disabled`; `Macros are disabled due to the Macro Security settings.`; `Macros in
  this document are disabled due to the Macro Security settings.`; `Macros are signed, but the document (containing
  document events) is not signed.`; `Macros are signed, but at least one signature has problems.`; `Execution of
  macros is disabled for this document.`; and the buttons `Show Macros` and `Show Security Options`. The names of
  resources near them are `STR_MACROS_DISABLED`, `STR_MACROS_DISABLED_TITLE`, `STR_MACROS_DISABLED_CONTENT_UNSIGNED`,
  `STR_MACROS_DISABLED_SIGNATURE_INVALID` and `STR_CONTAINS_MACROS`; which name goes with which text, and which text
  the bar of the interface shows, does not follow from the order of the strings in the library.
- The API that exposes the state: the argument `MacroExecutionMode` of a load (`com.sun.star.document.MacroExecMode`),
  `AllowMacroExecution` of the document, the configuration above, and `XInfobarProvider` of the controller of a frame.

### What the model keeps

- `MACRO_WARNING` is a `SecurityWarning` with the title `Macros disabled` and the message `Macros are disabled due to
  the Macro Security settings.`. `Workbook::security_warning` gives it when the workbook holds a macro module.
- The compilation gives it in `Compiled.report.security_warning`, and a loaded program in `Program::security_warning`,
  only when a formula that stays after the pruning, or a defined name, calls a function that `LibreOffice` does not
  have, in a workbook with macro modules (see [the compiled form](../compile/compiled-form.md)); `sheetrs compile`,
  `sheetrs run` of a book and the runtime print it on the standard error as `warning: Macros disabled: Macros are
  disabled due to the Macro Security settings.` (see [the command line](../compile/cli.md)). It tells the user of a
  compiled workbook that a cell calls a macro, which the engine never runs.

### What is left to decide

1. Whether the warning stays in the model (`Workbook::security_warning`) or moves to the callers that run a workbook
   (the compiler and the command line), since the reader never runs a macro.
2. Whether the command line prints it, and in which form: the strings of the office, or a message of its own that
   names the cells and the functions that are macros.
3. Whether the text is localized: the strings above are the English ones; the engine has no language of its interface
   (the locale of the calculation is not one).
4. Whether the warning depends on a security level, as the office's state does, or always shows, since the engine
   never runs a macro at any level.

Recommendation: keep the warning out of the reader and give it from the callers that run a workbook (the compiler and
the command line), with a message of the engine in English that names the cells that call a macro, and with the strings
of the office only as its title; leave the localization out until the engine has a language of its interface. The
value of a cell that calls a macro (`#MACRO?` in the oracle at the default level) is the open defect below.

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| The mapping of the strings `Macros disabled` and `Macros are disabled due to the Macro Security settings.` to the information bar of the interface is an inference from the strings of the library of the office 26.8. The model gives the warning (`Workbook::security_warning`, a `SecurityWarning` with title and message, `None` without macros) for both readers; the compilation and the execution of a workbook (`sheetrs-compile`, `sheetrs-cli`) show it when a cell that stays after the pruning uses a macro (see [the compiled form](../compile/compiled-form.md)). The linter reads the inventory as it is (see [data for the linter](lint-data.md)). | model (0.5.0) | the decision of the maintainer on the macro warning ([state and options](#macro-warning-state-and-options)) | Only the API was driven, which shows no bar. |
| The value of a cell that calls a macro has not been compared with the model: the oracle gives `#MACRO?` at every security level when the macros are not allowed, and `#NAME?` when they are (`macro_warning_observations.tsv`). | model (0.5.0) | a case of the model against that table | No case compares them. |
