# Command line

`sheetrs-cli` has two programs. `sheetrs` writes manifests, compiles, runs and lints; `sheetrs-runtime` is the program that an artifact is
made of, and the artifact does what the runtime does with the payload that follows its code.

```text
sheetrs lint <book> [--config FILE] [--format text|json|sarif] [--select RULES] [--ignore RULES]
             [--severity risk|weakness|observation] [--today DATE|SERIAL]
sheetrs manifest <book> [-o manifest.json|-]
sheetrs compile <book> -o <artifact> [--manifest m.json] [--embed-book] [--now SERIAL|TIMESTAMP] [--local] [--locale TAG]
                [--target <triple>] [--runtime <path>] [--payload-only]
sheetrs run <artifact|payload|book> [run options] [--local] [--locale TAG]     (--local and --locale: a book only)

<artifact> [--input FILE|-] [--output FILE|-] [--output-book FILE.xlsx|.ods|.csv] [--now SERIAL|TIMESTAMP]
           [--seed N] [--manifest] [--template] [--uncompiled] [--report] [--all] [--payload FILE]
```

- A book is an XLSX, ODS or CSV file, chosen by its extension.
- `manifest` writes the manifest that the compiler detects. `compile` takes a manifest with `--manifest` and prunes to it;
  without one it detects the inputs and outputs and prunes to those (see [pruning](pruning.md)). `--now` (a serial date or an ISO 8601 timestamp, UTC when it has no offset) is the moment at
  which the workbook is calculated when it is compiled; the clock of the system (UTC, or local time with `--local`) when it is not given. `--embed-book` is the
  only way the artifact carries the original workbook; without it the artifact has none.
- The runtime of the artifact is `--runtime`, else `$SHEETRS_RUNTIME_DIR/<triple>/sheetrs-runtime[.exe|.wasm]` for
  `--target <triple>`, else `sheetrs-runtime` next to `sheetrs`. A target without a runtime is an error that says how to
  build one (`cargo build --release -p sheetrs-cli --bin sheetrs-runtime --target <triple>`). `sheetrs` does not call
  `cargo`. A runtime that starts with `\0asm` is a WebAssembly module and gets the payload as a custom section.
- `--payload-only` writes the payload alone, which a runtime takes with `--payload`.
- `sheetrs run` runs an artifact or a payload as the runtime does; given a book it compiles it in memory (detecting inputs and
  outputs) with the book embedded and runs that. `--uncompiled` runs a book as a runtime that opens it does, and not through the
  compiled form: the book is read, the inputs go in, what is pending is calculated and the outputs of the detected manifest are
  read. It is the reference that a compiled run is the same as, and only `sheetrs` has it: an artifact reads no book from a path.
- The clock of the system, which `TODAY` and `NOW` read when no `--now` is given, is UTC or local time, and it belongs to the
  compiler as the locale does: without an option it is UTC (`"clock": "utc"`) on every platform, and `--local` (or `"clock": "local"` in
  the manifest; the option wins) chooses local time. The compiled form keeps the choice, so an artifact or a payload takes no clock
  option, and `run` takes `--local` only for a book (compiled in memory, or `--uncompiled`). Local time is the time zone that the
  system where the calculation runs has, as its configuration gives it (`TZ` and the zone database of the system, `/etc/localtime`,
  the settings of Windows), at the instant of the reading (UTC where the system has no zone), so an artifact compiled with `--local`
  gives the local time of each machine it runs on and one compiled without it gives UTC on all of them. A WebAssembly runtime has no
  zone to read: a calculation that needs the local clock there is an error that asks for `--now` (see [WebAssembly](wasm.md)). No
  option names a time zone or an offset. `--now` fixes the moment and does not change the zone: it wins over either choice for the
  run that gets it, and a compiled form keeps the clock it was compiled with.
- `--locale TAG` (`es-CO`, `es_CO.UTF-8`) is the locale of the calculation, and it belongs to the compiler: `compile` takes it (or
  the `locale` of its manifest; the option wins) and the compiled form is calculated again in it and keeps it, so an artifact or
  a payload takes no locale option, and `run` takes it only for a book (compiled in memory, or `--uncompiled`). Without it is
  `en_US`, whatever the book says (the office takes none from a file) and whatever the environment (`LC_ALL`, `LANG`) or the
  settings of the system say, which are never read (see [localization](../model/l10n.md)).
- The input comes from `--input` (a file, or `-` for the standard input), the output goes to `--output` (a file, or `-` or
  nothing for the standard output); when only `--output-book` is given the data output is not written.

## Lint

`sheetrs lint` runs the rules of the [linter](../lint/README.md) on an XLSX, ODS or CSV book and prints the report on the
standard output. Its exit code is 0 when nothing of the severities asked for is found, 1 when something is, and 2 when the
arguments, the settings or the book cannot be read (the error goes to the standard error).

- The settings are the file of `--config`, else `sheetrs-lint.toml` in the current directory, else the defaults (every rule,
  every severity); the format of the file is in [settings](../lint/settings.md). `--select` takes the place of the `select`
  and the `ignore` of the file (as in Ruff, a selection on the command line starts over), `--ignore` adds to the `ignore` of
  the file or of `--select`, and `--severity` and `--today` take the place of `severity` and of the
  parameter `today`. `--select` and `--ignore` can be repeated and take lists separated by commas of identifiers (`perfectxl/double-count`) and
  namespaces (`perfectxl`, `excelint`, `sheetrs`).
- `--today` is a date (`2026-12-04`) or a serial number of the 1900 system; without it `perfectxl/old-spreadsheet` is not
  evaluated.
- `--format text` (the default) groups the findings by the workbook and then by sheet, and inside by rule, each with its
  severity, its cells and its message, and ends with the counts of each severity. `--format json` is a list of objects with
  `rule`, `severity`, `scope` (`workbook`, `sheet`, `cell` or `range`), `sheet`, `range` and `message`, in the order of the
  report. `--format sarif` is a SARIF 2.1.0 log of one run: the rules that ran as the rules of the tool (the identifier and
  its last part in upper camel case as the name), each finding as a result of level `error` for a risk, `warning` for a
  weakness and `note` for an observation, with the book as its artifact and the sheet and cells as a logical location.

```sh
sheetrs lint book.xlsx                                   # every rule, as text
sheetrs lint book.ods --select perfectxl --severity risk # the risks of PerfectXL only
sheetrs lint book.xlsx --ignore excelint,perfectxl/circular-reference --format json > findings.json
sheetrs lint book.xlsx --config ci/lint.toml --format sarif > book.sarif
sheetrs lint book.xlsx --today 2026-12-04 --select perfectxl/old-spreadsheet
```

```toml
# sheetrs-lint.toml
select = ["perfectxl", "sheetrs"]
ignore = ["perfectxl/hidden-rows", "sheetrs/personal-data"]
severity = "weakness"

[parameters]
max_sheets = 80
nested_calls = { weakness = 6, risk = 9 }
today = "2026-12-04"
```

## Observations

| Behaviour | Test |
| --- | --- |
| `manifest` writes the detected manifest; `compile` makes an artifact that runs by itself, taking input from a file or from the standard input and writing to the standard output or a file; with the workbook embedded it writes a whole workbook; the manifest and the values of the inputs are printed by the artifact; `run` compiles a book in memory. | `manifest_compile_run_artifact` in `sheetrs-cli` |
| An artifact compiled without the workbook refuses `--output-book` and says why. | same |
| `compile` prunes with no flag, and `--prune` is refused. | `compile_prunes_no_prune_flag` in `sheetrs-cli` |
| The clock is UTC in any zone of the system; `--local` (`run` of a book and `compile`) makes it the local time of the system where the calculation runs. `--now` fixes the moment, a serial date or a timestamp (UTC without an offset), and leaves the zone to the clock that is chosen. A compiled workbook keeps the clock it was compiled with, with or without `--now`, and its program refuses `--local`; a `--now` that does not read is refused. | `clock_is_utc_unless_local_is_asked` in `sheetrs-cli` |
| A moment is a serial date of the 1900 system in UTC, and what is neither a finite serial nor a timestamp is refused. | `a_moment_is_a_serial_of_the_1900_system_in_utc` and `a_moment_that_is_not_a_serial_or_a_timestamp_is_refused` in `sheetrs-cli` |
| `compile`, `run` of a book and the runtime of a payload print the macro warning on the standard error (`warning: Macros disabled: Macros are disabled due to the Macro Security settings.`) when a cell that stays after the pruning calls a macro; with no such cell nothing is printed. | `macro_warning_on_stderr_when_a_cell_uses_a_macro` in `sheetrs-cli` |
| A payload file runs under the runtime with `--payload`. | `payload_file_runs_under_runtime` in `sheetrs-cli` |
| A runtime with no payload, an unknown command and a missing book fail, with exit code 2 for the command. | `no_payload_bad_arguments_fail` in `sheetrs-cli` |
| With `LC_ALL`, `LC_NUMERIC` and `LANG` set to `es_CO.UTF-8`, `run` of a book (compiled in memory or `--uncompiled`) and an artifact calculate `1.5&""` as `1.5`; a book with `--locale es-CO` as `1,5`, and an artifact refuses the option; an ODS book that says `es-CO` also gives `1.5`; `compile --locale es-CO` fixes `1,5` in the artifact. | `the_locale_comes_from_the_option_and_never_from_the_book_or_the_environment` and `a_locale_given_to_compile_is_fixed_in_the_artifact` in `sheetrs-cli` |
| `lint` prints the report as text, JSON or SARIF, with exit code 1 when it finds something and 0 when the selected rules and severities find nothing. | `the_report_is_text_json_or_sarif_and_the_exit_code_says_whether_something_was_found` in `sheetrs-cli` |
| `lint` reads `sheetrs-lint.toml` from the current directory, or the file of `--config`, and `--select` takes the place of its selection and ignores; an ODS book is read as an XLSX one is. | `the_settings_come_from_the_current_directory_or_from_config_and_the_flags_win` in `sheetrs-cli` |
| A file of settings with an unknown key, a selector that names no rule, a format or severity that does not exist, a day that does not read, a second book, a missing book or a missing file of settings are errors of use, with exit code 2. | `what_cannot_be_read_is_an_error_of_use` in `sheetrs-cli` |
