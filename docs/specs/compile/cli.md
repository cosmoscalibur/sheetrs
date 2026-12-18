# Command line

`sheetrs-cli` has two programs. `sheetrs` writes manifests, compiles, runs and lints; `sheetrs-runtime` is the program that an artifact is
made of, and the artifact does what the runtime does with the payload that follows its code. The engine that executes a book
is `sheetrs run`; the compiled form is executed by the artifact, and the two are different tools.

```text
sheetrs lint <book> [--config FILE] [--format text|json|sarif] [--select RULES] [--ignore RULES]
             [--severity risk|weakness|observation] [--now MOMENT]
sheetrs manifest <book> [-o manifest.json|-]
sheetrs compile <book> -o <artifact> [--manifest m.json] [--embed-book] [--now MOMENT] [--locale TAG]
                [--target <triple>] [--runtime <path>] [--payload-only]
sheetrs run <book> [--manifest m.json] [--input FILE|-] [--output FILE|-] [--output-book FILE.xlsx|.ods|.csv]
            [--now MOMENT] [--seed N] [--locale TAG] [--report] [--all]

<artifact> [--input FILE|-] [--output FILE|-] [--output-book FILE.xlsx|.ods|.csv] [--now MOMENT]
           [--seed N] [--manifest] [--template] [--report] [--all] [--payload FILE]
```

- A book is an XLSX, ODS or CSV file, chosen by its extension.
- `manifest` writes the manifest that the compiler detects. `compile` takes a manifest with `--manifest` and prunes to it;
  without one it detects the inputs and outputs and prunes to those (see [pruning](pruning.md)). `--now` is the moment at
  which the workbook is calculated when it is compiled, and the one the compiled form keeps (see below). `--embed-book` is the
  only way the artifact carries the original workbook; without it the artifact has none.
- The runtime of the artifact is `--runtime`, else `$SHEETRS_RUNTIME_DIR/<triple>/sheetrs-runtime[.exe|.wasm]` for
  `--target <triple>`, else `sheetrs-runtime` next to `sheetrs`. A target without a runtime is an error that says how to
  build one (`cargo build --release -p sheetrs-cli --bin sheetrs-runtime --target <triple>`). `sheetrs` does not call
  `cargo`. A runtime that starts with `\0asm` is a WebAssembly module and gets the payload as a custom section.
- `--payload-only` writes the payload alone, which the runtime takes with `--payload`.
- `sheetrs run` is the engine that executes a book: the book is read, the inputs go in, what is pending is calculated and the
  outputs of the manifest are read, the detected one or the one that `--manifest` declares (the same file that `compile
  --manifest` takes). `--output-book` writes the whole workbook as it is after the calculation, in the format of the extension
  (that of the book without a known one); the data output and the book come from that one run, and without `--output` only
  the book is written. `sheetrs run` refuses an artifact or a payload, with an error that says that it executes a
  book: an artifact executes itself, and a payload kept apart runs with `sheetrs-runtime --payload FILE`. The options that are
  the artifact's own, `--manifest` (which prints the manifest there), `--template`, `--payload` and an `--output-book` that
  writes the workbook embedded with `--embed-book`, belong to the artifact and the runtime.
- `--now MOMENT` is what `TODAY` and `NOW` give: `local` (the default), `utc`, an offset from UTC (`+05:30`, applied on UTC), an
  ISO 8601 timestamp (`2026-11-27T14:30:00`) or a serial date. A clock is read in each call of `NOW` and `TODAY`; a timestamp or a
  serial date gives that moment in every call. The offset that a timestamp writes is ignored: the date and the time written are the
  moment, in the date system of the workbook (1900 or 1904). Local time is the time zone that the system where the calculation runs
  has, as its configuration gives it (`TZ` and the zone database of the system, `/etc/localtime`, the settings of Windows), at the
  instant of each reading. `compile --now` (or `now` in the manifest; the option wins) is kept by the compiled form unresolved (in the canonical spelling of [the manifest](manifest.md)),
  so an artifact compiled with no `--now` gives the local time of each machine it runs on, and `--now` of the artifact wins for the run that
  gets it. A WebAssembly runtime has no zone to read: `local` reads UTC there and the calculation warns on the standard error (see
  [WebAssembly](wasm.md)). Time zones are only the local one and fixed offsets.
- `--locale TAG` (`es-CO`, `es_CO.UTF-8`) is the locale of the calculation, and it belongs to the compiler: `compile` takes it (or
  the `locale` of its manifest; the option wins) and the compiled form is calculated again in it and keeps it, so an artifact or
  a payload takes no locale option, and `run` takes it for the book it executes. Without it is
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
  the file or of `--select`, and `--severity` takes the place of `severity`. `--select` and `--ignore` can be repeated and take lists separated by commas of identifiers (`perfectxl/double-count`) and
  namespaces (`perfectxl`, `excelint`, `sheetrs`).
- `--now MOMENT` has the grammar of `--now` of `run` and is the present that `perfectxl/old-spreadsheet` measures the age of the
  workbook to; a timestamp or a serial date (in the 1900 system, as the creation date of the file is) fixes it, and without it the present is
  the local time.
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
sheetrs lint book.xlsx --now 2026-12-04 --select perfectxl/old-spreadsheet
```

```toml
# sheetrs-lint.toml
select = ["perfectxl", "sheetrs"]
ignore = ["perfectxl/hidden-rows", "sheetrs/personal-data"]
severity = "weakness"

[parameters]
max_sheets = 80
nested_calls = { weakness = 6, risk = 9 }
```

## Observations

| Behaviour | Test |
| --- | --- |
| `manifest` writes the detected manifest; `compile` makes an artifact that runs by itself, taking input from a file or from the standard input and writing to the standard output or a file; with the workbook embedded it writes a whole workbook; the manifest and the values of the inputs are printed by the artifact. | `a_manifest_and_a_compile_make_an_artifact_that_runs` in `sheetrs-cli` |
| An artifact compiled without the workbook refuses `--output-book` and says why. | same |
| `compile` prunes with no flag, and `--prune` is refused. | `compile_refuses_the_prune_flag` in `sheetrs-cli` |
| With no `--now` the clock is the local one of the system that runs; `local`, `utc`, an offset and a timestamp or serial date as `--now` give what they say, a timestamp whatever its offset and zone, in `run`. | `now_is_the_local_clock_unless_it_says_otherwise` in `sheetrs-cli` |
| A timestamp is the serial of the date system of the workbook it is calculated in (1900 or 1904); a serial is taken as the workbook has it. | `a_timestamp_of_now_is_a_serial_of_the_date_system_of_the_workbook` in `sheetrs-cli` |
| A compiled workbook keeps the `--now` of its compilation unresolved (a clock is read in each run, a timestamp or serial date fixes the moment), the payload states it, and the `--now` of a run wins. | `a_compiled_workbook_keeps_the_now_it_was_compiled_with` in `sheetrs-cli` |
| A compilation for a WebAssembly triple takes any `--now`, the local clock included. | `compile_for_webassembly_takes_the_local_clock` in `sheetrs-cli` |
| `--local` is not an option, and a `--now` that is none of the forms is refused. | `an_option_that_does_not_exist_or_a_now_that_does_not_read_is_refused` in `sheetrs-cli` |
| The help names the forms of `--now`. | `help_names_the_forms_of_now` in `sheetrs-cli` |
| `compile` and the runtime of a payload print the macro warning on the standard error (`warning: Macros disabled: Macros are disabled due to the Macro Security settings.`) when a cell that stays after the pruning calls a macro; with no such cell nothing is printed. `run` of a book prints it when any cell of the book calls a macro. | `macro_warning_on_stderr_when_a_cell_uses_a_macro` in `sheetrs-cli` |
| `--seed` fixes the result of `RAND` in a run, and `--all` calculates the formulas whose cached value the file is trusted for. | `the_seed_fixes_the_result_of_rand` and `all_calculates_the_formulas_whose_cached_value_the_file_is_trusted_for` in `sheetrs-cli` |
| `run` reads a CSV book. | `run_reads_a_csv_book` in `sheetrs-cli` |
| The `--locale` of `run` wins over the `locale` of its manifest. | `the_locale_option_wins_over_the_locale_of_the_manifest_of_a_run` in `sheetrs-cli` |
| `--output-book` of `run` writes the calculated values and the whole workbook, and the data output beside it is the one of the same run; with only the book nothing is printed; an extension that is no format gives the format of the book. | `the_book_that_run_writes_has_the_calculated_values_and_the_whole_workbook`, `the_data_output_of_a_run_that_writes_a_book_is_the_one_of_the_book`, `run_with_only_an_output_book_prints_no_data` and `an_output_book_with_an_extension_that_is_no_format_has_the_format_of_the_book` in `sheetrs-cli` |
| An output that names no place of the book fails and no book is written. | `an_output_that_is_no_place_of_the_book_fails_and_writes_no_book` in `sheetrs-cli` |
| A payload file runs under the runtime with `--payload`. | `payload_file_runs_under_runtime` in `sheetrs-cli` |
| `run` of a book gives the outputs of the detected manifest, taking input from a file or from the standard input and writing to the standard output or a file. | `run_calculates_a_book_with_the_inputs_it_is_given` in `sheetrs-cli` |
| `--manifest FILE` of `run` declares the inputs and the outputs, in the order of the manifest. | `a_declared_manifest_gives_the_inputs_and_outputs_of_a_run` in `sheetrs-cli` |
| `run` refuses an artifact and a payload, and the error says that it executes a book, that an artifact runs itself and that a payload runs with `sheetrs-runtime --payload FILE`. | `run_refuses_an_artifact_and_a_payload_and_says_how_they_run` in `sheetrs-cli` |
| `--template` and `--payload` are options of the artifact and not of `run`. | `the_options_of_an_artifact_are_not_options_of_run` in `sheetrs-cli` |
| A runtime with no payload, an unknown command and a missing book fail, with exit code 2 for the command. | `a_runtime_without_payload_and_bad_arguments_fail` in `sheetrs-cli` |
| With `LC_ALL`, `LC_NUMERIC` and `LANG` set to `es_CO.UTF-8`, `run` of a book and an artifact calculate `1.5&""` as `1.5`; a book with `--locale es-CO` as `1,5`, and an artifact refuses the option; an ODS book that says `es-CO` also gives `1.5`; `compile --locale es-CO` fixes `1,5` in the artifact. | `the_locale_comes_from_the_option_and_never_from_the_book_or_the_environment` and `a_locale_given_to_compile_is_fixed_in_the_artifact` in `sheetrs-cli` |
| `lint` prints the report as text, JSON or SARIF, with exit code 1 when it finds something and 0 when the selected rules and severities find nothing. | `the_text_report_lists_each_finding_under_its_sheet_and_rule_and_exits_with_one`, `the_json_report_gives_the_severity_scope_and_place_of_a_finding_and_exits_with_one`, `the_sarif_report_names_the_file_and_exits_with_one`, `a_selection_without_findings_exits_with_zero` and `the_selection_and_the_severity_narrow_the_findings` in `sheetrs-cli` |
| `lint` reads `sheetrs-lint.toml` from the current directory, or the file of `--config`, and `--select` takes the place of its selection and ignores; an ODS book is read as an XLSX one is. | `the_settings_come_from_the_current_directory_or_from_config_and_the_flags_win` in `sheetrs-cli` |
| `lint --now` fixes the moment that the age of a workbook is measured to, with the grammar of `run --now`; without it the moment is the local time. | `the_age_of_a_workbook_is_measured_to_the_moment_of_now`, `the_moment_of_a_lint_is_the_local_clock_unless_now_gives_another` in `sheetrs-cli` |
| A file of settings with an unknown key, a selector that names no rule, a format or severity that does not exist, a `--now` moment that does not read, a second book, a missing book or a missing file of settings are errors of use, with exit code 2. | `what_cannot_be_read_is_an_error_of_use` in `sheetrs-cli` |
