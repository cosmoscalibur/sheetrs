# Command line

`sheetrs-cli` has two programs. `sheetrs` writes manifests, compiles, runs and lints; `sheetrs-runtime` is the program that an artifact is
made of, and the artifact does what the runtime does with the payload that follows its code. The engine that executes a book
is `sheetrs run`; the compiled form is executed by the artifact, and the two are different tools.

```text
sheetrs lint <book> [--config FILE] [--format text|json|sarif] [--select RULES] [--ignore RULES] [--max-cells CELLS]
             [--severity risk|weakness|observation] [--now MOMENT]
sheetrs manifest <book> [-o manifest.json|-] [--max-cells CELLS]
sheetrs compile <book> -o <artifact> [--manifest m.json] [--embed-book] [--now MOMENT] [--seed N] [--locale TAG]
                [--all] [--target <triple>] [--payload] [--max-cells CELLS]
sheetrs run <book> [--manifest m.json] [--input FILE|-] [--output FILE|-] [--output-book FILE]
            [--now MOMENT] [--seed N] [--locale TAG] [--all] [--max-cells CELLS]

<artifact> [--input FILE|-] [--output FILE|-] [--output-book FILE] [--manifest] [--payload FILE] [--max-cells CELLS]
```

- A book is an XLSX, ODS or CSV file, chosen by its extension.
- `manifest` writes the manifest that the compiler detects. `compile` takes a manifest with `--manifest` and prunes to it;
  without one it detects the inputs and outputs and prunes to those (see [pruning](pruning.md)). `--now` is the moment at
  which the workbook is calculated when it is compiled, and the one the compiled form keeps (see below). `--embed-book` is the
  only way the artifact carries the original workbook; without it the artifact has none.
- An artifact is the runtime program of its platform followed by the payload. `--target <triple>` names the platform and the
  runtime is `sheetrs-runtime[.exe|.wasm]` in `$SHEETRS_RUNTIME_DIR/<triple>/`, or in `runtimes/<triple>/` next to `sheetrs` when the
  variable is not set; without `--target` it is the `sheetrs-runtime` next to `sheetrs`. A target without a runtime is an error that
  says where to put one and how to build it (`cargo build --release -p sheetrs-cli --bin sheetrs-runtime --target <triple>`).
  `sheetrs` does not call `cargo`. A runtime that starts with `\0asm` is a WebAssembly module and gets the payload as a custom
  section.
- `--payload` of `compile` writes the payload alone, without a runtime; `--payload FILE` of the runtime runs a payload: the same noun, each in the
  tool where it means something.
- `-o` names what each command writes: the manifest in `manifest`, the artifact in `compile` and the output data in `run` and in an
  artifact.
- `sheetrs run` is the engine that executes a book: the book is read, the inputs go in, what is pending is calculated and the
  outputs of the manifest are read, the detected one or the one that `--manifest` declares (the same file that `compile
  --manifest` takes). `--output-book` writes the whole workbook as it is after the calculation, in the format of the extension
  (that of the book without a known one); the data output and the book come from that one run, and without `--output` only
  the book is written. `sheetrs run` refuses an artifact or a payload, with an error that says that it executes a
  book: an artifact executes itself, and a payload kept apart runs with `sheetrs-runtime --payload FILE`. The options that are
  the artifact's own, `--manifest` (which prints the manifest there), `--payload` and an `--output-book` that
  writes the workbook embedded with `--embed-book`, belong to the artifact and the runtime. What the calculation takes is fixed by
  the compilation: `--now`, `--seed` and `--locale` (or `now`, `seed` and `locale` of the manifest) are options of
  `compile` (and of `sheetrs run`, which has no compilation); the artifact has none of them. `--all` (or `all` of the manifest) belongs
  to the compilation alone: it calculates every formula when the workbook is compiled, and a run of the artifact always calculates
  what the inputs it is given change, whatever the compilation did; `sheetrs run --all` calculates every formula of that run. `--output-book` writes the format
  of the book it comes from (the book of `run`, the embedded one of an artifact) and refuses a file of another extension.
- `--now MOMENT` is what `TODAY` and `NOW` give: `local` (the default), `utc`, an offset from UTC (`+05:30`, applied on UTC), an
  ISO 8601 timestamp (`2026-11-27T14:30:00`) or a serial date. A clock is read in each call of `NOW` and `TODAY`; a timestamp or a
  serial date gives that moment in every call. The offset that a timestamp writes is ignored: the date and the time written are the
  moment, in the date system of the workbook (1900 or 1904). Local time is the time zone that the system where the calculation runs
  has, as its configuration gives it (`TZ` and the zone database of the system, `/etc/localtime`, the settings of Windows), at the
  instant of each reading. `compile --now` (or `now` in the manifest; the option wins) is kept by the compiled form as the instruction it is and not as an instant (in the canonical spelling of [the manifest](manifest.md)),
  so an artifact compiled with no `--now` gives the local time of each machine it runs on, and the artifact has no `--now` of its own. A WebAssembly runtime has no zone to read: `local` reads UTC there and the calculation warns on the standard error (see
  [WebAssembly](wasm.md)). Time zones are only the local one and fixed offsets.
- `--locale TAG` (`es-CO`, `es_CO.UTF-8`) is the locale of the calculation, and it belongs to the compiler: `compile` takes it (or
  the `locale` of its manifest; the option wins) and the compiled form is calculated again in it and keeps it, so an artifact or
  a payload takes no locale option, and `run` takes it for the book it executes. Without it is
  `en_US`, whatever the book says (the office takes none from a file) and whatever the environment (`LC_ALL`, `LANG`) or the
  settings of the system say, which are never read (see [localization](../model/l10n.md)).
- The commands of `sheetrs` read their command line with [`clap`](https://crates.io/crates/clap): an option that takes a value also
  takes it as `--option=value`, `-i` (of `run` and the artifact) and `-o` (of `manifest`, `compile`, `run` and the artifact) are the short forms of `--input` and `--output`, and every help names them, and the
  runtime of an artifact reads `--option=value`, `-ovalue` and `-o=value` by hand and names the argument as it was written when it refuses it.
- `sheetrs <command> --help` (or `-h`, or `sheetrs help <command>`) prints the usage of that command alone on the standard output
  with exit code 0; the artifact's own `--help` does the same for the artifact. A command line that cannot be read (an option
  that does not exist, an option without its value or with a value that does not read, a missing book, a missing `-o` of `compile`) is an error of use in every
  command and in the artifact: the cause and the usage of the command go to the standard error and the exit code is 2. Any other
  failure exits with 1. An error that comes from a file (a book, a manifest, an input, an output) starts with the path of the file.
- `--locale` of `sheetrs run` calculates every formula, as `--all` does: the results that a file caches were written in another
  locale.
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
| `manifest` writes the detected manifest; `compile` makes an artifact that runs by itself, taking input from a file or from the standard input and writing to the standard output or a file; with the workbook embedded it writes a whole workbook; the manifest is printed by the artifact. | `manifest_detects_the_formula_as_output_and_the_constants_it_reads_as_inputs`, `an_artifact_compiled_with_a_manifest_file_carries_that_manifest`, `an_artifact_reads_its_inputs_from_a_file_and_prints_its_outputs`, `an_artifact_reads_its_inputs_from_the_standard_input`, `an_artifact_writes_its_outputs_to_a_file`, `an_artifact_with_the_book_writes_the_workbook_with_the_inputs_calculated` and `an_artifact_without_the_book_refuses_to_write_one` in `sheetrs-cli` |
| An artifact compiled without the workbook refuses `--output-book` and says why. | same |
| `compile` prunes with no flag, and `--prune` is refused. | `compile_refuses_the_prune_flag` in `sheetrs-cli` |
| With no `--now` the clock is the local one of the system that runs; `local`, `utc`, an offset and a timestamp or serial date as `--now` give what they say, a timestamp whatever its offset and zone, in `run`. | `run_without_now_reads_the_local_clock_of_the_system`, `now_local_reads_the_local_clock_of_the_system`, `now_utc_reads_the_clock_of_utc_whatever_the_zone_of_the_system`, `now_with_an_offset_reads_the_clock_of_that_offset_whatever_the_zone_of_the_system` and `now_with_a_timestamp_or_a_serial_is_that_moment_whatever_the_zone_of_the_system` in `sheetrs-cli` |
| A timestamp is the serial of the date system of the workbook it is calculated in (1900 or 1904); a serial is taken as the workbook has it. | `a_timestamp_given_to_run_is_a_day_of_the_date_system_of_the_workbook`, `a_serial_given_to_run_is_the_serial_of_the_workbook`, and `a_timestamp_given_to_compile_is_a_day_of_the_date_system_of_the_workbook` in `sheetrs-cli` |
| A compiled workbook keeps the `--now` of its compilation unresolved (a clock is read in each run, a timestamp or serial date fixes the moment) and the payload states it. A payload has no `--now`, `--seed`, `--all` or `--template` of its own. | `a_compiled_local_clock_is_read_in_the_zone_of_each_run`, `a_compiled_utc_clock_is_read_in_utc_in_each_run`, `a_compiled_offset_is_read_with_that_offset_in_each_run`, `a_compiled_timestamp_is_the_moment_of_every_run`, `a_compiled_serial_date_is_the_moment_of_every_run`, `the_manifest_of_a_payload_states_the_now_it_was_compiled_with`, `the_manifest_of_a_payload_compiled_without_now_states_none` and `the_options_that_the_compilation_fixes_are_not_options_of_a_payload` in `sheetrs-cli` |
| A compilation for a WebAssembly triple takes any `--now`, the local clock included. | `compile_for_webassembly_takes_the_local_clock` in `sheetrs-cli` |
| `--local` is not an option, and a `--now` that is none of the forms is refused. | `local_is_not_an_option`, `run_refuses_a_now_that_does_not_read` and `compile_refuses_a_now_that_does_not_read` in `sheetrs-cli` |
| The help names the forms of `--now`. | `help_names_the_forms_of_now` in `sheetrs-cli` |
| `compile` and the runtime of a payload print the macro warning on the standard error (`warning: Macros disabled: Macros are disabled due to the Macro Security settings.`) when a cell that stays after the pruning calls a macro; with no such cell nothing is printed. `run` of a book prints it when any cell of the book calls a macro. | `compile_warns_when_a_cell_that_stays_uses_a_macro`, `compile_does_not_warn_when_no_cell_uses_a_macro`, `run_of_a_book_warns_when_a_cell_uses_a_macro`, `run_of_a_book_does_not_warn_when_no_cell_uses_a_macro` and `the_runtime_of_a_payload_warns_when_a_cell_uses_a_macro` in `sheetrs-cli` |
| `--now` takes an offset such as `-05:00`, and any option takes a value that starts with a hyphen. | `now_takes_an_offset_that_starts_with_a_hyphen_in_every_command_that_has_it` and `a_value_that_starts_with_a_hyphen_is_the_value_of_the_option_before_it` in `sheetrs-cli` |
| The runtime of a target is the one in `$SHEETRS_RUNTIME_DIR/<triple>/` (or `runtimes/<triple>/` next to `sheetrs`); a target without one says where to put it, and `compile` has no `--runtime`. | `the_runtime_of_a_target_is_the_one_in_the_directory_of_runtimes_of_that_triple`, `a_target_without_a_runtime_says_where_to_put_it` and `compile_has_no_runtime_option` in `sheetrs-cli` |
| An artifact takes `-ovalue` and `-o=value`, and an error of use names the argument as it was written. | `an_artifact_takes_the_short_options_with_their_value_attached` and `an_artifact_names_the_argument_it_refuses_as_it_was_written` in `sheetrs-cli` |
| An option that takes a value also takes it after an equals sign, in `run` and in an artifact. | `an_option_of_run_takes_its_value_after_an_equals_sign` and `an_option_of_an_artifact_takes_its_value_after_an_equals_sign` in `sheetrs-cli` |
| A run with `--locale` calculates every formula. | `run_with_a_locale_calculates_every_formula` in `sheetrs-cli` |
| `--max-cells` sets the most cells that one array formula, spill or table may hold in that run, raising or lowering the default, up to 134217728 on a native target; a larger number is an error of use. A compiled artifact does not keep it: it takes the option in each run, and one for `wasm32` cannot go past the default. The arrays that `SEQUENCE`, `MUNIT`, `RANDARRAY` and `EXPAND` build have a limit of their own (see [values](../formulas/values.md)). | `max_cells_above_the_ceiling_is_an_error_of_use`, `max_cells_is_the_limit_of_a_command_and_of_an_artifact` in `sheetrs-cli` |
| `--seed` fixes the result of `RAND` in a run, and `--all` calculates the formulas whose cached value the file is trusted for. | `the_same_seed_repeats_the_result_of_rand`, `another_seed_changes_the_result_of_rand`, `the_seed_seven_gives_the_result_of_rand_of_its_sequence` and `all_calculates_the_formulas_whose_cached_value_the_file_is_trusted_for` in `sheetrs-cli` |
| `compile --seed` is the seed of every run of the artifact, `compile --all` calculates when it compiles the formulas whose cached value the file is trusted for without making a run of the artifact calculate more than its inputs change, and a seed that is no number is an error of use. | `a_seed_given_to_compile_is_the_seed_of_every_run_of_the_artifact`, `all_given_to_compile_calculates_the_formulas_whose_cached_value_the_file_is_trusted_for`, `all_given_to_compile_does_not_make_the_artifact_calculate_every_formula` and `compile_refuses_a_seed_that_is_no_number` in `sheetrs-cli` |
| `run` and `compile` take the defined names of the workbook as inputs and outputs of the manifest, and a name the workbook does not define is an error that starts with the path of the manifest. | `run_takes_the_names_that_the_workbook_defines_as_inputs_and_outputs`, `run_takes_the_names_that_an_ods_workbook_defines`, `an_artifact_compiled_with_the_names_of_the_workbook_states_their_references` and `a_name_that_the_workbook_does_not_define_is_an_error_that_names_the_manifest` in `sheetrs-cli` |
| `run` reads a CSV book. | `run_reads_a_csv_book` in `sheetrs-cli` |
| The `--locale` of `run` wins over the `locale` of its manifest. | `the_locale_option_wins_over_the_locale_of_the_manifest_of_a_run` in `sheetrs-cli` |
| `--output-book` of `run` writes the calculated values and the whole workbook, and the data output beside it is the one of the same run; with only the book nothing is printed. | `the_book_that_run_writes_has_the_calculated_values`, `the_book_that_run_writes_is_the_whole_workbook`, `the_data_output_of_a_run_that_writes_a_book_is_the_one_of_the_calculation`, and `run_with_only_an_output_book_prints_no_data` in `sheetrs-cli` |
| The usage that a command shows when its book is missing names its options (`sheetrs run [OPTIONS] <BOOK>`). | `the_usage_of_a_command_without_its_book_shows_its_options` in `sheetrs-cli` |
| `--output-book` takes only the format of the book it comes from (the book of `run`, the embedded one of an artifact): another extension, or one that is no format, is refused with an error that names the file and the format, and no file is written. | `an_output_book_of_another_format_than_the_book_is_refused`, `the_error_of_an_output_book_of_another_format_names_the_file_and_the_format_of_the_book` and `an_artifact_refuses_an_output_book_of_another_format_than_its_book` in `sheetrs-cli` |
| An output that names no place of the book fails and no book is written. | `an_output_that_is_no_place_of_the_book_fails`, `an_output_that_is_no_place_of_the_book_writes_no_book` in `sheetrs-cli` |
| A payload file runs under the runtime with `--payload`. | `payload_file_runs_under_runtime` in `sheetrs-cli` |
| `run` of a book gives the outputs of the detected manifest, taking input from a file or from the standard input and writing to the standard output or a file. | `run_calculates_a_book_with_the_detected_manifest` and `run_reads_the_inputs_from_the_standard_input`, `run_writes_the_outputs_to_a_file` in `sheetrs-cli` |
| `--manifest FILE` of `run` declares the inputs and the outputs, in the order of the manifest. | `a_declared_manifest_gives_the_inputs_and_outputs_of_a_run` in `sheetrs-cli` |
| `run` refuses an artifact and a payload, and the error says that it executes a book, that an artifact runs itself and that a payload runs with `sheetrs-runtime --payload FILE`. | `run_refuses_an_artifact`, `run_refuses_a_payload`, `run_says_that_it_executes_a_book_when_it_refuses_an_artifact_or_a_payload`, `run_says_that_an_artifact_runs_itself_when_it_refuses_an_artifact_or_a_payload` and `run_says_how_the_runtime_runs_a_payload_when_it_refuses_an_artifact_or_a_payload` in `sheetrs-cli` |
| `--template` and `--payload` are not options of `run`. | `the_template_option_of_an_artifact_is_not_an_option_of_run` and `the_payload_option_of_the_runtime_is_not_an_option_of_run` in `sheetrs-cli` |
| A runtime with no payload, an unknown command and a missing book fail, with exit code 2 for the command. | `a_runtime_without_a_payload_fails`, `an_unknown_command_exits_with_a_usage_code` and `compile_of_a_missing_book_fails` in `sheetrs-cli` |
| `--help` and `-h` of a command, and `help <command>`, print the usage of that command alone and exit with 0, with nothing on the standard error. | `the_help_of_a_command_is_its_usage_alone`, `the_help_of_a_command_is_not_an_error`, `help_followed_by_a_command_gives_the_usage_of_that_command` and `the_help_of_an_artifact_is_not_an_error` in `sheetrs-cli` |
| An option that does not exist, an option without its value and a missing book are errors of use with exit code 2 in `manifest`, `compile`, `run` and the artifact, and the error shows the usage of its command alone; a failure that is not of use keeps exit code 1. | `an_option_that_does_not_exist_is_an_error_of_use_with_exit_code_two`, `a_missing_book_is_an_error_of_use_with_exit_code_two`, `a_value_of_lint_that_does_not_read_is_an_error_of_use_that_names_the_option`, `an_option_without_its_value_is_an_error_of_use_with_exit_code_two`, `an_error_of_use_shows_the_usage_of_its_command_alone`, `the_runtime_takes_an_option_that_does_not_exist_as_an_error_of_use` and `a_failure_that_is_not_of_use_keeps_exit_code_one` in `sheetrs-cli` |
| The error of a book, a manifest, an input or an output file that cannot be read or created names the file. | `a_book_that_does_not_exist_is_named_by_the_error`, `a_manifest_that_does_not_exist_is_named_by_the_error`, `an_input_file_that_does_not_exist_is_named_by_the_error` and `an_output_file_that_cannot_be_created_is_named_by_the_error` in `sheetrs-cli` |
| With `LC_ALL`, `LC_NUMERIC` and `LANG` set to `es_CO.UTF-8`, `run` of a book and an artifact calculate `1.5&""` as `1.5`; a book with `--locale es-CO` as `1,5`, and an artifact refuses the option; an ODS book that says `es-CO` also gives `1.5`; `compile --locale es-CO` fixes `1,5` in the artifact. | `a_run_without_a_locale_option_calculates_in_en_us_whatever_the_environment`, `the_locale_option_sets_the_locale_of_a_run`, `the_language_that_an_ods_book_names_is_not_the_locale_of_a_run`, `the_locale_option_sets_the_locale_of_a_run_of_an_ods_book`, `an_artifact_compiled_without_a_locale_calculates_in_en_us_whatever_the_environment` and `a_locale_given_to_compile_is_fixed_in_the_artifact` in `sheetrs-cli` |
| `lint` prints the report as text, JSON or SARIF, with exit code 1 when it finds something and 0 when the selected rules and severities find nothing. | `a_lint_with_findings_exits_with_one`, `the_text_report_lists_a_finding_under_its_sheet`, `the_text_report_lists_a_finding_under_its_rule`, `the_json_report_gives_the_severity_of_a_finding`, `the_json_report_gives_the_scope_of_a_finding`, `the_json_report_gives_the_place_of_a_finding`, `the_sarif_report_is_of_the_version_2_1_0`, `the_sarif_report_names_the_file`, `a_selection_without_findings_exits_with_zero` and `the_selection_and_the_severity_narrow_the_findings` in `sheetrs-cli` |
| `lint` reads `sheetrs-lint.toml` from the current directory, or the file of `--config`, and `--select` takes the place of its selection and ignores; an ODS book is read as an XLSX one is. | `the_settings_come_from_the_config_of_the_current_directory`, `the_settings_come_from_the_file_that_config_names` and `the_flags_win_over_the_config` in `sheetrs-cli` |
| `lint --now` fixes the moment that the age of a workbook is measured to, with the grammar of `run --now`; without it the moment is the local time. | `a_workbook_is_old_when_now_is_beyond_the_age_limit`, `a_workbook_is_not_old_when_now_is_within_the_age_limit`, `the_moment_of_a_lint_is_the_local_clock_without_now`, `now_utc_is_the_utc_clock_of_a_lint`, `now_with_a_serial_is_that_serial_of_a_lint` and `now_with_a_timestamp_is_that_timestamp_of_a_lint` in `sheetrs-cli` |
| A file of settings with an unknown key, a selector that names no rule, a format or severity that does not exist, a `--now` moment that does not read, a second book, a missing book or a missing file of settings are errors of use, with exit code 2. | `a_config_with_an_unknown_parameter_is_an_error_of_use`, `a_selection_that_names_no_rule_is_an_error_of_use`, `an_unknown_format_is_an_error_of_use`, `an_unknown_severity_is_an_error_of_use`, `a_now_that_is_no_moment_is_an_error_of_use`, `a_missing_book_is_an_error_of_use`, `a_lint_without_a_book_is_an_error_of_use`, `a_lint_of_two_books_is_an_error_of_use` and `a_missing_config_is_an_error_of_use` in `sheetrs-cli` |
