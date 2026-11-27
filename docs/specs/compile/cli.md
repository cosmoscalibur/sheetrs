# Command line

`sheetrs-cli` has two programs. `sheetrs` writes manifests, compiles and runs; `sheetrs-runtime` is the program that an artifact is
made of, and the artifact does what the runtime does with the payload that follows its code.

```text
sheetrs manifest <book> [-o manifest.json]
sheetrs compile <book> -o <artifact> [--manifest m.json] [--embed-book] [--now SERIAL|TIMESTAMP]
                [--target <triple>] [--runtime <path>] [--payload-only]
sheetrs run <artifact|payload|book> [run options]

<artifact> [--input FILE|-] [--output FILE|-] [--output-book FILE.xlsx|.ods|.csv] [--now SERIAL|TIMESTAMP]
           [--utc-offset MINUTES | --timezone NAME] [--seed N] [--locale TAG] [--manifest] [--template] [--uncompiled] [--report] [--all]
           [--payload FILE]
```

- A book is an XLSX, ODS or CSV file, chosen by its extension.
- `manifest` writes the manifest that the compiler detects. `compile` takes a manifest with `--manifest` and prunes to it;
  without one it detects the inputs and outputs and prunes to those (see [pruning](pruning.md)). `--now` (a serial date or an ISO 8601 timestamp, UTC when it has no offset) is the moment at
  which the workbook is calculated when it is compiled; the system clock in UTC when it is not given. `--embed-book` is the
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
- `--timezone NAME` is the zone of the IANA database (`America/Mexico_City`) whose offset from UTC at the moment of the run is
  the offset of the system clock. It reads the compiled zone file from `$TZDIR` or `/usr/share/zoneinfo`, and the rule at the end of
  the file for the moments after its last transition; WebAssembly and Windows have no such files and refuse it. `--utc-offset` and
  `--timezone` set the same offset and the one given last wins.
- The input comes from `--input` (a file, or `-` for the standard input), the output goes to `--output` (a file, or `-` or
  nothing for the standard output); when only `--output-book` is given the data output is not written.

## Observations

| Behaviour | Test |
| --- | --- |
| `manifest` writes the detected manifest; `compile` makes an artifact that runs by itself, taking input from a file or from the standard input and writing to the standard output or a file; with the workbook embedded it writes a whole workbook; the manifest and the values of the inputs are printed by the artifact; `run` compiles a book in memory. | `manifest_compile_run_artifact` in `sheetrs-cli` |
| An artifact compiled without the workbook refuses `--output-book` and says why. | same |
| `compile` prunes with no flag, and `--prune` is refused. | `compile_prunes_no_prune_flag` in `sheetrs-cli` |
| `run` and `compile` take `--now`, a serial date or an ISO 8601 timestamp with an optional offset, as the moment of the calculation and use the system clock in UTC when it is not given; `run` takes `--utc-offset` for the system clock; a value that does not read is refused, and `compile` has no offset. | `clock_options_parsed` in `sheetrs-cli` |
| `run` takes `--timezone` for the offset of the system clock; a name that is not a zone and a zone that is not in the database are refused. | `clock_options_parsed` in `sheetrs-cli` |
| The offset of a zone follows the rule of summer time of the end of its file in each hemisphere, with the last week of a month and a time of the day after midnight. | `fixed_and_summer_time_rules`, `zones_of_the_system` and `names_and_files_that_are_not_zones` in `sheetrs-cli` |
| `compile`, `run` of a book and the runtime of a payload print the macro warning on the standard error (`warning: Macros disabled: Macros are disabled due to the Macro Security settings.`) when a cell that stays after the pruning calls a macro; with no such cell nothing is printed. | `macro_warning_on_stderr_when_a_cell_uses_a_macro` in `sheetrs-cli` |
| A payload file runs under the runtime with `--payload`. | `payload_file_runs_under_runtime` in `sheetrs-cli` |
| A runtime with no payload, an unknown command and a missing book fail, with exit code 2 for the command. | `no_payload_bad_arguments_fail` in `sheetrs-cli` |
