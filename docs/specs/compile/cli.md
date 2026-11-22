# Command line

`sheetrs-cli` has two programs. `sheetrs` inspects, compiles and runs; `sheetrs-runtime` is the program that an artifact is
made of, and the artifact does what the runtime does with the payload that follows its code.

```text
sheetrs inspect <book> [-o manifest.json]
sheetrs compile <book> -o <artifact> [--manifest m.json] [--prune] [--embed-book] [--now SERIAL]
                [--target <triple>] [--runtime <path>] [--payload-only]
sheetrs run <artifact|payload|book> [run options]

<artifact> [--input FILE|-] [--output FILE|-] [--output-book FILE.xlsx|.ods|.csv] [--now SERIAL]
           [--utc-offset MINUTES] [--seed N] [--locale TAG] [--manifest] [--template] [--from-book] [--report]
           [--payload FILE]
```

- A book is an XLSX, ODS or CSV file, chosen by its extension.
- `inspect` writes the manifest that the compiler detects. `compile` takes a manifest with `--manifest` and prunes with it;
  without one it detects and keeps every cell, and `--prune` prunes with the detected one. `--now` is the moment at which the
  workbook is calculated when it is compiled (the system clock when it is not given).
- The runtime of the artifact is `--runtime`, else `$SHEETRS_RUNTIME_DIR/<triple>/sheetrs-runtime[.exe|.wasm]` for
  `--target <triple>`, else `sheetrs-runtime` next to `sheetrs`. A target without a runtime is an error that says how to
  build one (`cargo build --release -p sheetrs-cli --bin sheetrs-runtime --target <triple>`). `sheetrs` does not call
  `cargo`. A runtime that starts with `\0asm` is a WebAssembly module and gets the payload as a custom section.
- `--payload-only` writes the payload alone, which a runtime takes with `--payload`.
- `sheetrs run` runs an artifact or a payload as the runtime does; given a book it compiles it in memory (detecting inputs and
  outputs) with the book embedded and runs that.
- The input comes from `--input` (a file, or `-` for the standard input), the output goes to `--output` (a file, or `-` or
  nothing for the standard output); when only `--output-book` is given the data output is not written.

## Observations

| Behaviour | Test |
| --- | --- |
| `inspect` writes the detected manifest; `compile` makes an artifact that runs by itself, taking input from a file or from the standard input and writing to the standard output or a file; with the workbook embedded it writes a whole workbook; the manifest and the values of the inputs are printed by the artifact; `run` compiles a book in memory. | `inspect_compile_run_artifact` in `sheetrs-cli` |
| An artifact compiled without the workbook refuses `--output-book` and says why. | same |
| A payload file runs under the runtime with `--payload`. | `payload_file_runs_under_runtime` in `sheetrs-cli` |
| A runtime with no payload, an unknown command and a missing book fail, with exit code 2 for the command. | `no_payload_bad_arguments_fail` in `sheetrs-cli` |
