# WebAssembly

The runtime builds for `wasm32-wasip1` (`cargo build --release -p sheetrs-cli --bin sheetrs-runtime --target wasm32-wasip1`),
and the tests of `sheetrs-compile` run on that target under Wasmtime with those of the engine crates
(`scripts/ci-local.sh`). A calculation on a target without threads runs on the stack of the caller.

An artifact for WebAssembly is the runtime module followed by a custom section named `sheetrs.payload` whose body ends with
the payload, its length and the mark `SHRSTRL1` (see [compiled form](compiled-form.md)): `sheetrs compile --target
wasm32-wasip1` makes it, with the module of the runtime in the directory of runtimes of that target, and it is a valid module. The module cannot read its own bytes, so the program looks for its
payload in the files `argv[0]` names, which Wasmtime passes as the path the module was given, and in the file name alone.
A payload kept apart (`--payload`) runs under the runtime module with `--payload`.

```bash
wasmtime run -S inherit-env -W max-memory-size=2147483648 -W max-wasm-stack=268435456 \
  --dir . artifact.wasm --input in.json --output out.json
# or, giving the module by an absolute path, a directory mapped as the working one
wasmtime run -S inherit-env -W max-memory-size=2147483648 -W max-wasm-stack=268435456 \
  --dir /path/to/dir::. /path/to/dir/artifact.wasm --input in.json --output out.json
```

`--dir` gives the guest the directories it reads and writes. `max-wasm-stack` is the stack of the host that WebAssembly may use
(512 KiB by default): the parser and the calculation recurse, and a real workbook overflows the default. The module path
`--dir /path/to/dir` with the same absolute path did not find the module; mapping the directory as `.` does.

## The clock

A WebAssembly runtime has no time zone of the system: `TZ` and the zone files of the host do not reach the guest (measured under
Wasmtime 51 with `TZ=Asia/Kolkata`, with and without `--dir /usr/share/zoneinfo --dir /etc` and `-S inherit-env`, `jiff` with
its zone features gave UTC in all of them), so the engine does not link the zone database there.

The local clock (`local`, the default) on WebAssembly reads UTC, and the `warnings` of the `Report` of the calculation (`sheetrs_calc::Report`, `Program::report`, `Report::warnings` of the compilation)
carry one warning ("the platform has no local time zone: the local clock reads UTC") when `NOW` or `TODAY` read it; the command line
writes it on the standard error as `warning: ...`. `utc`, an offset, a timestamp and a serial date give the same on every platform.
`sheetrs compile --target` of a WebAssembly triple takes any `--now`, and the calculation of the compilation follows the same rule: its warning is in the `Report` of the compilation.
The runtime of `wasm32-unknown-unknown` has no system clock either, so a call of `NOW` or `TODAY` that reads a clock there is the
error `Error::Clock`; a timestamp or a serial date reads none.

The moment of `--now` is read with `jiff` on every target, including WebAssembly, with its `std` feature only (the zone features, `tz-system` and
`tzdb-zoneinfo`, are enabled for the engine on native targets alone).

## Observations

| Behaviour | Test |
| --- | --- |
| The local clock reads UTC on WebAssembly and the report warns once, only when `NOW` or `TODAY` read it; the other clocks give no warning. | `local_clock_reads_utc_on_webassembly` and `local_clock_warns_once_on_webassembly` in `sheetrs-calc` (runs under `scripts/ci-local.sh`) |
| Under the WebAssembly runtime, a payload with the local clock warns on the standard error and runs; the UTC clock, a moment fixed by the compilation, and a workbook that reads no clock give no warning. | `wasm_warns_that_the_local_clock_reads_utc`, `wasm_gives_no_warning_for_a_workbook_compiled_with_the_utc_clock`, `wasm_gives_no_warning_for_a_workbook_compiled_with_a_serial_date` and `wasm_gives_no_warning_for_a_workbook_that_reads_no_clock` in `sheetrs-cli` (needs `wasmtime` and the target) |
| The artifact made of the WebAssembly runtime and the same module with a payload kept apart give, for three sets of inputs, the same bytes of output as the native runtime, for a workbook with numbers, texts, errors, a name, an array formula and volatile functions with the clock and the seed given. | `a_wasm_artifact_gives_the_outputs_the_native_runtime_gives` and `the_wasm_runtime_gives_the_outputs_the_native_runtime_gives_for_a_payload` in `sheetrs-cli` (needs `wasmtime` and the target) |
| The compilation of a workbook that calls `NOW` with the local clock carries the warning in its report on WebAssembly, and gives none where the system has a zone. | `compilation_carries_the_warnings_of_its_calculation` in `sheetrs-compile` (runs under `scripts/ci-local.sh`) |
| The tests of the compiler run compiled for `wasm32-wasip1`. | `scripts/ci-local.sh` |
| The book that the WebAssembly runtime writes with `--output-book` out of the embedded file is, byte by byte, the one that the native runtime writes for the same inputs. | `wasm_writes_the_book_the_native_runtime_writes` in `sheetrs-cli` (needs `wasmtime` and the target) |
| The tests of the book that an artifact writes (XLSX, ODS and delimited text, and the parts of the package that the compiled form leaves out) run compiled for `wasm32-wasip1`. | `book` tests of `sheetrs-compile` under `scripts/ci-local.sh` |
