# WebAssembly

The runtime builds for `wasm32-wasip1` (`cargo build --release -p sheetrs-cli --bin sheetrs-runtime --target wasm32-wasip1`),
and the tests of `sheetrs-compile` run on that target under Wasmtime with those of the engine crates
(`scripts/ci-local.sh`). A calculation on a target without threads runs on the stack of the caller.

An artifact for WebAssembly is the runtime module followed by a custom section named `sheetrs.payload` whose body ends with
the payload, its length and the mark `SHRSTRL1` (see [compiled form](compiled-form.md)): `sheetrs compile --runtime
sheetrs-runtime.wasm` makes it, and it is a valid module. The module cannot read its own bytes, so the program looks for its
payload in the files `argv[0]` names, which Wasmtime passes as the path the module was given, and in the file name alone.
A payload kept apart (`--payload-only`) runs under the runtime module with `--payload`.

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
its zone features gave UTC in all of them), so the engine does not link the zone database there and the local clock does not exist. UTC is the clock of
every platform, and the default.

Asking for the local clock on WebAssembly is an error and never a quiet UTC: a calculation that has a formula to calculate with
`Clock::Local` ends with `Error::LocalClock` ("WebAssembly has no local time zone: give the moment or use the UTC clock").
The moment of a calculation is read once per pass, and only when the pass has formulas to calculate, and `Options::all` makes every formula
due: a run with nothing pending (no volatile formula, no changed input) reads no clock and so gives no error, while one with
`--all` and any formula does, whether or not a formula reads `NOW`, because the engine passes the moment to each formula as a
number and cannot tell beforehand which ones read it. A host that needs the local time of its zone gives the moment with `--now`
(or `RunOptions::now`), which reads no clock; it is also what makes a payload compiled on a native target with `--local` run on a
WebAssembly runtime. A payload compiled with the UTC clock (the default) runs there as it runs everywhere. Compiling on
WebAssembly with `--local` records the choice in the payload, and the calculation that the compilation does is one more calculation: without `--now` it is the error as soon as a formula is due.
The runtime of `wasm32-unknown-unknown` has no system clock either, so a run without a moment that has a formula to calculate is
the error `Error::Clock`.

The CLI reads `--now` with `jiff` on every target, including WebAssembly, with its `std` feature only (the zone features, `tz-system` and
`tzdb-zoneinfo`, are enabled for the engine on native targets alone).

## Observations

| Behaviour | Test |
| --- | --- |
| The local clock is an error on WebAssembly where a formula is calculated (stale, or every formula with `Options::all`), and reads nothing where none is. | `local_clock_is_an_error_on_webassembly` and `clock_is_read_only_where_a_formula_is_calculated` in `sheetrs-calc` (runs under `scripts/ci-local.sh`) |
| A payload compiled with the local clock on a native target is an error under the WebAssembly runtime without `--now` and runs with it; one compiled with the UTC clock runs. | `wasm_runs_the_local_clock_only_with_a_moment` in `sheetrs-cli` (needs `wasmtime` and the target) |
| The artifact made of the WebAssembly runtime and the same module with a payload kept apart give, for three sets of inputs, the same bytes of output as the native runtime, for a workbook with numbers, texts, errors, a name, an array formula and volatile functions with the clock and the seed given. | `wasm_matches_native` in `sheetrs-cli` (needs `wasmtime` and the target) |
| The tests of the compiler run compiled for `wasm32-wasip1`. | `scripts/ci-local.sh` |
| The book that the WebAssembly runtime writes with `--output-book` out of the embedded file is, byte by byte, the one that the native runtime writes for the same inputs. | `wasm_writes_the_book_the_native_runtime_writes` in `sheetrs-cli` (needs `wasmtime` and the target) |
| The tests of the book that an artifact writes (XLSX, ODS and delimited text, and the parts of the package that the compiled form leaves out) run compiled for `wasm32-wasip1`. | `book` tests of `sheetrs-compile` under `scripts/ci-local.sh` |
