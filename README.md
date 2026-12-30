# sheetrs (next/0.5)

A headless spreadsheet engine in Rust, written clean-room with respect to
LibreOffice Calc 26.8. The target is that, for an input workbook and a set of
operations, the output workbook (values, errors and structure) matches the one
LibreOffice produces. Fidelity is measured end to end; the intermediate state
is free to differ.

## Workspace

| Crate | Purpose |
| --- | --- |
| `sheetrs-core` | Core types: cell coordinates with A1 and R1C1 views, and the workbook model |
| `sheetrs-io` | Lexical rules shared by the format readers |
| `sheetrs-xlsx` | Streaming XLSX reader |
| `sheetrs-ods` | Streaming ODS reader |
| `sheetrs-csv` | Reader and writer of delimited text files |
| `sheetrs-lint` | The rules of the linter, which read the workbook as the model holds it, their settings and the formats of the report |
| `sheetrs-compile` | Compiler of a workbook: manifest of inputs and outputs, pruning, compiled form and its execution |
| `sheetrs-cli` | `sheetrs` (manifest, compile, run, lint) and `sheetrs-runtime`, the program that a compiled artifact is made of |
| `sheetrs-book` | A workbook as bytes, for the bindings: the format of the content, saving, and the values of a range |
| `sheetrs-py` | Python binding (experimental, see below) |
| `sheetrs-wasm` | JavaScript binding for the browser (experimental, see below) |
| `sheetrs-testkit` | Differential test harness that runs cases against LibreOffice as the oracle |

## Python

The module `sheetrs` is experimental and has no stable API; it is built for Linux only. Operations wait on the
`Book`, in the order of the calls, until `apply`, `save` or `to_bytes` runs them. An address names its sheet
or is a defined name, and a workbook is written in the format it was opened from.

```python
import sheetrs

book = sheetrs.Book("model.xlsx")
book.delete_rows("Data!3:10").select("Report!B:D").to_values()
book.save("clean.xlsx")
book.values("Report!A1:C5")
```

## JavaScript

`crates/sheetrs-wasm` is experimental and has no stable API. It builds for `wasm32-unknown-unknown` with
[`wasm-bindgen`](https://wasm-bindgen.github.io/wasm-bindgen/), and gives a `Book` with the operations of the Python one: a file is opened
and written as bytes (`toBytes`), and whoever runs the operations gives the moment, in milliseconds as `Date.now()` does, since
the engine reads no clock in a browser. A search is built with `new Search(text)` and one call per option.

```js
const book = new Book(bytes);
book.select("Report!B:D").toValues();
const written = book.deleteRows("Data!3:10").toBytes(Date.now());
```

## Development

Requires Rust 1.101 or newer, and Docker for the local checks. See [CONTRIBUTING.md](CONTRIBUTING.md) for the
branching and lint rules and [docs/clean-room.md](docs/clean-room.md) for the
clean-room rules, and [docs/specs](docs/specs/README.md) for the behaviour reproduced from
the oracle.

```bash
scripts/ci-local.sh
```

The exponential, logarithmic, power, trigonometric and hyperbolic functions of the formulas are calculated by the
[`libm`](https://crates.io/crates/libm) crate (pure Rust, MIT, pinned to an exact version) through the `fmath` module of
`sheetrs-formula`, so that a result has the same bits on every platform. `clippy.toml` forbids the platform versions
(`f64::powf`, `f64::ln`, ...) everywhere else. The differences against the oracle that `libm` causes are in
[docs/numeric-exceptions.md](docs/numeric-exceptions.md).

The clock of `TODAY` and `NOW` is local time unless another moment is asked for (`Clock::Utc`, `Clock::Offset`, `Clock::Fixed`;
`--now` of the command line and `now` of the manifest). Local time is read from the zone of the system by
[`jiff`](https://crates.io/crates/jiff) (Unlicense or MIT, locked in `Cargo.lock` at a version at least two weeks old), which
takes `TZ` and the zone database of the system (`/usr/share/zoneinfo` on Linux and macOS, so the package of the zone
database, `tzdata`, has to be installed where a workbook that reads the local clock runs). On Windows it takes `TZ` and the
settings of Windows, and reads the zone database that the build carries
([`jiff-tzdb`](https://crates.io/crates/jiff-tzdb), Unlicense or MIT). A machine with no zone configured gives UTC. A WebAssembly runtime has no zone to read: the engine does not link the zone features
there, and the local clock reads UTC with a warning in the report of the calculation (see [WebAssembly](docs/specs/compile/wasm.md)). `jiff` is also the
only time library of the compiler, which reads `now` with it on every target (its `std` feature alone on WebAssembly).
Linking it costs 204 674 bytes (3.5 %) in the release `sheetrs-runtime.wasm` and 204 657 (2.8 %) in `sheetrs.wasm`.

The command line of `sheetrs` is read with [`clap`](https://crates.io/crates/clap) (MIT or Apache-2.0) with its default features off.

## License

MIT, see [LICENSE](LICENSE).
