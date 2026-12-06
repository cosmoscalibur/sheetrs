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
| `sheetrs-testkit` | Differential test harness that runs cases against LibreOffice as the oracle |

## Development

Requires Rust 1.99 or newer, and Docker for the local checks. See [CONTRIBUTING.md](CONTRIBUTING.md) for the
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

## License

MIT, see [LICENSE](LICENSE).
