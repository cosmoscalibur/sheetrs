# Contributing

## Branching

`next/0.5` is the integration branch of the 0.5 series and the base of all work
on it. New versions of the series are developed against that branch until the
series is promoted to stable.

## Lints

`clippy::all` and `clippy::pedantic` are `deny` for the whole workspace and
`unsafe_code` is `forbid`. A lint suppression (an `allow` attribute or a
configuration that disables a rule) needs prior approval from the maintainer.

### Naming

A function or method that does something is named with the verb that best says the action, and
with the word the office uses for it when the office has one (`uppercase_name`, `is_same_name`,
`find_sheet_position`); a noun names what is an object: a type, a value, a constant, a fixture that
is only data. A noun joins the verb when the verb alone is vague or could collide with another
name later, and a predicate reads as a question (`is_`, `has_`). Two things never share their two
nouns in swapped order (`array_book` and `book_with_array`): that is a collision of meaning, not
only of spelling. A word of jargon, like "fold", is replaced by what the operation does.

### Numbers to integers

`cast_possible_truncation` and its relatives forbid `as` between a float and an
integer. In `sheetrs-formula`, a number from a formula becomes a whole number with
`numbers::whole`, which cuts the decimals exactly and gives
`None` for what does not fit, and an integer becomes a number with
`numbers::float`. A function does not convert through text.

## Checks

One image, `sheetrs-env`, is Ubuntu 24.04 (as the runners of GitHub CI) with the Rust toolchain of CI and LibreOffice 26.8 in the `C.UTF-8`
locale, so that the machine's configuration reaches neither the build nor the oracle. The host
needs Docker. `scripts/ci-local.sh` builds the image (`ci/image` names it; the layers are cached) and runs in it, in the Linux container that the agents share (`scripts/run.sh`, at most three containers at a time, each with 4 GiB and 2 CPUs), with the
working tree mounted writable and build output and caches under `~/.cache/sheetrs-ci`:

```bash
scripts/ci-local.sh
```

It runs format, clippy and tests on Linux, then the oracle tests (every test marked `#[ignore]`,
which is reserved for the ones that need LibreOffice), compiles the workspace for the `x86_64-pc-windows-msvc` and
`aarch64-apple-darwin` targets, and runs the tests of the engine crates on WebAssembly (below). GitHub CI does not run the oracle tests.

### WebAssembly

The tests of the engine crates (`sheetrs-core`, `-formula`, `-calc`, `-io`, `-csv`, `-xlsx`, `-ods`, `-ops`, `-compile` and `-cli`; not
`sheetrs-testkit`, which starts processes and LibreOffice) also run compiled for `wasm32-wasip1`, under
[Wasmtime](https://github.com/bytecodealliance/wasmtime), which the image installs at a fixed version and checksum. The
tests that need LibreOffice are `#[ignore]` and stay on Linux. `scripts/ci-local.sh` runs the equivalent of:

```bash
scripts/run.sh env CARGO_TARGET_WASM32_WASIP1_RUNNER='wasmtime run -S inherit-env -W max-memory-size=2147483648 --dir /work --dir /tmp' \
  cargo test --locked --target wasm32-wasip1 -p sheetrs-core -p sheetrs-formula -p sheetrs-calc -p sheetrs-io \
  -p sheetrs-csv -p sheetrs-xlsx -p sheetrs-ods -p sheetrs-ops -p sheetrs-compile -p sheetrs-cli
```

The runner gives the guest the tree and `/tmp` (the tests read `CARGO_MANIFEST_DIR` paths), the environment of the
container (so the locale is the `C.UTF-8` of the image) and at most 2 GiB of memory. A panic aborts the test binary on this
target, so one failing test hides the ones after it in its file.

- A target without threads does not start them: the calculation runs on the stack of the caller, which
  `.cargo/config.toml` sets to 256 MiB for this target, and a worksheet is read in order whatever the number of workers.
  The longest chain of formulas that read each other is shorter there (see
  [recalculation](docs/specs/formulas/recalculation.md)).
- The tests of `sheetrs-cli` that start processes do not run there (`cfg(not(target_family = "wasm"))`); the three that run the
  runtime built for this target under Wasmtime (`tests/wasm.rs`, compared with the native runtime as the reference) are
  `#[ignore]` and build that runtime themselves: `scripts/run.sh cargo test --locked -p sheetrs-cli --test wasm -- --ignored`.
  Running an artifact needs `-W max-wasm-stack=268435456` besides the flags above (see
  [WebAssembly](docs/specs/compile/wasm.md)).
- The browser target, `wasm32-unknown-unknown`, is only compiled (`cargo check`), since running it needs a JavaScript host.
- The local clock reads UTC on these targets, whatever `TZ` and the files of the host say: the engine does not link the zone
  features of `jiff` there and the calculation warns (see [WebAssembly](docs/specs/compile/wasm.md)). The tests of the local clock
  start a process with `TZ` set, so they run on native targets only and need a zone database: the one of the system (`tzdata`,
  which the image has), and on Windows the one that the build carries.

### Windows

The cross-compilation above only compiles. `scripts/ci-vm.sh` runs the steps of the GitHub job (format, clippy, tests) on the
real operating system, in a virtual machine of [Dockur](https://github.com/dockur) that runs under KVM in Docker. It needs
Docker and an accessible `/dev/kvm`. It is slow, so `scripts/ci-local.sh` does not start it.

```bash
scripts/ci-vm.sh windows   # copies the tree, runs the CI, exits with its exit code
SHEETRS_BENCH_BOOK=<xlsx> SHEETRS_BENCH_INPUTS=<json> scripts/ci-vm.sh bench-windows   # times the compiler on a synthetic book
scripts/ci-vm.sh status    # state and disk usage of the machines
scripts/ci-vm.sh stop      # shuts the machines down; the disks stay
scripts/ci-vm.sh clean     # deletes the machines and their disks
```

- `windows` uses Windows Server 2025 (evaluation edition, downloaded by Dockur from Microsoft), the system of `windows-latest`.
  The first run installs Windows, OpenSSH, the MSVC Build Tools and Rust 1.101 (about 30 minutes in the run that was measured,
  with the download included); later runs start the stored machine and take the time of the build. It uses 3 GB of RAM and 2 cores inside its 4 GiB container (`SHEETRS_VM_RAM`,
  `SHEETRS_VM_CORES`) and a disk of at most 64 GB that grows as it is used: 23 GB after the first complete run.
- The tree is never shared with the machine. The script sends the files that Git would include (tracked and untracked, not
  ignored) as an archive over SSH to `C:\sheetrs\src`; build output goes to `C:\sheetrs\target`.
- Everything lives in `~/.cache/sheetrs-vm` (`SHEETRS_VM_HOME`). Ports are published on `127.0.0.1` only: `8006` shows the
  screen of the machine in a browser and `2222` is its SSH. Authentication is by a key that the script generates in that
  directory.
- macOS has no machine: Apple does not support macOS on emulated x86_64 hardware. Its local criterion is `cargo check` for
  `aarch64-apple-darwin` (in `scripts/ci-local.sh`); its tests do not run.

## Python binding

`crates/sheetrs-py` builds the extension with [`pyo3`](https://pyo3.rs) for the stable ABI of CPython 3.10. Its tests
use `unittest` and cover what the binding adds (types, errors, open and save); the behaviour of the operations is tested
in the Rust crates.

```bash
scripts/run.sh scripts/test-py.sh
```

The CI of GitHub, the Windows virtual machine and the browser check leave it out.

## JavaScript binding

`crates/sheetrs-wasm` holds only the conversion to JavaScript: what a binding does with a workbook is in
`sheetrs-book`, where its tests are.

```bash
scripts/run.sh cargo build --release -p sheetrs-wasm --target wasm32-unknown-unknown
```

The `JavaScript` glue is what the `wasm-bindgen` command line tool makes of that file, in the version of the
`wasm-bindgen` crate in `Cargo.lock`. With it and Node in a directory that the container sees, the tests of the
binding run with:

```bash
scripts/run.sh env "PATH=<tools>:/usr/local/bin:/usr/bin:/bin" scripts/test-js.sh
```

`scripts/ci-local.sh` and the CI of GitHub do not run them.

## Compiled workbooks

`sheetrs-compile` turns a workbook into a compiled one and `sheetrs-cli` builds the artifact (see
[docs/specs/compile](docs/specs/compile/README.md)). The private books of production are compiled and compared with the office
by `scripts/bench-compile.sh`, in the container and one measurement at a time; its output holds only counts, times, sizes and
memory:

```bash
scripts/bench-compile.sh measure <round> [seed] [count]   # two books of dump and `count` of "motor usuario"
scripts/bench-compile.sh summary <round>                  # compiled path against the flow of a runtime, per book
scripts/bench-compile.sh clean <round>
```

The same books, and the synthetic book of `scripts/synth-book.py` (`<rows> <output.xlsx>`, no private data, the same bytes on every
machine), are measured native and as WebAssembly under Wasmtime by `scripts/bench-wasm.sh` (`measure <round>`, `summary <round>`; the
files of `BOOK_FILES` are measured too). On Windows the synthetic book is measured by `scripts/ci-vm.sh bench-windows`.

The formula engine is measured on the same books against `calculateAll` of the office by `scripts/bench-formulas.sh`
(`measure <round> [seed] [count]`, `summary <round>`, `clean <round>`); the figures are in
[the profile of the formulas](docs/specs/formulas/profile.md).

## Security advisories

`scripts/audit.sh` checks `Cargo.lock` against the RustSec advisory database with `cargo-audit` (version pinned in
the script). It is a development tool for local validation: the first run installs it into the cargo cache of the
container, and nothing is installed on the machine nor added to the workspace. Run it before merging and after any
change of `Cargo.lock`; `--deny warnings` also fails on yanked and unmaintained crates. A finding is fixed with
`scripts/run.sh cargo update -p <crate>`, which keeps the version requirements of `Cargo.toml`.

## Profiling

`perf`, `cargo flamegraph` and `rustfilt` (versions in `ci/Dockerfile`) are development dependencies
of the project: the image has them, and nothing is installed on the machine. `perf`
needs a capability that the shared container does not have, so `scripts/profile.sh` starts a container
of its own (`sheetrs-profile-*`, counted among the containers of `scripts/guard.sh`):

```bash
scripts/profile.sh <book.xlsx> <label>   # the production flow on a book, sampled at 499 Hz
scripts/profile.sh <book.xlsx> <label> sheetrs-calc:formula_phases   # a program of another crate
scripts/profile.sh --stop                # stops the profiling container
```

It builds `bench_production` with line tables in the target directory `/cache/target/profile` (the
release build that the benchmarks use is not touched) and writes `~/.cache/sheetrs-work/m7/profile/<label>.*`:
`.svg` is the flamegraph (open it in a browser and search for a function), `.txt` lists the functions by
the time spent in themselves, `.children.txt` by the time including what they call, `.callers.txt` adds
who calls them. `.perf.data` stays for `perf script` and `perf report`; it takes tens of megabytes, so
delete it when done.

What the script does about the limits of the container, which matter if `perf` is run by hand:
`-e cpu-clock:u` (a software clock in user space: the machine has `kernel.perf_event_paranoid=2`
and the container no hardware counters), `--call-graph dwarf,8192 --user-callchains` (the standard
library has no frame pointers, and `--user-callchains` is what lets a call graph be recorded with the
kernel excluded) and `rustfilt` over the reports (the `perf` of the image does not demangle the
names that Rust gives by default). Profile one book at a time and do not compare times of a profile with those of
`scripts/bench-production.sh`: sampling and the debug information slow the run.

### Performance changes

A change that makes the file written for a book more than 5 % larger than the accepted size is
rejected, even when it saves time or memory. `scripts/bench-production.sh check` enforces it
together with the budgets of time and memory (see [performance](docs/specs/performance.md)).

## Tests

A test validates logic of the project and the behavior that is expected of it, in every layer (unit tests in `src/`, integration
tests in `tests/`, oracle tests). A test is removed or rewritten when it is:

- a check of design that is not behavior: that a retired parameter, option or field is no longer accepted or invoked (a retired
  design is as absent as anything that never existed), or the value of a constant or the shape or size of a type with nothing
  observable;
- tautological: its expected value is computed by the same function or constant that the implementation uses, it asserts what
  cannot fail, or, when the claim is fidelity to the office, it compares with the code of the project instead of with the
  measured data of `crates/sheetrs-testkit/data` (the oracle);
- a check of what a library of third parties delivers (`jiff`, `fancy-regex`, `libm`, `zip`, `quick-xml`, `serde_json`) and not of the
  logic of the project that wraps it;
- one that passes with and without the behavior it names (for instance, one that needs the machine to be in UTC: a test of a zone
  runs a process with its own `TZ`);
- an `#[ignore]` that does not run and has no live oracle: a tool that asserts nothing is an example, not a test.

A list of inputs held out of a comparison with the oracle (the lists of the table tests, the inputs that are not read again in ODS, the open
calls and steps of the oracle tests) is a list of open defects, with an entry for each input and not for a prefix: a test fails when an entry
of it is calculated as the oracle does (within the tolerance of `numeric_tolerances.tsv`), so that the list leaves only what still differs.
Each list is a data file `<set>_open_defects_<cause>.tsv` of `crates/sheetrs-testkit/data` (`bessel_open_defects_last_places.tsv`,
`formula_open_defects_sheet_run_followed_by_a_column_or_row.tsv`) read with `sheetrs_testkit::defects::rows`: one file for each cause,
named by the behavior that differs (a name such as `known`, `open` or `held out` says nothing about it), with the cause in its first
line, and the cause is documented in the open defects of `docs/specs`. A line that is `#` alone or starts with `# ` is a comment, so a row that starts with it is written with a backslash before the `#`.

A case that the oracle data already covers needs no test of its own. A valuable test that is badly stated is rewritten, and a
behavior left without a test by a removal gets a functional one.

## Oracle tests

Everything runs in the container: the machine only edits code. The oracle tests run through
`scripts/run.sh`, which holds a lock so that two oracle runs do not write the same files, and the
test runner fails with `NotInContainer` outside the container:

```bash
scripts/run.sh cargo test --workspace -- --ignored --test-threads=1
```

`scripts/oracle-run.sh dump_values.py <workbook> <output>` runs the other scripts of
`crates/sheetrs-testkit/oracle` in the same container. The files that a command reads or writes outside the
tree live in `~/.cache/sheetrs-work`, mounted at the same path.

Each reader crate (`sheetrs-xlsx`, `sheetrs-ods`, `sheetrs-csv`) has its own oracle tests in
`tests/oracle.rs`, so the crate says the format. They run one at a time because each starts a
LibreOffice process.

What the oracle read from hand-written files is kept in `crates/sheetrs-testkit/data` so that the tests of the
reader run without it. The tables that a script of `crates/sheetrs-testkit/oracle` makes are read by the
tests of the crate; the table of `namespaced_parts_observations.tsv` is made by the oracle test
`namespaced_parts_data_is_what_the_oracle_reads` of `sheetrs-xlsx`, which fails when the table is not what the oracle
reads and writes it again when `SHEETRS_BLESS` is set (`scripts/run.sh env SHEETRS_BLESS=1 cargo test ...`).

### Settings, locales and volatile functions

The observations of the settings and of the locales are tables in `crates/sheetrs-testkit/data` that the oracle
made and the tests read, so they run without it:

```bash
scripts/oracle-run.sh observe_config.py   <data> <inputs> <variants> <output>   # settings of the document
scripts/oracle-run.sh observe_iteration.py <cases> <output>                      # circular formulas
scripts/oracle-run.sh observe_settings.py <cases> <output>                       # what a file says
scripts/oracle-run.sh observe_spill.py    <cases> <output>                       # dynamic arrays that spill
scripts/oracle-run.sh observe_solver.py > crates/sheetrs-testkit/data/solver_observations.tsv                  # solvers of the office
scripts/oracle-run.sh observe_solver_options.py > crates/sheetrs-testkit/data/solver_options_observations.tsv  # their options
scripts/oracle-run.sh observe_precision.py <cases> <output>                       # precision as shown
scripts/oracle-run.sh observe_labels.py    <cases> <output>                       # names read as labels
scripts/oracle-run.sh observe_external.py <output>                              # references to the cache of an external link
scripts/oracle-run.sh observe_tables.py   <output>                              # structured references of a table part
scripts/oracle-run.sh observe_locale.py   <tag> <data> <inputs> <output>         # a system locale of the office
scripts/oracle-run.sh observe_locales.py <inputs> <output> <tag>...             # the same formulas in many system locales, grouped by result
scripts/oracle-run.sh observe_l10n_office.py <output-dir>                         # the locale of each format against the profile of the office
scripts/oracle-run.sh dump_locale.py <output.json> <tag>[=<lcid>]...              # what the office knows of a locale
scripts/oracle-run.sh observe_collation.py <output.json> <root-tag> <tag>...      # the order of texts of each locale (crates/sheetrs-testkit/data/collation.json)
scripts/oracle-run.sh observe_ideographs.py <output.json> <tag>...                 # the order of the ideographs of each locale
scripts/oracle-run.sh observe_order.py    <words> <output> <ignore|keep> <tag>...  # how a formula orders words, in each locale, without regard to case or telling it
scripts/oracle-run.sh observe_lcid.py     <output>                                # the language identifiers of a format that the office reads
scripts/oracle-run.sh observe_lcid_language.py <queries> <languages-out> <primary-out>  # the identifiers of a language alone, read and written, in XLSX and ODS (crates/sheetrs-testkit/data/lcid_language_queries.txt)
scripts/oracle-run.sh observe_csv_read.py <inputs.json> <output.jsonl>              # how the text filter reads files (crates/sheetrs-testkit/data/csv_read_inputs.json)
scripts/oracle-run.sh observe_xlsx_lexical.py <inputs.json> <output.jsonl>          # how the office reads the text of the cells of a worksheet (crates/sheetrs-testkit/data/xlsx_lexical_inputs.json)
scripts/oracle-run.sh observe_clock.py   <output>                              # the instants that NOW and TODAY give inside one cell, on a created document and on XLSX and ODS loads
scripts/oracle-run.sh observe_workbook.py <output>                              # the names of the sheets of a package, as the office gives them
scripts/run.sh python3 crates/sheetrs-testkit/oracle/gen_locale_data.py crates/sheetrs-core/data/locales.json crates/sheetrs-core/src/locale_data.rs
scripts/run.sh python3 crates/sheetrs-testkit/oracle/gen_collation_data.py <collation.json> <ideographs.json> crates/sheetrs-formula/src/collation_data.rs
scripts/run.sh python3 crates/sheetrs-testkit/oracle/gen_collation_marks_words.py <collation.json> crates/sheetrs-testkit/data/collation_marks_words.txt
```

`locale_data.rs` and `collation_data.rs` are written by those two generators (`collation_data.rs` from the
`collation.json` that `observe_collation.py` wrote, which is kept in the repository; `generated.rs` of
`sheetrs-testkit` fails when either file is not what its generator writes); a locale is added by dumping it and
running the first. `collation_marks_words.txt` is written by `gen_collation_marks_words.py` from the same `collation.json`;
its observations are the ones that `observe_order.py` writes with it for each mode, in `collation_marks_ignore_observations.tsv` and
`collation_marks_keep_observations.tsv`. `lcid_language_queries.txt` lists the languages that `observe_lcid_language.py` asks the office to
write an identifier for: a language that is not in it has no observation, so a language is added to it, and the
script is run again, before the table of locales or `LANGUAGE_ONLY_IDENTIFIERS` names it. The behaviour is in [settings](docs/specs/model/settings.md),
[localization](docs/specs/model/l10n.md) and [volatile functions](docs/specs/formulas/volatile.md).

## GitHub CI

A push does not start CI. It starts only when the head commit message contains
`[ci]`. Pull requests that are not drafts run it as the merge requirement, on
Linux and Windows, and it can also be started manually.

Open the pull request as a draft and keep it a draft while the work is in
progress: draft pull requests do not run CI. Mark it ready for review only when
the state is final, since that is what starts the merge-requirement run.

Behaviour that is not stated in a public specification follows the rules in
[docs/clean-room.md](docs/clean-room.md).
