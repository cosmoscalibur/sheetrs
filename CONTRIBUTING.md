# Contributing

## Branching

`next/0.5` is the integration branch of the 0.5 series and the base of all work
on it. New versions of the series are developed against that branch until the
series is promoted to stable.

## Lints

`clippy::all` and `clippy::pedantic` are `deny` for the whole workspace and
`unsafe_code` is `forbid`. A lint suppression (an `allow` attribute or a
configuration that disables a rule) needs prior approval from the maintainer.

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
- The tests of `sheetrs-cli` that start processes do not run there (`cfg(not(target_family = "wasm"))`); the one that runs the
  runtime built for this target under Wasmtime (`wasm_matches_native`) is an oracle-step test and builds that runtime itself.
  Running an artifact needs `-W max-wasm-stack=268435456` besides the flags above (see
  [WebAssembly](docs/specs/compile/wasm.md)).
- The browser target, `wasm32-unknown-unknown`, is only compiled (`cargo check`), since running it needs a JavaScript host.

### Windows and macOS

The cross-compilation above only compiles. `scripts/ci-vm.sh` runs the steps of the GitHub job (format, clippy, tests) on the
real operating system, in a virtual machine of [Dockur](https://github.com/dockur) that runs under KVM in Docker. It needs
Docker and an accessible `/dev/kvm`. It is slow, so `scripts/ci-local.sh` does not start it.

```bash
scripts/ci-vm.sh windows   # copies the tree, runs the CI, exits with its exit code
scripts/ci-vm.sh macos     # starts the macOS machine; once it answers on SSH, copies the tree and runs the CI
scripts/ci-vm.sh status    # state and disk usage of the machines
scripts/ci-vm.sh stop      # shuts the machines down; the disks stay
scripts/ci-vm.sh clean     # deletes the machines and their disks
```

- `windows` uses Windows Server 2025 (evaluation edition, downloaded by Dockur from Microsoft), the system of `windows-latest`.
  The first run installs Windows, OpenSSH, the MSVC Build Tools and Rust 1.99 (about 30 minutes in the run that was measured,
  with the download included); later runs start the stored machine and take the time of the build. It uses 3 GB of RAM and 2 cores inside its 4 GiB container (`SHEETRS_VM_RAM`,
  `SHEETRS_VM_CORES`) and a disk of at most 64 GB that grows as it is used: 23 GB after the first complete run.
- The tree is never shared with the machine. The script sends the files that Git would include (tracked and untracked, not
  ignored) as an archive over SSH to `C:\sheetrs\src`; build output goes to `C:\sheetrs\target`.
- Everything lives in `~/.cache/sheetrs-vm` (`SHEETRS_VM_HOME`). Ports are published on `127.0.0.1` only: `8006` shows the
  screen of the machine in a browser and `2222` is its SSH. Authentication is by a key that the script generates in that
  directory.
- `macos` starts `dockurr/macos` (macOS 15 Sequoia) with 3 GB of RAM for the guest and 2 cores inside the 4 GB, 2 CPU limit of the
  container; the image refuses less than 4 GB, so the script sets `RAM_MINIMUM=3G`. The screen is at `http://127.0.0.1:8007`
  (Windows uses `8006`) and SSH is `127.0.0.1:2223`, account `sheetrs`. The machine is Intel (x86_64), while `macos-latest` of
  GitHub is Apple Silicon. Apple limits macOS to Apple hardware.
- The first start downloads the recovery system and boots it (about 12 minutes), and "Reinstall macOS Sequoia" downloads about
  16 GB from Apple and installs it (about 50 minutes, 16 GB of disk afterwards). On the screen: the disk (volume `Untitled`,
  APFS) is already formatted in the stored disk, accept the license agreement, choose that disk, wait for the installation, and
  in Setup Assistant choose a country, "Set up as new"/"Not now" in the transfer, accessibility and sign-in screens, and
  create the account `sheetrs` without Apple Account. The Setup Assistant needs the machine to be responsive: each click takes
  several seconds to show.
- The account password is typed by the maintainer, once, and is not kept in the repository. Then, in Terminal inside the
  machine, type the line that `scripts/ci-vm.sh macos` leaves in `~/.cache/sheetrs-vm/macos/bootstrap-line.txt` (it authorizes
  the SSH key of the machine, turns Remote Login on and lets the account use `sudo` without a password so that the Command
  Line Tools can be installed). From then on `scripts/ci-vm.sh macos` provisions (`scripts/ci-vm/macos-provision.sh`: Command
  Line Tools from the Apple update catalog, Rust 1.99 with clippy and rustfmt, checksum of `rustup-init` verified) and runs the
  three steps of the job (`scripts/ci-vm/macos-ci.sh`) in `~/sheetrs`. That part has not run yet.
- The oracle tests do not run there, since LibreOffice is only in the Linux image.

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

### Settings, locales and volatile functions

The observations of the settings and of the locales are tables in `crates/sheetrs-testkit/data` that the oracle
made and the tests read, so they run without it:

```bash
scripts/oracle-run.sh observe_config.py   <data> <inputs> <variants> <output>   # settings of the document
scripts/oracle-run.sh observe_iteration.py <cases> <output>                      # circular formulas
scripts/oracle-run.sh observe_settings.py <cases> <output>                       # what a file says
scripts/oracle-run.sh observe_locale.py   <tag> <data> <inputs> <output>         # a system locale of the office
scripts/oracle-run.sh dump_locale.py <output.json> <tag>...                       # what the office knows of a locale
scripts/run.sh python3 crates/sheetrs-testkit/oracle/gen_locale_data.py crates/sheetrs-core/data/locales.json crates/sheetrs-core/src/locale_data.rs
scripts/run.sh python3 crates/sheetrs-testkit/oracle/gen_collation_data.py crates/sheetrs-formula/src/collation_data.rs
```

`locale_data.rs` and `collation_data.rs` are written by those two generators; a locale is added by dumping
it and running the first. The behaviour is in [settings](docs/specs/model/settings.md),
[localization](docs/specs/model/l10n.md) and [volatile functions](docs/specs/model/volatile.md).

## GitHub CI

A push does not start CI. It starts only when the head commit message contains
`[ci]`. Pull requests that are not drafts run it as the merge requirement, on
Linux, Windows and macOS, and it can also be started manually.

Open the pull request as a draft and keep it a draft while the work is in
progress: draft pull requests do not run CI. Mark it ready for review only when
the state is final, since that is what starts the merge-requirement run.

Behaviour that is not stated in a public specification follows the rules in
[docs/clean-room.md](docs/clean-room.md).
