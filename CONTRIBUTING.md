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
needs Docker. `scripts/ci-local.sh` builds the image (`ci/image` names it; the layers are cached) and runs in it, with the
working tree mounted read-only and build output and caches under `~/.cache/sheetrs-ci`:

```bash
scripts/ci-local.sh
```

It runs format, clippy and tests on Linux, then the oracle tests (every test marked `#[ignore]`,
which is reserved for the ones that need LibreOffice), and compiles the workspace for the `x86_64-pc-windows-msvc` and
`aarch64-apple-darwin` targets. GitHub CI does not run the oracle tests.

### Windows and macOS

The cross-compilation above only compiles. `scripts/ci-vm.sh` runs the steps of the GitHub job (format, clippy, tests) on the
real operating system, in a virtual machine of [Dockur](https://github.com/dockur) that runs under KVM in Docker. It needs
Docker and an accessible `/dev/kvm`. It is slow, so `scripts/ci-local.sh` does not start it.

```bash
scripts/ci-vm.sh windows   # copies the tree, runs the CI, exits with its exit code
scripts/ci-vm.sh macos     # starts the macOS machine; the CI does not run there yet
scripts/ci-vm.sh status    # state and disk usage of the machines
scripts/ci-vm.sh stop      # shuts the machines down; the disks stay
scripts/ci-vm.sh clean     # deletes the machines and their disks
```

- `windows` uses Windows Server 2025 (evaluation edition, downloaded by Dockur from Microsoft), the system of `windows-latest`.
  The first run installs Windows, OpenSSH, the MSVC Build Tools and Rust 1.99 (about 30 minutes in the run that was measured,
  with the download included); later runs start the stored machine and take the time of the build. It uses 8 GB of RAM and 6 cores (`SHEETRS_VM_RAM`,
  `SHEETRS_VM_CORES`) and a disk of at most 64 GB that grows as it is used: 23 GB after the first complete run.
- The tree is never shared with the machine. The script sends the files that Git would include (tracked and untracked, not
  ignored) as an archive over SSH to `C:\sheetrs\src`; build output goes to `C:\sheetrs\target`.
- Everything lives in `~/.cache/sheetrs-vm` (`SHEETRS_VM_HOME`). Ports are published on `127.0.0.1` only: `8006` shows the
  screen of the machine in a browser and `2222` is its SSH. Authentication is by a key that the script generates in that
  directory.
- `macos` starts `dockurr/macos` (macOS 15, about 8 GB of RAM, a disk of at most 48 GB) and exits with code 3. Its installer
  needs the screen of the machine at `http://127.0.0.1:8006` (disk utility, the license agreement of Apple, a local account,
  Remote Login), so the installation and the CI there are not automated. Apple limits macOS to Apple hardware.
- The oracle tests do not run there, since LibreOffice is only in the Linux image.

## Oracle tests

To run them from the machine, with the image built (`scripts/build-image.sh`), each test starts the
oracle in the image:

```bash
cargo test --workspace -- --ignored --test-threads=1
```

`scripts/oracle-run.sh dump_values.py <workbook> <output>` runs the other scripts of
`crates/sheetrs-testkit/oracle` in the same image. `SHEETRS_ORACLE_IMAGE` names another image.

Each reader crate (`sheetrs-xlsx`, `sheetrs-ods`, `sheetrs-csv`) has its own oracle tests in
`tests/oracle.rs`, so the crate says the format. They run one at a time because each starts a
LibreOffice process.

## GitHub CI

A push does not start CI. It starts only when the head commit message contains
`[ci]`. Pull requests that are not drafts run it as the merge requirement, on
Linux, Windows and macOS, and it can also be started manually.

Open the pull request as a draft and keep it a draft while the work is in
progress: draft pull requests do not run CI. Mark it ready for review only when
the state is final, since that is what starts the merge-requirement run.

Behaviour that is not stated in a public specification follows the rules in
[docs/clean-room.md](docs/clean-room.md).
