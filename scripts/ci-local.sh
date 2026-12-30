#!/usr/bin/env bash
# Runs the CI checks, and the oracle tests that need LibreOffice, in the Linux container of the
# project (scripts/run.sh), which the agents share. Windows: scripts/ci-vm.sh.
# WASM: the tests of the engine crates run compiled for wasm32-wasip1 under wasmtime, and the crates also compile for
# wasm32-unknown-unknown (the browser), which has no runner yet.
set -euo pipefail

cd "$(dirname "$0")/.."
source scripts/guard.sh
one_heavy_job

# The tree and /tmp are the only directories the guest sees; the memory of the guest is capped below the 4 GiB of
# the container, and `inherit-env` hands it the C.UTF-8 locale of the image as a host would.
wasm_runner='wasmtime run -S inherit-env -W max-memory-size=2147483648 --dir /work --dir /tmp'
wasm_crates=(-p sheetrs-core -p sheetrs-formula -p sheetrs-calc -p sheetrs-io -p sheetrs-csv -p sheetrs-xlsx -p sheetrs-ods -p sheetrs-ops -p sheetrs-book -p sheetrs-lint -p sheetrs-compile -p sheetrs-cli)

exec scripts/run.sh env CARGO_TARGET_WASM32_WASIP1_RUNNER="$wasm_runner" bash -euxc '
  cargo fmt --all --check
  cargo clippy --locked --workspace --all-targets -- -D warnings
  cargo test --locked --workspace
  cargo test --locked --workspace -- --ignored --test-threads=1
  scripts/test-py.sh
  cargo check --locked --workspace --target x86_64-pc-windows-msvc
  cargo check --locked --workspace --target aarch64-apple-darwin
  cargo clippy --locked "$@" --all-targets --target wasm32-wasip1 -- -D warnings
  cargo test --locked "$@" --target wasm32-wasip1
  cargo check --locked --workspace --exclude sheetrs-testkit --exclude sheetrs-py --target wasm32-unknown-unknown
' ci-local "${wasm_crates[@]}"
