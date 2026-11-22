#!/usr/bin/env bash
# Runs the CI checks, and the oracle tests that need LibreOffice, in the Linux container of the
# project (scripts/run.sh), which the agents share. Windows and macOS: scripts/ci-vm.sh; WASM is compiled, not run.
set -euo pipefail

cd "$(dirname "$0")/.."
source scripts/guard.sh
one_heavy_job

exec scripts/run.sh bash -euxc '
  cargo fmt --all --check
  cargo clippy --locked --workspace --all-targets -- -D warnings
  cargo test --locked --workspace
  cargo test --locked --workspace -- --ignored --test-threads=1
  cargo check --locked --workspace --target x86_64-pc-windows-msvc
  cargo check --locked --workspace --target aarch64-apple-darwin
  cargo check --locked --workspace --exclude sheetrs-testkit --target wasm32-unknown-unknown
'
