#!/usr/bin/env bash
# Builds the JavaScript binding and runs its tests in Node. It needs `node` on the PATH and the
# `wasm-bindgen` command line tool of the version of the `wasm-bindgen` crate in Cargo.lock.
# CONTRIBUTING.md says how to run it in the container.
set -euo pipefail

cd "$(dirname "$0")/.."
out=$(mktemp -d)
trap 'rm -r "$out"' EXIT

cargo build --locked --release -p sheetrs-wasm --target wasm32-unknown-unknown
wasm-bindgen --target nodejs --out-dir "$out" \
  "${CARGO_TARGET_DIR:-target}/wasm32-unknown-unknown/release/sheetrs_wasm.wasm"
node crates/sheetrs-wasm/tests/book.cjs "$out/sheetrs_wasm.js"
