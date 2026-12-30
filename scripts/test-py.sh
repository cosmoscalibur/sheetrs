#!/usr/bin/env bash
# Builds the Python extension and runs its tests; runs inside the container of the project
# (scripts/run.sh scripts/test-py.sh).
set -euo pipefail

cd "$(dirname "$0")/.."
cargo build --locked -p sheetrs-py
module="$(mktemp -d)"
trap 'rm -r "$module"' EXIT
cp "${CARGO_TARGET_DIR:-target}/debug/libsheetrs.so" "$module/sheetrs.abi3.so"
PYTHONPATH="$module" PYTHONDONTWRITEBYTECODE=1 python3 -m unittest discover -s crates/sheetrs-py/tests
