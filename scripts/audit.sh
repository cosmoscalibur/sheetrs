#!/usr/bin/env bash
# Checks Cargo.lock against the RustSec advisory database, in the container of the project. `cargo-audit` is a
# development tool: the first run installs it into the cargo cache of the container (~/.cache/sheetrs-ci/cargo),
# and nothing is installed on the machine nor added to the dependencies of the workspace. The advisory
# database is fetched at each run, so the check needs network.
#   scripts/audit.sh              the advisories of Cargo.lock
#   scripts/audit.sh --deny warnings   also fails on unmaintained or yanked crates
set -euo pipefail

cd "$(dirname "$0")/.."
version=0.23.0
exec scripts/run.sh bash -euc '
  export PATH="$CARGO_HOME/bin:$PATH"
  if ! command -v cargo-audit >/dev/null || [ "$(cargo-audit --version | cut -d" " -f2)" != "$1" ]; then
    cargo install --locked --version "$1" cargo-audit
  fi
  shift
  cargo audit "$@"
' audit "$version" "$@"
