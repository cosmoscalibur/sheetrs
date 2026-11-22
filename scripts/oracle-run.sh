#!/usr/bin/env bash
# Runs a script of crates/sheetrs-testkit/oracle in the Linux container of the project:
#   scripts/oracle-run.sh dump_values.py <workbook> <output> [all]
# The files that the arguments name are under ~/.cache/sheetrs-work, which the container mounts at the
# same path.
set -euo pipefail

cd "$(dirname "$0")/.."
script="$1"
shift

exec scripts/run.sh python3 "/work/crates/sheetrs-testkit/oracle/$script" "$@"
