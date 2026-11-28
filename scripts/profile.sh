#!/usr/bin/env bash
# Samples the production flow with `perf` in the profiling container (the one of `scripts/run.sh` plus the
# capability to sample) and writes what it found to ~/.cache/sheetrs-work/m7/profile/<label>.*:
#   scripts/profile.sh <book.xlsx> <label> [example] [rule]
#                                               the flow of production on a book of /books or of the work directory; `example` is
#                                               the program of crates/sheetrs-ops/examples to sample (`bench_production` by default,
#                                               `bench_lint` for the linter, with `rule` to sample one rule), or
#                                               `<crate>:<example>` for a program of another crate (`sheetrs-calc:formula_phases`)
#   scripts/profile.sh --stop                   stops the profiling container
# `<label>.svg` is the flamegraph, `<label>.txt` the functions by the time spent in themselves and
# `<label>.children.txt` the same including what they call, and `<label>.callers.txt` with their
# callers. The program is built with line tables in a target directory of its own, so the build of
# the release profile that the benchmarks use is not touched. `<label>.perf.data` stays for
# `perf script`; it is the one large file, so delete it when done.
set -euo pipefail

cd "$(dirname "$0")/.."
if [ "${1:-}" = "--stop" ]; then
  exec env SHEETRS_PROFILE=1 scripts/run.sh --stop
fi
book="${1:?usage: $0 <book.xlsx> <label>}"
label="${2:?label}"
work="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work/m7/profile"
mkdir -p "$work"

exec env SHEETRS_PROFILE=1 scripts/run.sh bash -euc '
  book=$1; label=$2; work=$3; example=${4:-bench_production}; rule=${5:-}
  export CARGO_TARGET_DIR=/cache/target/profile
  package=sheetrs-ops
  case $example in *:*) package=${example%%:*}; example=${example#*:} ;; esac
  CARGO_PROFILE_RELEASE_DEBUG=line-tables-only \
    cargo build --release --locked -p "$package" --example "$example" 2>&1 | tail -2
  now=$(python3 -c "import datetime; print((datetime.date.today() - datetime.date(1899, 12, 30)).days + 0.5)")
  cp "$book" "$work/$label.input.xlsx" 2>/dev/null || true
  perf record -e cpu-clock:u -F 499 --call-graph dwarf,8192 --user-callchains -o "$work/$label.perf.data" -- \
    env FIXED_NOW="$now" /cache/target/profile/release/examples/"$example" "$work/$label.input.xlsx" "${rule:-$work/$label.output.xlsx}" \
    2>&1 | tail -8
  perf report -i "$work/$label.perf.data" --no-children --stdio -g none --percent-limit 0.4 2>/dev/null | rustfilt >"$work/$label.txt" || true
  perf report -i "$work/$label.perf.data" --children --stdio -g none --percent-limit 1.5 2>/dev/null | rustfilt >"$work/$label.children.txt" || true
  perf report -i "$work/$label.perf.data" --no-children --stdio -g caller,0.5,callee --percent-limit 2 2>/dev/null | rustfilt >"$work/$label.callers.txt" || true
  flamegraph --perfdata "$work/$label.perf.data" -o "$work/$label.svg" 2>&1 | tail -2
  rm -f "$work/$label.input.xlsx" "$work/$label.output.xlsx"
' profile "$book" "$label" "$work" "${3:-bench_production}" "${4:-}"
