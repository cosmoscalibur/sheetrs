#!/usr/bin/env bash
# Measures the production flow of sheetrs against the same flow through UNO on the private books
# of production, one measurement at a time, inside the container of the project:
#   scripts/bench-production.sh measure <round> [seed] [count]   the two books of dump and `count` (default 7) books of
#                                                                 "motor usuario" picked with `seed` (default 7)
#   scripts/bench-production.sh compare <round>                  dumps the two outputs of each book and compares them
#   scripts/bench-production.sh clean <round>                    removes the copies and outputs of the round
# Everything lands in ~/.cache/sheetrs-work/m7/<round>; only counts, times and memory are written
# there, apart from the copies of the books and their outputs, which `clean` removes. The books
# are copied first because the office opens a book of a read-only mount read-only, and then the
# operations that hide rows and convert formulas do nothing. Each book runs sheetrs twice (the
# outputs must be identical) and UNO once.
set -euo pipefail

cd "$(dirname "$0")/.."
mode="${1:?usage: $0 measure|compare|clean <round> [seed] [count]}"
round="${2:?round name}"
seed="${3:-7}"
count="${4:-7}"
work="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work/m7/$round"
bench=/cache/target/release/examples/bench_production
oracle=/work/crates/sheetrs-testkit/oracle
mkdir -p "$work"

inside() { scripts/run.sh "$@" 2> >(grep -v 'gcloud\|^$\|DEPRECATED\|buildx\|docs.docker\|Install the\|Please run\|obtain new\|If you have\|config set\|time=\|auth login\|ACCOUNT\|^to select' >&2); }

case "$mode" in
  measure)
    scripts/run.sh cargo build --release --locked -p sheetrs-ops --example bench_production >/dev/null 2>&1
    inside python3 - "$seed" "$count" >"$work/books.tsv" <<'PY'
import random, sys
from pathlib import Path
seed, count = int(sys.argv[1]), int(sys.argv[2])
dump = sorted(Path("/books/dump").glob("*.xlsx"))
users = sorted(Path("/books/motor usuario").glob("*.xlsx"))
for path in dump:
    print(f"{path.name[:6]}\t{path}")
random.seed(seed)
for index in sorted(random.sample(range(len(users)), count)):
    print(f"usuario {index + 1}\t{users[index]}")
PY
    : >"$work/results.tsv"
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      inside cp "$path" "$work/$slug.xlsx"
      for run in 1 2; do
        inside env FIXED_NOW=46000.5 PLAN_JSON="$work/$slug.plan.json" "$bench" "$work/$slug.xlsx" "$work/$slug.sheetrs$run.xlsx" \
          2>&1 | sed "s/^/$label\tsheetrs\t$run\t/" >>"$work/results.tsv" || echo "$label	sheetrs	$run	status	failed" >>"$work/results.tsv"
      done
      if [ -e "$work/$slug.plan.json" ]; then
        inside python3 "$oracle/production_uno.py" "$work/$slug.xlsx" "$work/$slug.uno.xlsx" "$work/$slug.plan.json" \
          2>&1 | sed "s/^/$label\tuno\t1\t/" >>"$work/results.tsv" || true
      fi
      cmp -s "$work/$slug.sheetrs1.xlsx" "$work/$slug.sheetrs2.xlsx" \
        && echo "$label	sheetrs	-	deterministic	yes" >>"$work/results.tsv" \
        || echo "$label	sheetrs	-	deterministic	no" >>"$work/results.tsv"
      echo "done $label" >&2
    done 3<"$work/books.tsv"
    ;;
  compare)
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      [ -s "$work/$slug.uno.xlsx" ] && [ -s "$work/$slug.sheetrs1.xlsx" ] || continue
      inside python3 "$oracle/dump_result.py" "$work/$slug.uno.xlsx" "$work/$slug.uno.tsv"
      inside python3 "$oracle/dump_result.py" "$work/$slug.sheetrs1.xlsx" "$work/$slug.sheetrs.tsv"
      echo "== $label" >>"$work/compare.txt"
      inside python3 "$oracle/compare_results.py" "$work/$slug.uno.tsv" "$work/$slug.sheetrs.tsv" >>"$work/compare.txt"
      rm -f "$work/$slug.uno.tsv" "$work/$slug.sheetrs.tsv"
    done 3<"$work/books.tsv"
    ;;
  clean)
    rm -f "$work"/*.xlsx "$work"/*.tsv.tmp
    ;;
  *)
    echo "unknown mode $mode" >&2
    exit 2
    ;;
esac
