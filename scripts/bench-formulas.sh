#!/usr/bin/env bash
# Measures the formula engine (formula engine) against LibreOffice on the private books of production, one
# measurement at a time, inside the container of the project:
#   scripts/bench-formulas.sh measure <round> [seed] [count]   the books of dump and `count` (default 7) books of
#                                                               "motor usuario" picked with `seed` (default 7), as
#                                                               `scripts/bench-production.sh` picks them
#   scripts/bench-formulas.sh summary <round>                  least time and greatest peak of each phase, per book
#   scripts/bench-formulas.sh clean <round>                    removes the round
# Each book runs `formula_phases` of `sheetrs-calc` (read, parse, print, calculate every formula) three
# times and `calculate_uno.py` (load, `calculateAll` three times in one office) once. Only counts, times
# and memory land in ~/.cache/sheetrs-work/m2/<round>.
set -euo pipefail

cd "$(dirname "$0")/.."
mode="${1:?usage: $0 measure|summary|clean <round> [seed] [count]}"
round="${2:?round name}"
seed="${3:-7}"
count="${4:-7}"
work="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work/m2/$round"
bench=/cache/target/release/examples/formula_phases
mkdir -p "$work"

case "$mode" in
  measure)
    scripts/run.sh cargo build --release --locked -p sheetrs-calc --example formula_phases >/dev/null 2>&1
    scripts/run.sh python3 - "$seed" "$count" >"$work/books.tsv" <<'PY'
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
      for run in 1 2 3; do
        scripts/run.sh "$bench" "$path" 2>&1 | sed "s/^/$label\tsheetrs\t$run\t/" >>"$work/results.tsv" \
          || echo "$label	sheetrs	$run	status	failed" >>"$work/results.tsv"
      done
      scripts/run.sh python3 /work/crates/sheetrs-testkit/oracle/calculate_uno.py "$path" 3 \
        2>&1 | sed "s/^/$label\tuno\t1\t/" >>"$work/results.tsv" || true
      echo "done $label" >&2
    done 3<"$work/books.tsv"
    ;;
  summary)
    scripts/run.sh python3 - "$work/results.tsv" <<'PY'
import sys
from collections import defaultdict
least, peak, stats, books = {}, defaultdict(int), {}, []
for line in open(sys.argv[1], encoding="utf-8"):
    fields = line.rstrip("\n").split("\t")
    book, engine, phase = fields[0], fields[1], fields[3]
    if book not in books:
        books.append(book)
    if phase == "stats":
        stats[book] = " ".join(fields[4:])
        continue
    if phase.startswith("calculate") and engine == "uno":
        phase = "calculate"
    try:
        ms, kib = int(fields[4]), int(fields[5])
    except (IndexError, ValueError):
        continue
    key = (book, engine, phase)
    least[key] = min(least.get(key, ms), ms)
    peak[key] = max(peak[key], kib)
print("book\tengine\tphase\tleast_ms\tpeak_mib")
for book in books:
    for (b, engine, phase), ms in least.items():
        if b == book:
            print(f"{book}\t{engine}\t{phase}\t{ms}\t{peak[(b, engine, phase)] / 1024:.0f}")
    print(f"{book}\tstats\t{stats.get(book, '')}")
PY
    ;;
  clean)
    rm -r "$work"
    ;;
  *)
    echo "unknown mode $mode" >&2
    exit 2
    ;;
esac
