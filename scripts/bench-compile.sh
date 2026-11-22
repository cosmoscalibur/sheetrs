#!/usr/bin/env bash
# Compiles the private books of production and compares what the compiled program gives with what the
# office gives for the same inputs, inside the container of the project, one measurement at a time:
#   scripts/bench-compile.sh measure <round> [seed] [count]   the two books of dump and `count` (default 7) books of
#                                                              "motor usuario" picked with `seed` (default 7);
#                                                              with PATHS_ONLY=1 only the compiled and runtime paths are
#                                                              run, with no pruned or embedded variant and no office
#   scripts/bench-compile.sh summary <round>                   times, sizes and memory of each book
#   scripts/bench-compile.sh clean <round>                     removes the copies, programs and outputs of the round
# Everything lands in ~/.cache/sheetrs-work/m4/<round>; only counts, times, sizes and memory are written to
# `results.tsv` and `compare.txt`. The programs and the data files hold the contents of the books: `clean` removes
# them, and the books never leave the machine.
# Per book: the book is compiled with its detected inputs and outputs (and again with pruning, and with the book
# embedded, for the sizes); the program runs with the inputs of the book itself, with five numeric inputs moved
# by 1 % (picked with the seed) and with every numeric input moved by 1 % (`pert` and `all`); the office puts the
# same inputs in the same book, calculates everything again and its cells are compared with the outputs of the
# program, cell by cell.
set -euo pipefail

cd "$(dirname "$0")/.."
mode="${1:?usage: $0 measure|summary|clean <round> [seed] [count]}"
round="${2:?round name}"
seed="${3:-7}"
count="${4:-7}"
work="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work/m4/$round"
sheetrs=/cache/target/release/sheetrs
oracle=/work/crates/sheetrs-testkit/oracle
mkdir -p "$work"

inside() { scripts/run.sh "$@" 2> >(grep -v 'gcloud\|^$\|DEPRECATED\|buildx\|docs.docker\|Install the\|Please run\|obtain new\|If you have\|config set\|time=\|auth login\|ACCOUNT\|^to select' >&2); }

# One command, measured: its line goes to results.tsv as `label<TAB>step<TAB>wall_ms<TAB>max_rss_kib<TAB>exit`.
measured() {
  local label="$1" step="$2"
  shift 2
  inside python3 "$oracle/run_measured.py" "$step" "$@" 2>>"$work/timing.tmp" || true
  sed "s/^/$label\t/" "$work/timing.tmp" >>"$work/results.tsv"
  rm -f "$work/timing.tmp"
}

case "$mode" in
  measure)
    scripts/run.sh cargo build --release --locked -p sheetrs-cli >/dev/null 2>&1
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
    now=$(inside python3 -c 'import datetime; print((datetime.date.today() - datetime.date(1899, 12, 30)).days + 0.5)')
    : >"$work/results.tsv"
    : >"$work/compare.txt"
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      size=$(inside stat -c %s "$path")
      echo "$label	book	-	$size	-" >>"$work/results.tsv"
      measured "$label" compile "$sheetrs" compile "$path" --now "$now" -o "$work/$slug.bin"
      if [ -z "${PATHS_ONLY:-}" ]; then
        measured "$label" compile_pruned "$sheetrs" compile "$path" --now "$now" --prune -o "$work/$slug.pruned.bin"
        measured "$label" compile_embedded "$sheetrs" compile "$path" --now "$now" --embed-book -o "$work/$slug.embedded.bin"
        for variant in bin pruned.bin embedded.bin; do
          echo "$label	artifact_$variant	-	$(stat -c %s "$work/$slug.$variant")	-" >>"$work/results.tsv"
        done
      fi
      inside "$work/$slug.bin" --template >"$work/$slug.template.json"
      inside python3 "$oracle/compile_perturb.py" "$work/$slug.template.json" "$seed" 5 "$work/$slug.few.inputs.json" \
        | sed "s/^/$label\tperturb_few\t/" >>"$work/results.tsv"
      inside python3 "$oracle/compile_perturb.py" "$work/$slug.template.json" "$seed" 0 "$work/$slug.many.inputs.json" \
        | sed "s/^/$label\tperturb_many\t/" >>"$work/results.tsv"
      inside "$work/$slug.bin" --manifest >"$work/$slug.manifest.json"
      # Both paths on each set of inputs: the compiled program, and the flow of a runtime that opens the book (the
      # book is read, the inputs go in and what is pending is calculated). Their outputs must be the same bytes.
      for scenario in base few many; do
        args=()
        [ "$scenario" = base ] || args=(--input "$work/$slug.$scenario.inputs.json")
        measured "$label" "compiled_$scenario" "$work/$slug.bin" --now "$now" --seed "$seed" --report "${args[@]}" --output "$work/$slug.$scenario.json"
        measured "$label" "runtime_$scenario" "$work/$slug.bin" --from-book "$path" --now "$now" --seed "$seed" --report "${args[@]}" --output "$work/$slug.$scenario.runtime.json"
        if cmp -s "$work/$slug.$scenario.json" "$work/$slug.$scenario.runtime.json"; then
          echo "$label	same_as_runtime_$scenario	-	yes	-" >>"$work/results.tsv"
        else
          echo "$label	same_as_runtime_$scenario	-	NO	-" >>"$work/results.tsv"
        fi
        [ -z "${PATHS_ONLY:-}" ] || continue
        inside python3 "$oracle/compile_uno.py" "$path" "$([ "$scenario" = base ] && echo - || echo "$work/$slug.$scenario.inputs.json")" "$work/$slug.$scenario.uno.tsv" \
          | sed "s/^/$label\tuno_$scenario\t/" >>"$work/results.tsv" || true
        if [ "$scenario" = base ]; then
          # The office calculating everything again, which tells the cells whose cached result the file keeps and a
          # full calculation does not give.
          inside python3 "$oracle/compile_uno.py" "$path" - "$work/$slug.hard.uno.tsv" --hard \
            | sed "s/^/$label\tuno_hard\t/" >>"$work/results.tsv" || true
          if [ -s "$work/$slug.hard.uno.tsv" ]; then
            echo "== $label (full recalculation by the office against the compiled run)" >>"$work/compare.txt"
            inside python3 "$oracle/compile_compare.py" "$work/$slug.hard.uno.tsv" "$work/$slug.base.json" "$work/$slug.manifest.json" "$work/$slug.hard" >>"$work/compare.txt"
          fi
        fi
        if [ -s "$work/$slug.$scenario.uno.tsv" ]; then
          echo "== $label ($scenario)" >>"$work/compare.txt"
          inside python3 "$oracle/compile_compare.py" "$work/$slug.$scenario.uno.tsv" "$work/$slug.$scenario.json" "$work/$slug.manifest.json" "$work/$slug.$scenario" >>"$work/compare.txt"
        fi
      done
      for scenario in few many; do
        if [ -s "$work/$slug.base.uno.tsv" ] && [ -s "$work/$slug.$scenario.uno.tsv" ]; then
          echo "== $label ($scenario: cells that the inputs change in the office)" >>"$work/compare.txt"
          inside python3 "$oracle/compare_results.py" "$work/$slug.base.uno.tsv" "$work/$slug.$scenario.uno.tsv" | grep 'cells_different' >>"$work/compare.txt" || true
        fi
      done
      rm -f "$work/$slug".*.tsv "$work/$slug".*.json "$work/$slug".bin "$work/$slug".pruned.bin "$work/$slug".embedded.bin
      echo "done $label" >&2
    done 3<"$work/books.tsv"
    ;;
  summary)
    # Time and peak memory of the compiled path and of the runtime path, and their ratio, for each book and set of inputs.
    python3 - "$work/results.tsv" <<'PY'
import sys
rows = {}
for line in open(sys.argv[1]):
    parts = line.rstrip("\n").split("\t")
    if len(parts) == 5 and parts[1].startswith(("compiled_", "runtime_", "compile", "artifact_", "book")):
        rows[(parts[0], parts[1])] = parts
books = sorted({key[0] for key in rows}, key=lambda name: list(dict.fromkeys(k[0] for k in rows)).index(name))
for book in books:
    for scenario in ("base", "few", "many"):
        c, r = rows.get((book, f"compiled_{scenario}")), rows.get((book, f"runtime_{scenario}"))
        if c and r:
            print(f"{book}\t{scenario}\tcompiled {c[2]} ms {int(c[3]) // 1024} MB\truntime {r[2]} ms {int(r[3]) // 1024} MB"
                  f"\ttime {int(c[2]) / int(r[2]):.2f}\tmemory {int(c[3]) / int(r[3]):.2f}")
PY
    ;;
  clean)
    rm -f "$work"/*.bin "$work"/*.json "$work"/*.tsv.tmp "$work"/*.uno.tsv "$work"/*.ours.tsv "$work"/*.xlsx
    ;;
  *)
    echo "unknown mode $mode" >&2
    exit 2
    ;;
esac
