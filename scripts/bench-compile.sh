#!/usr/bin/env bash
# Compiles the private books of production and compares what the compiled program gives with what the same book
# gives without compiling it (the flow of a runtime that opens the book) for the same inputs, inside the container of
# the project, one measurement at a time:
#   scripts/bench-compile.sh measure <round> [seed] [count]   the two books of dump and `count` (default 7) books of
#                                                              "motor usuario" picked with `seed` (default 7);
#                                                              with PATHS_ONLY=1 the embedded variant is not compiled
#   scripts/bench-compile.sh summary <round>                   times, sizes and memory of each book
#   scripts/bench-compile.sh clean <round>                     removes the copies, programs and outputs of the round
# Everything lands in ~/.cache/sheetrs-work/m4/<round>; only counts, times, sizes and memory are written to
# `results.tsv` and `compare.txt`. The programs and the data files hold the contents of the books: `clean` removes
# them, and the books never leave the machine.
# With ONLY=<regex> only the books whose label starts with it are measured, and with NO_UNO=1 LibreOffice is not run.
# Per book: the book is compiled with its detected inputs and outputs (and again with the book embedded, for the
# sizes); the program runs with the inputs of the book itself, with five numeric inputs moved by 1 % (picked with the
# seed) and with every numeric input moved by 1 % (`few` and `many`); the book without compiling it runs the same
# inputs and the two outputs are compared byte by byte; the fourth set, `all`, moves nothing and calculates every
# formula (`--all`, `calculateAll` in LibreOffice), which is what a forced calculation does. The same inputs go through UNO too (`compile_uno.py`: open the
# book, put the inputs in with the automatic calculation off, calculate once, read the values of every sheet), so each
# book and set of inputs has three times and three peaks of memory: LibreOffice, the book without compiling it and
# the compiled program.
set -euo pipefail

cd "$(dirname "$0")/.."
mode="${1:?usage: $0 measure|summary|clean <round> [seed] [count]}"
round="${2:?round name}"
seed="${3:-7}"
count="${4:-7}"
work="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work/m4/$round"
sheetrs=/cache/target/release/sheetrs
oracle=/work/crates/sheetrs-testkit/oracle  # the helpers that move the inputs and measure a command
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

# The same, for LibreOffice: `compile_uno.py` prints the line of `run_measured.py` itself.
measured_uno() {
  local label="$1" step="$2"
  shift 2
  inside python3 "$oracle/compile_uno.py" "$step" "$@" >>"$work/uno.log" 2>>"$work/timing.tmp" || true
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
    if [ -n "${ONLY:-}" ]; then
      grep -E "^($ONLY)" "$work/books.tsv" >"$work/books.only.tsv" || true
      mv "$work/books.only.tsv" "$work/books.tsv"
    fi
    now=$(inside python3 -c 'import datetime; print((datetime.date.today() - datetime.date(1899, 12, 30)).days + 0.5)')
    : >"$work/results.tsv"
    : >"$work/compare.txt"
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      size=$(inside stat -c %s "$path")
      echo "$label	book	-	$size	-" >>"$work/results.tsv"
      measured "$label" compile "$sheetrs" compile "$path" --now "$now" --seed "$seed" -o "$work/$slug.bin"
      if [ -z "${PATHS_ONLY:-}" ]; then
        measured "$label" compile_embedded "$sheetrs" compile "$path" --now "$now" --embed-book -o "$work/$slug.embedded.bin"
        for variant in bin embedded.bin; do
          echo "$label	artifact_$variant	-	$(stat -c %s "$work/$slug.$variant")	-" >>"$work/results.tsv"
        done
      fi
      # The artifact of the full calculation is another compilation: what an artifact calculates is fixed when it is compiled.
      inside "$sheetrs" compile "$path" --now "$now" --seed "$seed" --all -o "$work/$slug.all.bin"
      inside "$work/$slug.bin" --manifest >"$work/$slug.manifest.json"
      inside python3 "$oracle/compile_template_manifest.py" "$work/$slug.manifest.json" "$work/$slug.template.manifest.json"
      inside "$sheetrs" run "$path" --manifest "$work/$slug.template.manifest.json" --now "$now" >"$work/$slug.template.json"
      inside python3 "$oracle/compile_perturb.py" "$work/$slug.template.json" "$seed" 5 "$work/$slug.few.inputs.json" \
        | sed "s/^/$label\tperturb_few\t/" >>"$work/results.tsv"
      inside python3 "$oracle/compile_perturb.py" "$work/$slug.template.json" "$seed" 0 "$work/$slug.many.inputs.json" \
        | sed "s/^/$label\tperturb_many\t/" >>"$work/results.tsv"
      # Both paths on each set of inputs: the compiled program, and the flow of a runtime that opens the book
      # (`sheetrs run`: the book is read, the inputs go in and what is pending is calculated). Their outputs must be the same bytes.
      for scenario in base few many all; do
        args=()
        program="$work/$slug.bin"
        case "$scenario" in
          base) ;;
          all) args=(--all); program="$work/$slug.all.bin" ;;
          *) args=(--input "$work/$slug.$scenario.inputs.json") ;;
        esac
        # The program of the artifact has its moment, seed and calculation fixed; `run` takes them as options.
        run_args=("${args[@]}")
        [ "$scenario" = all ] && args=()
        measured "$label" "compiled_$scenario" "$program" "${args[@]}" --output "$work/$slug.$scenario.json"
        measured "$label" "runtime_$scenario" "$sheetrs" run "$path" --manifest "$work/$slug.manifest.json" --now "$now" --seed "$seed" "${run_args[@]}" --output "$work/$slug.$scenario.runtime.json"
        if [ -z "${NO_UNO:-}" ]; then
          uno_args=()
          case "$scenario" in
            base) ;;
            all) uno_args=(--all) ;;
            *) uno_args=("$work/$slug.$scenario.inputs.json") ;;
          esac
          measured_uno "$label" "uno_$scenario" "$path" "${uno_args[@]}"
        fi
        if cmp -s "$work/$slug.$scenario.json" "$work/$slug.$scenario.runtime.json"; then
          echo "$label	same_as_runtime_$scenario	-	yes	-" >>"$work/results.tsv"
        else
          echo "$label	same_as_runtime_$scenario	-	NO	-" >>"$work/results.tsv"
        fi
      done
      rm -f "$work/$slug".*.tsv "$work/$slug".*.json "$work/$slug".bin "$work/$slug".all.bin "$work/$slug".embedded.bin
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
    if len(parts) == 5 and parts[1].startswith(("compiled_", "runtime_", "uno_", "compile", "artifact_", "book")):
        rows[(parts[0], parts[1])] = parts
books = sorted({key[0] for key in rows}, key=lambda name: list(dict.fromkeys(k[0] for k in rows)).index(name))
for book in books:
    for scenario in ("base", "few", "many", "all"):
        c, r = rows.get((book, f"compiled_{scenario}")), rows.get((book, f"runtime_{scenario}"))
        u = rows.get((book, f"uno_{scenario}"))
        if c and r:
            office = f"\tLibreOffice {u[2]} ms {int(u[3]) // 1024} MB" if u else ""
            print(f"{book}\t{scenario}\tcompiled {c[2]} ms {int(c[3]) // 1024} MB\truntime {r[2]} ms {int(r[3]) // 1024} MB{office}"
                  f"\ttime {int(c[2]) / int(r[2]):.2f}\tmemory {int(c[3]) / int(r[3]):.2f}")
PY
    ;;
  clean)
    rm -f "$work"/*.bin "$work"/*.json "$work"/*.tsv.tmp "$work"/*.xlsx
    ;;
  *)
    echo "unknown mode $mode" >&2
    exit 2
    ;;
esac
