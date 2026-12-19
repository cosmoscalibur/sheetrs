#!/usr/bin/env bash
# Compares native and WebAssembly (`wasm32-wasip1` under Wasmtime), compiling a private book and running it compiled and
# without compiling it (the runtime that opens the book), inside the container of the project:
#   scripts/bench-wasm.sh measure <round>     the books of BOOKS (default: PT2026 TC2025 "usuario 4" "usuario 5") and the
#                                              files of BOOK_FILES (`label=path|label=path`)
#   scripts/bench-wasm.sh summary <round>     times and peak memory of each step, and the ratio of WebAssembly to native
# Everything lands in ~/.cache/sheetrs-work/m4/<round>; only counts, times, sizes and memory are written to
# `results.tsv`, and the books never leave the machine. Per book: the compiler runs native and as a module (the artifact
# of each one holds the runtime of its own target), and each artifact runs three sets of inputs (`base`, `many`: every
# numeric input moved by 1 %, and `all`: every formula calculated) compiled and without compiling; the outputs of the
# four runs must be the same bytes.
set -euo pipefail

cd "$(dirname "$0")/.."
mode="${1:?usage: $0 measure|summary <round>}"
round="${2:?round name}"
work="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work/m4/$round"
native=/cache/target/release
wasm=/cache/target/wasm32-wasip1/release
oracle=/work/crates/sheetrs-testkit/oracle
mkdir -p "$work"

inside() { scripts/run.sh "$@" 2> >(grep -v 'gcloud\|^$\|DEPRECATED\|buildx\|docs.docker\|Install the\|Please run\|obtain new\|If you have\|config set\|time=\|auth login\|ACCOUNT\|^to select' >&2); }

measured() {
  local label="$1" step="$2"
  shift 2
  inside python3 "$oracle/run_measured.py" "$step" "$@" 2>>"$work/timing.tmp" || true
  sed "s/^/$label\t/" "$work/timing.tmp" >>"$work/results.tsv"
  rm -f "$work/timing.tmp"
}

# A module under Wasmtime, with the work directory as the working one and the books where they are.
host=(wasmtime run --env SHEETRS_RUNTIME_DIR=runtimes -S inherit-env -W max-memory-size=2147483648 -W max-wasm-stack=268435456 --dir "$work::." --dir /books --dir "$wasm" --dir "${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work/example")

case "$mode" in
  measure)
    scripts/run.sh cargo build --release --locked -p sheetrs-cli >/dev/null 2>&1
    scripts/run.sh cargo build --release --locked --target wasm32-wasip1 -p sheetrs-cli --bin sheetrs --bin sheetrs-runtime >/dev/null 2>&1
    inside env BOOKS="${BOOKS-PT2026|TC2025|usuario 4|usuario 5}" BOOK_FILES="${BOOK_FILES:-}" python3 - >"$work/books.tsv" <<'PY'
import os
from pathlib import Path
wanted = os.environ.get("BOOKS", "PT2026|TC2025|usuario 4|usuario 5").split("|")  # BOOKS="" measures none of them
dump = sorted(Path("/books/dump").glob("*.xlsx"))
users = sorted(Path("/books/motor usuario").glob("*.xlsx"))
entries = [(path.name[:6], path) for path in dump] + [(f"usuario {i + 1}", path) for i, path in enumerate(users)]
for label, path in entries:
    if label in wanted:
        print(f"{label}\t{path}")
# Books that are not private: `label=path` separated by `|`, for instance the synthetic one of scripts/synth-book.py.
for item in filter(None, os.environ.get("BOOK_FILES", "").split("|")):
    label, path = item.split("=", 1)
    print(f"{label}\t{path}")
PY
    now=$(inside python3 -c 'import datetime; print((datetime.date.today() - datetime.date(1899, 12, 30)).days + 0.5)')
    : >"$work/results.tsv"
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      echo "$label	book	-	$(inside stat -c %s "$path")	-" >>"$work/results.tsv"
      # The runtime of the target is where `compile --target` looks for it: `$SHEETRS_RUNTIME_DIR/<triple>/`, the work directory for the module.
      inside bash -c "mkdir -p '$work/runtimes/wasm32-wasip1' && cp '$wasm/sheetrs-runtime.wasm' '$work/runtimes/wasm32-wasip1/'"
      measured "$label" compile_native "$native/sheetrs" compile "$path" --now "$now" --seed 7 -o "$work/$slug.native.bin"
      measured "$label" compile_wasm "${host[@]}" "$wasm/sheetrs.wasm" compile "$path" --now "$now" --seed 7 --target wasm32-wasip1 -o "$slug.wasm"
      # The artifacts of the full calculation are other compilations: what an artifact calculates is fixed when it is compiled.
      inside "$native/sheetrs" compile "$path" --now "$now" --seed 7 --all -o "$work/$slug.native.all.bin"
      inside "${host[@]}" "$wasm/sheetrs.wasm" compile "$path" --now "$now" --seed 7 --all --target wasm32-wasip1 -o "$slug.all.wasm"
      inside "$work/$slug.native.bin" --manifest >"$work/$slug.manifest.json"
      inside python3 "$oracle/compile_template_manifest.py" "$work/$slug.manifest.json" "$work/$slug.template.manifest.json"
      inside "$native/sheetrs" run "$path" --manifest "$work/$slug.template.manifest.json" --now "$now" >"$work/$slug.template.json"
      inside python3 "$oracle/compile_perturb.py" "$work/$slug.template.json" 7 0 "$work/$slug.many.inputs.json" >/dev/null
      for scenario in base many all; do
        # The native program gets paths as they are; the module sees the work directory as the working one.
        args_native=()
        args_wasm=()
        artifact_native="$work/$slug.native.bin"
        artifact_wasm="$work/$slug.wasm"
        run_native=()
        run_wasm=()
        case "$scenario" in
          base) ;;
          all) artifact_native="$work/$slug.native.all.bin"; artifact_wasm="$work/$slug.all.wasm"; run_native=(--all); run_wasm=(--all) ;;
          *) args_native=(--input "$work/$slug.$scenario.inputs.json"); args_wasm=(--input "$slug.$scenario.inputs.json"); run_native=("${args_native[@]}"); run_wasm=("${args_wasm[@]}") ;;
        esac
        # The artifacts have their moment, seed and calculation fixed; `run` takes them as options.
        common=(--now "$now" --seed 7)
        measured "$label" "compiled_native_$scenario" "$artifact_native" "${args_native[@]}" --output "$work/$slug.$scenario.cn.json"
        measured "$label" "runtime_native_$scenario" "$native/sheetrs" run "$path" --manifest "$work/$slug.manifest.json" "${common[@]}" "${run_native[@]}" --output "$work/$slug.$scenario.rn.json"
        measured "$label" "compiled_wasm_$scenario" "${host[@]}" "$artifact_wasm" "${args_wasm[@]}" --output "$slug.$scenario.cw.json"
        measured "$label" "runtime_wasm_$scenario" "${host[@]}" "$wasm/sheetrs.wasm" run "$path" --manifest "$slug.manifest.json" "${common[@]}" "${run_wasm[@]}" --output "$slug.$scenario.rw.json"
        if cmp -s "$work/$slug.$scenario.cn.json" "$work/$slug.$scenario.rn.json" \
          && cmp -s "$work/$slug.$scenario.cn.json" "$work/$slug.$scenario.cw.json" \
          && cmp -s "$work/$slug.$scenario.cn.json" "$work/$slug.$scenario.rw.json"; then
          echo "$label	same_$scenario	-	yes	-" >>"$work/results.tsv"
        else
          echo "$label	same_$scenario	-	NO	-" >>"$work/results.tsv"
        fi
      done
      rm -f "$work/$slug".*.json "$work/$slug".native.bin "$work/$slug".native.all.bin "$work/$slug".wasm "$work/$slug".all.wasm
      echo "done $label" >&2
    done 3<"$work/books.tsv"
    ;;
  summary)
    python3 - "$work/results.tsv" <<'PY'
import sys
rows = {}
order = []
for line in open(sys.argv[1]):
    parts = line.rstrip("\n").split("\t")
    if len(parts) == 5:
        rows[(parts[0], parts[1])] = parts
        if parts[0] not in order:
            order.append(parts[0])
def show(row):
    return f"{row[2]} ms {int(row[3]) // 1024} MB"
for book in order:
    n, w = rows.get((book, "compile_native")), rows.get((book, "compile_wasm"))
    if n and w:
        print(f"{book}\tcompile\tnative {show(n)}\twasm {show(w)}\ttime {int(w[2]) / int(n[2]):.2f}\tmemory {int(w[3]) / int(n[3]):.2f}")
    for scenario in ("base", "many", "all"):
        line = [book, scenario]
        for way in ("compiled", "runtime"):
            a, b = rows.get((book, f"{way}_native_{scenario}")), rows.get((book, f"{way}_wasm_{scenario}"))
            if a and b:
                line.append(f"{way} native {show(a)} wasm {show(b)} time {int(b[2]) / int(a[2]):.2f} memory {int(b[3]) / int(a[3]):.2f}")
        same = rows.get((book, f"same_{scenario}"))
        line.append(f"same bytes {same[3] if same else '?'}")
        print("\t".join(line))
PY
    ;;
  *)
    echo "unknown mode $mode" >&2
    exit 2
    ;;
esac
