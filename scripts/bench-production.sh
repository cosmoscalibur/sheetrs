#!/usr/bin/env bash
# Measures the production flow of sheetrs against the same flow through UNO on the private books
# of production, one measurement at a time, inside the container of the project:
#   scripts/bench-production.sh measure <round> [seed] [count]   the two books of dump and `count` (default 7) books of
#                                                                 "motor usuario" picked with `seed` (default 7)
#   scripts/bench-production.sh compare <round>                  dumps the two outputs of each book and compares them
#   scripts/bench-production.sh sheetrs <round> [seed] [count]   sheetrs alone, once per book, with the same books
#   scripts/bench-production.sh summary <round>                  least time and greatest peak of each book
#   scripts/bench-production.sh check <round>                    fails when a book is over its budget of time, memory or output size (docs/specs/performance-budget.tsv)
#   scripts/bench-production.sh same <round> <other>             compares byte by byte the outputs of two rounds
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
    # The clock of sheetrs is fixed so that two runs write the same bytes, at the day of the run at
    # noon, so that what depends on the day (`TODAY`, a year) is what UNO calculates.
    now=$(inside python3 -c 'import datetime; print((datetime.date.today() - datetime.date(1899, 12, 30)).days + 0.5)')
    : >"$work/results.tsv"
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      inside cp "$path" "$work/$slug.xlsx"
      for run in 1 2; do
        inside env FIXED_NOW="$now" PLAN_JSON="$work/$slug.plan.json" "$bench" "$work/$slug.xlsx" "$work/$slug.sheetrs$run.xlsx" \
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
    # Two comparisons of each book: what the written files hold (`cache`) and what the office shows
    # after it loads them (`load`), which calculates again what it does not trust, so that two files
    # with the same results can differ there.
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      [ -s "$work/$slug.uno.xlsx" ] && [ -s "$work/$slug.sheetrs1.xlsx" ] || continue
      inside python3 "$oracle/dump_result.py" "$work/$slug.uno.xlsx" "$work/$slug.uno.tsv"
      inside python3 "$oracle/dump_result.py" "$work/$slug.sheetrs1.xlsx" "$work/$slug.sheetrs.tsv"
      inside python3 "$oracle/dump_cache.py" "$work/$slug.uno.xlsx" "$work/$slug.uno.cache.tsv"
      inside python3 "$oracle/dump_cache.py" "$work/$slug.sheetrs1.xlsx" "$work/$slug.sheetrs.cache.tsv"
      echo "== $label (cache)" >>"$work/compare.txt"
      inside python3 "$oracle/compare_results.py" "$work/$slug.uno.cache.tsv" "$work/$slug.sheetrs.cache.tsv" "$work/$slug.uno.tsv" >>"$work/compare.txt"
      echo "== $label (load)" >>"$work/compare.txt"
      inside python3 "$oracle/compare_results.py" "$work/$slug.uno.tsv" "$work/$slug.sheetrs.tsv" >>"$work/compare.txt"
      rm -f "$work/$slug".*.tsv
    done 3<"$work/books.tsv"
    ;;
  sheetrs)
    # One run of sheetrs per book, without the office: for rounds that only compare against the
    # output of an earlier one (`same`). The books are those of the seed, as in `measure`.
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
    now=$(inside python3 -c 'import datetime; print((datetime.date.today() - datetime.date(1899, 12, 30)).days + 0.5)')
    : >"$work/results.tsv"
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      [ -e "$work/$slug.xlsx" ] || inside cp "$path" "$work/$slug.xlsx"
      # REPEAT=n runs a book n times, for the noise of a machine that is not idle; the output
      # is that of the last run and the times of all are in the results.
      for run in $(seq "${REPEAT:-1}"); do
        inside env FIXED_NOW="$now" "$bench" "$work/$slug.xlsx" "$work/$slug.sheetrs1.xlsx" \
          2>&1 | sed "s/^/$label\tsheetrs\t$run\t/" >>"$work/results.tsv" || echo "$label	sheetrs	$run	status	failed" >>"$work/results.tsv"
      done
      echo "done $label" >&2
    done 3<"$work/books.tsv"
    ;;
  summary)
    # The least total time and the greatest peak of memory of the runs of each book.
    awk -F'\t' '$4=="total"{ if(!($1 in t)||$5<t[$1]) t[$1]=$5; if($6>m[$1]) m[$1]=$6; if(!($1 in o)){o[$1]=++n; names[n]=$1} }
      END{for(i=1;i<=n;i++){b=names[i]; printf "%s\t%d ms\t%d MB\n", b, t[b], m[b]/1024}}' "$work/results.tsv"
    ;;
  check)
    # The guard against regressions: the least time and the greatest peak of each book of the round against the
    # budget of the book, and how far each is from the goal of 15 % of what the office takes (docs/specs/performance.md).
    # The size of the output is the third bound: it may not grow past the budget (5 % over the accepted size).
    sizes="$work/sizes.tsv"
    while IFS=$'\t' read -r -u 3 label _; do
      printf '%s\t%s\n' "$label" "$(stat -c %s "$work/${label// /_}.sheetrs1.xlsx" 2>/dev/null || echo 0)"
    done 3<"$work/books.tsv" >"$sizes"
    awk -F'\t' -v budget="docs/specs/performance-budget.tsv" -v sizes="$sizes" '
      BEGIN { while ((getline line < budget) > 0) { if (line ~ /^#/) continue; split(line, f, "\t"); uno_ms[f[1]] = f[2]; uno_mb[f[1]] = f[3]; max_ms[f[1]] = f[4]; max_mb[f[1]] = f[5]; out_b[f[1]] = f[6]; max_b[f[1]] = f[7] }
              while ((getline line < sizes) > 0) { split(line, f, "\t"); size[f[1]] = f[2] } }
      $2=="sheetrs" && $4=="total" { if(!($1 in t)||$5<t[$1]) t[$1]=$5; if($6>m[$1]) m[$1]=$6; if(!($1 in o)){o[$1]=++n; names[n]=$1} }
      END {
        bad = 0
        for (i = 1; i <= n; i++) {
          b = names[i]; mb = m[b] / 1024
          if (!(b in max_ms)) { printf "%s\tno budget\n", b; bad = 1; continue }
          status = (t[b] <= max_ms[b] && mb <= max_mb[b] && size[b] <= max_b[b]) ? "ok" : "OVER"
          if (status == "OVER") bad = 1
          printf "%s\t%s\t%d ms (budget %d, %.0f%% of the office)\t%.0f MB (budget %d, %.0f%% of the office)\t%d bytes out (budget %d, %+.1f%% of the accepted size)\n", b, status, t[b], max_ms[b], 100 * t[b] / uno_ms[b], mb, max_mb[b], 100 * mb / uno_mb[b], size[b], max_b[b], 100 * (size[b] - out_b[b]) / out_b[b]
        }
        exit bad
      }' "$work/results.tsv"
    ;;
  same)
    other="${3:?other round}"
    odir="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work/m7/$other"
    while IFS=$'\t' read -r -u 3 label path; do
      slug="${label// /_}"
      if cmp -s "$work/$slug.sheetrs1.xlsx" "$odir/$slug.sheetrs1.xlsx"; then echo "$label	identical"; else echo "$label	DIFFERENT"; fi
    done 3<"$work/books.tsv"
    ;;
  clean)
    rm -f "$work"/*.xlsx "$work"/*.tsv.tmp "$work"/*.cache.tsv
    ;;
  *)
    echo "unknown mode $mode" >&2
    exit 2
    ;;
esac
