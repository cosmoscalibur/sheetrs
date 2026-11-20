#!/usr/bin/env bash
# Runs a script of crates/sheetrs-testkit/oracle in the container of the oracle, with the
# directories of the arguments that are paths mounted where they are:
#   scripts/oracle-run.sh dump_values.py <workbook> <output> [all]
set -euo pipefail

cd "$(dirname "$0")/.."

image="${SHEETRS_ORACLE_IMAGE:-sheetrs-oracle:26.8}"
script="$1"
shift

mounts=()
for argument in "$@"; do
  if [[ "$argument" == /* ]]; then
    directory="$(dirname "$argument")"
    mounts+=(--volume "$directory:$directory")
  fi
done

exec docker run --rm --network none --user "$(id -u):$(id -g)" \
  --env HOME=/tmp --env TMPDIR=/var/tmp \
  --volume "$PWD/crates/sheetrs-testkit/oracle":/oracle:ro \
  "${mounts[@]}" "$image" python3 "/oracle/$script" "$@"
