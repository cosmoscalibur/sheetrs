#!/usr/bin/env bash
# Runs a command in the Linux container of the project, which is where everything runs: the machine of
# the developer only edits code. The container stays up and several agents share it through
# `docker exec`, with the tree mounted writable (`cargo fmt` writes) and the build output and caches on
# disk under ~/.cache/sheetrs-ci, with a target directory of its own for each tree. Files that a command
# reads or writes outside the tree live in ~/.cache/sheetrs-work, mounted at the same path. The private
# books of production, read only, are at /books (SHEETRS_BOOKS names the directory); they do not leave
# the machine.
#   scripts/run.sh cargo clippy --locked --workspace --all-targets -- -D warnings
#   scripts/run.sh cargo fmt --all
#   scripts/run.sh cargo test -p sheetrs-ods --test oracle -- --ignored --test-threads=1
#   scripts/run.sh --stop        stops the container
set -euo pipefail

cd "$(dirname "$0")/.."
source scripts/guard.sh

cache="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-ci"
work="${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-work"
tree_id="$(printf %s "$PWD" | md5sum | cut -c1-8)"
container="sheetrs-linux-$tree_id"
# A container that may sample with `perf` (`scripts/profile.sh`) is another one, so that the container that
# the agents share keeps the capabilities it has.
extra_flags=()
if [ "${SHEETRS_PROFILE:-}" = 1 ]; then
  container="sheetrs-profile-$tree_id"
  extra_flags=(--cap-add=PERFMON)
fi

if [ "${1:-}" = "--stop" ]; then
  docker rm -f "$container" >/dev/null 2>&1 && echo "stopped $container" || echo "$container is not running"
  exit 0
fi
[ "$#" -gt 0 ] || { echo "usage: $0 <command...> | --stop" >&2; exit 2; }

image="$(< ci/image)"
books="${SHEETRS_BOOKS:-$HOME/Descargas/motores}"

start_container() {
  # A container made from an image that has been built again is replaced.
  local current
  current=$(docker image inspect --format '{{.Id}}' "$image" 2>/dev/null || true)
  if [ -n "$(docker ps -q --filter "name=^${container}$")" ]; then
    [ "$(docker inspect --format '{{.Image}}' "$container")" = "$current" ] && return 0
    # The image was built again: the container is replaced only when no agent is running a command in it.
    if [ "$(docker top "$container" -eo args | grep -vc -e '^COMMAND' -e '^sleep infinity$')" -gt 0 ]; then
      echo "run.sh: the image changed but $container is busy; it keeps the old one until it is idle (--stop replaces it)." >&2
      return 0
    fi
    docker rm -f "$container" >/dev/null
  fi
  docker rm -f "$container" >/dev/null 2>&1 || true
  require_memory 6 "The container"
  require_disk 25 "The container"
  require_container_slot "$container"
  mkdir -p "$cache/cargo" "$cache/target-$tree_id" "$work"
  local books_mount=()
  if [ -d "$books" ]; then books_mount=(--volume "$books":/books:ro); else echo "run.sh: no books directory at $books (SHEETRS_BOOKS), /books is not mounted." >&2; fi
  docker run -d --name "$container" --user "$(id -u):$(id -g)" \
    "${extra_flags[@]}" \
    --memory "$CONTAINER_MEMORY" --memory-swap "$CONTAINER_MEMORY" --cpus "$CONTAINER_CPUS" \
    --env CARGO_BUILD_JOBS="$CONTAINER_CPUS" \
    --volume "$PWD":/work \
    --volume "$work":"$work" \
    "${books_mount[@]}" \
    --volume "$cache/cargo":/cache/cargo \
    --volume "$cache/target-$tree_id":/cache/target \
    --env CARGO_HOME=/cache/cargo \
    --env CARGO_TARGET_DIR=/cache/target \
    --env HOME=/tmp \
    --workdir /work \
    "$image" sleep infinity >/dev/null
}

docker build --quiet --tag "$image" --file ci/Dockerfile ci >/dev/null
with_start_lock start_container

# Two oracle runs at once would write the same files of the target directory, so a run that
# executes the ignored tests (the ones that need LibreOffice) holds a lock of its own.
for argument in "$@"; do
  case "$argument" in
    *--ignored* | *--include-ignored*)
      exec 7>"$cache/oracle-$tree_id.lock"
      flock 7
      break
      ;;
  esac
done

tty_flag=()
[ -t 0 ] && tty_flag=(-t)
docker exec -i "${tty_flag[@]}" --workdir /work "$container" "$@"
