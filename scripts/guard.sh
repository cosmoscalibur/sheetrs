# Sourced by the scripts that start containers or virtual machines. The project runs at most three
# containers at a time (Linux, Windows and macOS), each with 4 GiB of memory and 2 CPUs at most,
# because the kernel's out-of-memory killer picks the largest process of the desktop and not the
# job that overran. Several agents share a container through `docker exec`.

MAX_CONTAINERS=3
export CONTAINER_MEMORY=4g
export CONTAINER_CPUS=2

# Fails unless `$1` GiB of memory are available (`MemAvailable` counts the cache that can be dropped,
# not the files in a tmpfs such as /tmp, which are memory that nobody can take back).
require_memory() {
  local needed_gib=$1 what=$2 available_kib
  available_kib=$(awk '/^MemAvailable:/ {print $2}' /proc/meminfo)
  if [ "$((available_kib / 1048576))" -lt "$needed_gib" ]; then
    echo "$what needs ${needed_gib} GiB of memory and the machine has $((available_kib / 1048576)) GiB available." >&2
    echo "Close applications, or clean /tmp if it is a tmpfs (df -h /tmp), and run it again." >&2
    exit 3
  fi
}

# Fails unless `$1` GiB are free on the disk of the caches and the machines: a build directory of Cargo
# takes 7 to 12 GiB and a virtual machine up to 60, and a full disk stops everything at once.
require_disk() {
  local needed_gib=$1 what=$2 free_kib
  free_kib=$(df --output=avail "${XDG_CACHE_HOME:-$HOME/.cache}" | tail -1)
  if [ "$((free_kib / 1048576))" -lt "$needed_gib" ]; then
    echo "$what needs ${needed_gib} GiB of free disk and the machine has $((free_kib / 1048576)) GiB." >&2
    echo "Delete build directories (~/.cache/sheetrs-ci/target-*, target in old worktrees) or virtual machines (scripts/ci-vm.sh clean)." >&2
    exit 3
  fi
}

# The number of containers of the project that are running.
running_containers() { docker ps -q --filter 'name=^sheetrs-' | wc -l; }

# Runs `$@` holding the lock that makes starting a container one step at a time, so that two processes
# that start a container at the same moment do not make more than MAX_CONTAINERS.
with_start_lock() {
  local lock="${XDG_RUNTIME_DIR:-/tmp}/sheetrs-start.lock"
  (
    flock 8
    "$@"
  ) 8>"$lock"
}

# Fails when the machine already runs MAX_CONTAINERS containers and `$1` is not one of them.
require_container_slot() {
  local name=$1
  if [ -z "$(docker ps -q --filter "name=^${name}$")" ] && [ "$(running_containers)" -ge "$MAX_CONTAINERS" ]; then
    echo "$MAX_CONTAINERS containers are running: stop one (scripts/run.sh --stop, scripts/ci-vm.sh stop)." >&2
    exit 3
  fi
}

# Fails when another heavy job of the project is running; the lock lives until the script ends.
one_heavy_job() {
  local lock="${XDG_RUNTIME_DIR:-/tmp}/sheetrs-heavy.lock"
  exec 9>"$lock"
  if ! flock -n 9; then
    echo "Another heavy job of the project is running (lock $lock); wait for it to end." >&2
    exit 3
  fi
}
