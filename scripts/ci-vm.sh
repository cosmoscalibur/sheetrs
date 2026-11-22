#!/usr/bin/env bash
# Runs the CI of GitHub on the other operating systems, in virtual machines of Dockur (KVM, in Docker).
#
#   scripts/ci-vm.sh windows   start the machine (the first time it installs Windows), copy the tree, run the CI
#   scripts/ci-vm.sh macos     start the macOS machine; once it answers on SSH, copy the tree and run the CI (else say what is left to do by hand)
#   scripts/ci-vm.sh stop      shut the machines down (their disks stay)
#   scripts/ci-vm.sh status    state and size of each machine
#   scripts/ci-vm.sh clean     delete the machines and their disks
#
# The tree is never mounted in a machine: it is sent as a tar stream over SSH, to a directory inside the machine, so that
# nothing in the machine can modify it. Everything of the machines lives under $SHEETRS_VM_HOME (default
# ~/.cache/sheetrs-vm), and every port is published on 127.0.0.1 only.
set -euo pipefail

cd "$(dirname "$0")/.."
root="$PWD"

home="${SHEETRS_VM_HOME:-${XDG_CACHE_HOME:-$HOME/.cache}/sheetrs-vm}"
rust_version="1.99"
windows_image="${SHEETRS_VM_WINDOWS_IMAGE:-dockurr/windows:latest}"
windows_version="${SHEETRS_VM_WINDOWS_VERSION:-2025}"
ram="${SHEETRS_VM_RAM:-3G}"
cores="${SHEETRS_VM_CORES:-2}"
disk="${SHEETRS_VM_DISK:-64G}"
install_timeout="${SHEETRS_VM_INSTALL_TIMEOUT:-5400}"
key="$home/id_ed25519"

die() { echo "ci-vm: $*" >&2; exit 2; }

command -v docker >/dev/null || die "Docker is required"
source scripts/guard.sh
[ -r /dev/kvm ] && [ -w /dev/kvm ] || die "/dev/kvm is not accessible"

ssh_to() { # <port> <user> <command...>
  local port="$1" user="$2"; shift 2
  ssh -i "$key" -p "$port" -o BatchMode=yes -o IdentitiesOnly=yes -o StrictHostKeyChecking=no \
    -o UserKnownHostsFile=/dev/null -o LogLevel=ERROR -o ConnectTimeout=10 -o ServerAliveInterval=30 \
    "$user@127.0.0.1" "$@"
}

ensure_key() {
  mkdir -p "$home"
  [ -f "$key" ] || ssh-keygen -q -t ed25519 -N '' -C sheetrs-vm -f "$key"
}

# The machine is a container: it takes one of the two, with the 4 GiB of container memory, and the
# guest gets 3 GiB of them. Two virtual machines, or one and a compilation, are the most that fits.
guard_machine() { # <name>
  [ "$(running_containers)" -lt "$MAX_CONTAINERS" ] || [ -n "$(docker ps -q --filter "name=^sheetrs-vm-$1$")" ] \
    || die "$MAX_CONTAINERS containers are running; stop one (scripts/ci-vm.sh stop)"
  require_memory 6 "The $1 virtual machine"
  require_disk 40 "The $1 virtual machine"
}

# Starts the container (or creates it, with the disk under $home/<name>/storage) and waits until the guest answers on SSH.
boot_machine() { # <name> <image> <env...>
  local name="$1" image="$2"; shift 2
  local container="sheetrs-vm-$name" state="$home/$name"
  mkdir -p "$state/storage" "$state/oem"
  ensure_key
  launch_machine() {
  guard_machine "$name"
  # A machine made before the limits existed keeps its memory and CPUs when it is only started: it is
  # replaced (the disk stays in $state) so that the cap of the container holds.
  if [ -n "$(docker ps -aq --filter "name=^${container}$")" ] \
    && [ "$(docker inspect --format '{{.HostConfig.Memory}}' "$container")" != "$(numfmt --from=iec "${CONTAINER_MEMORY%g}G")" ]; then
    docker rm -f "$container" >/dev/null
  fi
  if [ -z "$(docker ps -aq --filter "name=^${container}$")" ]; then
    cp "$key.pub" "$state/oem/authorized_keys"
    cp "$root/scripts/ci-vm/$name-oem-install.bat" "$state/oem/install.bat"
    docker run -d --name "$container" \
      --device /dev/kvm --device /dev/net/tun --cap-add NET_ADMIN \
      --stop-timeout 120 --memory "$CONTAINER_MEMORY" --memory-swap "$CONTAINER_MEMORY" --cpus "$CONTAINER_CPUS" \
      --publish 127.0.0.1:8006:8006 --publish "127.0.0.1:$ssh_port:22" \
      --volume "$state/storage":/storage \
      --volume "$state/oem":/oem:ro \
      "$@" "$image" >/dev/null
  elif [ -z "$(docker ps -q --filter "name=^${container}$")" ]; then
    docker start "$container" >/dev/null
  fi
  }
  # The check of the number of containers and the start are one step under the lock of run.sh.
  with_start_lock launch_machine "$@"
  echo "ci-vm: waiting for $name (progress: http://127.0.0.1:8006, log: docker logs $container)"
  local waited=0
  until ssh_to "$ssh_port" "$ssh_user" exit 0 2>/dev/null; do
    [ -n "$(docker ps -q --filter "name=^${container}$")" ] || { docker logs --tail 30 "$container" >&2; die "the container of $name stopped"; }
    [ "$waited" -lt "$install_timeout" ] || { docker logs --tail 30 "$container" >&2; die "$name does not answer on SSH after ${install_timeout}s"; }
    [ $((waited % 300)) -ne 0 ] || echo "ci-vm: still waiting after ${waited}s: $(docker logs --tail 1 "$container" 2>&1 | tr -d '\r')"
    sleep 10; waited=$((waited + 10))
  done
}

# Copies the files of the tree that Git would include (tracked and untracked, not ignored) as a tar stream.
tree_tar() {
  local list
  list="$(mktemp)"
  git ls-files -z --cached --others --exclude-standard | while IFS= read -r -d '' f; do
    [ -e "$f" ] && printf '%s\0' "$f"
  done > "$list"
  tar --null --files-from "$list" -cf -
  rm -f "$list"
}

run_windows() {
  ssh_port=2222 ssh_user=Docker
  boot_machine windows "$windows_image" \
    --env "VERSION=$windows_version" --env "RAM_SIZE=$ram" --env "CPU_CORES=$cores" --env "DISK_SIZE=$disk"
  local ps='powershell -NoProfile -NonInteractive -ExecutionPolicy Bypass'
  ssh_to 2222 Docker 'New-Item -ItemType Directory -Force C:\sheetrs | Out-Null'
  scp -i "$key" -P 2222 -o BatchMode=yes -o StrictHostKeyChecking=no -o UserKnownHostsFile=/dev/null -o LogLevel=ERROR \
    scripts/ci-vm/windows-provision.ps1 scripts/ci-vm/windows-ci.ps1 Docker@127.0.0.1:C:/sheetrs/
  ssh_to 2222 Docker "$ps -File C:\\sheetrs\\windows-provision.ps1 -RustVersion $rust_version"
  local archive
  archive="$(mktemp)"
  tree_tar > "$archive"
  scp -i "$key" -P 2222 -o BatchMode=yes -o StrictHostKeyChecking=no -o UserKnownHostsFile=/dev/null -o LogLevel=ERROR \
    "$archive" Docker@127.0.0.1:C:/sheetrs/src.tar
  rm -f "$archive"
  ssh_to 2222 Docker 'Remove-Item -Recurse -Force -ErrorAction SilentlyContinue C:\sheetrs\src; New-Item -ItemType Directory C:\sheetrs\src | Out-Null; tar -xf C:\sheetrs\src.tar -C C:\sheetrs\src; if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }; Remove-Item C:\sheetrs\src.tar'
  local status=0
  ssh_to 2222 Docker "$ps -File C:\\sheetrs\\windows-ci.ps1; exit \$LASTEXITCODE" || status=$?
  echo "ci-vm: windows exit code $status"
  return "$status"
}

# The line that the maintainer types once in Terminal inside the macOS machine, after creating the account: it authorizes the key
# of the machine over SSH, turns Remote Login on and lets the account use sudo without a password (the provisioning installs the
# Command Line Tools with it). It is the only step that needs the account password, which only the maintainer types.
macos_bootstrap_line() {
  printf "mkdir -p ~/.ssh && chmod 700 ~/.ssh && (grep -qxF '%s' ~/.ssh/authorized_keys 2>/dev/null || echo '%s' >> ~/.ssh/authorized_keys) && chmod 600 ~/.ssh/authorized_keys" "$(cat "$key.pub")" "$(cat "$key.pub")"
  printf ' && echo "$USER ALL=(ALL) NOPASSWD: ALL" | sudo tee /etc/sudoers.d/sheetrs >/dev/null && sudo chmod 440 /etc/sudoers.d/sheetrs'
  printf ' && sudo launchctl enable system/com.openssh.sshd && sudo launchctl bootstrap system /System/Library/LaunchDaemons/ssh.plist\n'
}

# macOS asks the Apple license agreement and the local account on the screen of the machine, so the installation is by hand; when
# the machine already answers on SSH (account `sheetrs`, port 2223) this runs the CI there like in Windows.
run_macos() {
  local container=sheetrs-vm-macos state="$home/macos" ssh_port=2223 ssh_user=sheetrs
  mkdir -p "$state/storage"
  ensure_key
  launch_macos() {
  guard_machine macos
  # A machine made before the limits existed keeps its memory and CPUs when it is only started: it is
  # replaced (the disk stays in $state) so that the cap of the container holds.
  if [ -n "$(docker ps -aq --filter "name=^${container}$")" ] \
    && [ "$(docker inspect --format '{{.HostConfig.Memory}}' "$container")" != "$(numfmt --from=iec "${CONTAINER_MEMORY%g}G")" ]; then
    docker rm -f "$container" >/dev/null
  fi
  if [ -z "$(docker ps -aq --filter "name=^${container}$")" ]; then
    docker run -d --name "$container" \
      --device /dev/kvm --device /dev/net/tun --cap-add NET_ADMIN --stop-timeout 120 \
      --memory "$CONTAINER_MEMORY" --memory-swap "$CONTAINER_MEMORY" --cpus "$CONTAINER_CPUS" \
      --publish 127.0.0.1:8007:8006 --publish 127.0.0.1:2223:22 \
      --volume "$state/storage":/storage \
      --env "VERSION=${SHEETRS_VM_MACOS_VERSION:-15}" --env "RAM_SIZE=$ram" --env RAM_MINIMUM=3G --env "CPU_CORES=$cores" --env DISK_SIZE=48G \
      dockurr/macos >/dev/null
  elif [ -z "$(docker ps -q --filter "name=^${container}$")" ]; then
    docker start "$container" >/dev/null
  fi
  }
  with_start_lock launch_macos
  if ! ssh_to "$ssh_port" "$ssh_user" exit 0 2>/dev/null; then
    macos_bootstrap_line > "$state/bootstrap-line.txt"
    echo "ci-vm: macOS runs at http://127.0.0.1:8007 but does not answer on SSH as $ssh_user@127.0.0.1:$ssh_port." >&2
    echo "ci-vm: finish the installation on that screen (license, account $ssh_user without Apple ID or iCloud, Setup Assistant)," >&2
    echo "ci-vm: then type in Terminal of the machine the line in $state/bootstrap-line.txt and run this again." >&2
    return 3
  fi
  ssh_to "$ssh_port" "$ssh_user" 'mkdir -p ~/sheetrs'
  scp -i "$key" -P "$ssh_port" -o BatchMode=yes -o StrictHostKeyChecking=no -o UserKnownHostsFile=/dev/null -o LogLevel=ERROR \
    scripts/ci-vm/macos-provision.sh scripts/ci-vm/macos-ci.sh "$ssh_user@127.0.0.1:sheetrs/"
  ssh_to "$ssh_port" "$ssh_user" "bash ~/sheetrs/macos-provision.sh $rust_version"
  ssh_to "$ssh_port" "$ssh_user" 'rm -rf ~/sheetrs/src && mkdir -p ~/sheetrs/src && tar -xf - -C ~/sheetrs/src' < <(tree_tar)
  local status=0
  ssh_to "$ssh_port" "$ssh_user" 'bash ~/sheetrs/macos-ci.sh' || status=$?
  echo "ci-vm: macos exit code $status"
  return "$status"
}

stop_all() {
  local c
  for c in $(docker ps -q --filter 'name=^sheetrs-vm-'); do docker stop "$c" >/dev/null && echo "stopped $c"; done
}

show_status() {
  docker ps -a --filter 'name=^sheetrs-vm-' --format '{{.Names}}\t{{.Status}}'
  du -sh "$home"/*/storage 2>/dev/null || true
  df -h "$home" 2>/dev/null | tail -1
}

clean_all() {
  local c
  for c in $(docker ps -aq --filter 'name=^sheetrs-vm-'); do docker rm -f "$c" >/dev/null && echo "removed $c"; done
  [ "$(basename "$home")" = sheetrs-vm ] || die "refusing to delete $home: its name is not sheetrs-vm"
  rm -rf "$home" && echo "deleted $home"
}

case "${1:-}" in
  windows) one_heavy_job; run_windows ;;
  macos)   one_heavy_job; run_macos ;;
  stop)    stop_all ;;
  status)  show_status ;;
  clean)   clean_all ;;
  *)       die "usage: $0 windows|macos|stop|status|clean" ;;
esac
