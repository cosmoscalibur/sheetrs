#!/bin/bash
# Runs in the macOS machine, once per Rust version: the Command Line Tools (the linker and the SDK) and the Rust
# toolchain of CI. The Command Line Tools come from Apple's update catalog, with no Apple ID, and installing them
# needs root, which the bootstrap of the machine grants to the account without a password (see ci-vm.sh macos).
# Usage: macos-provision.sh <rust version>
set -euo pipefail
rust_version="${1:?usage: macos-provision.sh <rust version>}"
work="$HOME/sheetrs"
mkdir -p "$work"
marker="$work/provisioned-rust-$rust_version"
[ ! -e "$marker" ] || { echo "already provisioned: Rust $rust_version"; exit 0; }

if ! xcode-select -p >/dev/null 2>&1 || ! [ -x /usr/bin/clang ] || ! /usr/bin/clang --version >/dev/null 2>&1; then
  echo "installing the Command Line Tools"
  touch /tmp/.com.apple.dt.CommandLineTools.installondemand.in-progress
  label="$(softwareupdate -l 2>&1 | sed -n 's/^\* Label: \(Command Line Tools.*\)$/\1/p' | sort -V | tail -n 1)"
  [ -n "$label" ] || { echo "no Command Line Tools in the update catalog" >&2; exit 1; }
  sudo -n softwareupdate -i "$label" --verbose
  rm -f /tmp/.com.apple.dt.CommandLineTools.installondemand.in-progress
  sudo -n xcode-select --switch /Library/Developer/CommandLineTools
fi

case "$(uname -m)" in
  arm64)  target=aarch64-apple-darwin ;;
  x86_64) target=x86_64-apple-darwin ;;
  *) echo "unsupported architecture $(uname -m)" >&2; exit 1 ;;
esac
base="https://static.rust-lang.org/rustup/dist/$target"
echo "installing Rust $rust_version ($target)"
curl --proto '=https' --tlsv1.2 -fsSL --retry 5 -o "$work/rustup-init" "$base/rustup-init"
expected="$(curl --proto '=https' --tlsv1.2 -fsSL --retry 5 "$base/rustup-init.sha256" | awk '{print $1}')"
actual="$(shasum -a 256 "$work/rustup-init" | awk '{print $1}')"
[ "$expected" = "$actual" ] || { echo "rustup-init checksum mismatch" >&2; exit 1; }
chmod +x "$work/rustup-init"
"$work/rustup-init" -y --no-modify-path --profile minimal --default-toolchain "$rust_version" -c clippy -c rustfmt
rm -f "$work/rustup-init"
"$HOME/.cargo/bin/rustc" --version
date -u +%FT%TZ > "$marker"
