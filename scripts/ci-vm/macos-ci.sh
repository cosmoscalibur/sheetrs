#!/bin/bash
# Runs in the macOS machine: the steps of the check job of .github/workflows/ci.yml, in the same order, on the tree
# that scripts/ci-vm.sh copied to ~/sheetrs/src. Build output lives in ~/sheetrs/target.
export PATH="$HOME/.cargo/bin:$PATH"
export CARGO_TARGET_DIR="$HOME/sheetrs/target"
export CARGO_TERM_COLOR=never
cd "$HOME/sheetrs/src" || exit 2
run() {
  echo "::: $*"
  "$@" && return 0
  status=$?
  echo "::: FAILED ($status): $*"
  exit "$status"
}
run cargo fmt --all --check
run cargo clippy --locked --workspace --all-targets -- -D warnings
run cargo test --locked --workspace
echo '::: all steps passed'
