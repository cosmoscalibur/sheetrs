#!/usr/bin/env bash
# Builds the image of the project: the Rust toolchain of CI and LibreOffice 26.8, in the C.UTF-8
# locale.
set -euo pipefail

cd "$(dirname "$0")/.."

docker build --tag "${SHEETRS_ORACLE_IMAGE:-$(< ci/image)}" --file ci/Dockerfile ci
