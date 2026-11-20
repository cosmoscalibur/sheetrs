#!/usr/bin/env bash
# Builds the container of the oracle: LibreOffice and Python in the C.UTF-8 locale.
set -euo pipefail

cd "$(dirname "$0")/.."

docker build --tag "${SHEETRS_ORACLE_IMAGE:-sheetrs-oracle:26.8}" --file ci/oracle.Dockerfile ci
