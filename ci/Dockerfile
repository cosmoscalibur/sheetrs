# The one environment of the project: Ubuntu 24.04, as the runners of GitHub CI, with the Rust
# toolchain of CI and the LibreOffice that the oracle is, in a locale that does not depend on the
# machine. `scripts/ci-local.sh` and `scripts/oracle-run.sh` run in it, and so do the oracle tests
# that the machine starts.
FROM ubuntu:24.04

# The directory `stable` holds only the current release and the archive holds the ones that
# were replaced, so the archive is the fallback; the archive names a release with four numbers.
ARG LIBREOFFICE_SERIES=26.8
ARG LIBREOFFICE_VERSION=26.8.3
ARG LIBREOFFICE_BUILD=26.8.3.1
ARG LIBREOFFICE_SHA256=e7cd3538e85818ff9dd9bb65386769fde927011242aace5a144989f4000dcabf
ARG RUST_VERSION=1.101
ARG RUSTUP_VERSION=1.29.3
ARG RUSTUP_INIT_SHA256=b1c8cb14e30889e7e2999e6b69e62d9e9b9ffc0f4df8180564d306d9680e6c55
ARG WASMTIME_VERSION=51.0.0
ARG WASMTIME_SHA256=a18020674fac4107f329bc9ed720ea9c88e4b30a61e8a527787bcce051123d32

ENV DEBIAN_FRONTEND=noninteractive

RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      ca-certificates curl gcc libc6-dev python3 \
      libdbus-1-3 libcups2t64 libxinerama1 libxrender1 libxext6 libsm6 libx11-xcb1 libnss3 \
      libfontconfig1 libcairo2 libgl1 libglib2.0-0t64 \
      fonts-dejavu-core fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea \
 && rm -rf /var/lib/apt/lists/*

# The packages of The Document Foundation, at the version the oracle is and no other.
RUN archive=LibreOffice_${LIBREOFFICE_VERSION}_Linux_x86-64_deb.tar.gz \
 && archived=LibreOffice_${LIBREOFFICE_BUILD}_Linux_x86-64_deb.tar.gz \
 && { curl -fsSL -o /tmp/lo.tar.gz \
        https://download.documentfoundation.org/libreoffice/stable/${LIBREOFFICE_VERSION}/deb/x86_64/$archive \
      || curl -fsSL -o /tmp/lo.tar.gz \
        https://downloadarchive.documentfoundation.org/libreoffice/old/${LIBREOFFICE_BUILD}/deb/x86_64/$archived; } \
 && echo "${LIBREOFFICE_SHA256}  /tmp/lo.tar.gz" | sha256sum -c - \
 && tar -xzf /tmp/lo.tar.gz -C /tmp \
 && apt-get update \
 && apt-get install -y --no-install-recommends /tmp/LibreOffice_*/DEBS/*.deb \
 && rm -rf /tmp/lo.tar.gz /tmp/LibreOffice_* /var/lib/apt/lists/* \
 && ln -s /opt/libreoffice${LIBREOFFICE_SERIES}/program/soffice /usr/local/bin/soffice \
 && soffice --version | grep -q "^LibreOffice ${LIBREOFFICE_SERIES}\."

ENV RUSTUP_HOME=/opt/rustup CARGO_HOME=/opt/cargo
RUN curl --proto '=https' --tlsv1.2 -fsSL -o /tmp/rustup-init \
      https://static.rust-lang.org/rustup/archive/${RUSTUP_VERSION}/x86_64-unknown-linux-gnu/rustup-init \
 && echo "${RUSTUP_INIT_SHA256}  /tmp/rustup-init" | sha256sum -c - \
 && chmod +x /tmp/rustup-init \
 && /tmp/rustup-init -y --no-modify-path --profile minimal --default-toolchain none \
 && rm /tmp/rustup-init \
 && /opt/cargo/bin/rustup toolchain install ${RUST_VERSION} --profile minimal \
      --component clippy --component rustfmt \
      --target x86_64-pc-windows-msvc --target aarch64-apple-darwin --target wasm32-unknown-unknown --target wasm32-wasip1 \
 && /opt/cargo/bin/rustup default ${RUST_VERSION} \
 && chmod -R a+rX /opt/rustup

# The WASI runtime that runs the tests compiled for `wasm32-wasip1` (the runner of cargo for that
# target is set by `scripts/ci-local.sh`). Python unpacks the archive because the image has no `xz`.
RUN curl --proto '=https' --tlsv1.2 -fsSL -o /tmp/wasmtime.tar.xz \
      https://github.com/bytecodealliance/wasmtime/releases/download/v${WASMTIME_VERSION}/wasmtime-v${WASMTIME_VERSION}-x86_64-linux.tar.xz \
 && echo "${WASMTIME_SHA256}  /tmp/wasmtime.tar.xz" | sha256sum -c - \
 && python3 -m tarfile -e /tmp/wasmtime.tar.xz /tmp/wasmtime \
 && install -m 0755 /tmp/wasmtime/wasmtime-v${WASMTIME_VERSION}-x86_64-linux/wasmtime /usr/local/bin/wasmtime \
 && rm -rf /tmp/wasmtime.tar.xz /tmp/wasmtime \
 && wasmtime --version | grep -q "^wasmtime ${WASMTIME_VERSION} "

# The sampling profiler: `perf` of the Ubuntu kernel tools (it runs on the kernel of the machine
# although it was built for another, so it is called by its path) and `cargo flamegraph`, which
# draws what `perf` samples, and `rustfilt`, which turns the names that `perf` prints into Rust names.
# `scripts/profile.sh` starts the container that is allowed to sample.
ARG FLAMEGRAPH_VERSION=0.6.15
ARG RUSTFILT_VERSION=0.2.1
RUN apt-get update \
 && apt-get install -y --no-install-recommends linux-tools-common linux-tools-generic \
 && rm -rf /var/lib/apt/lists/* \
 && ln -s "$(ls -d /usr/lib/linux-tools/*/perf | head -1)" /usr/local/bin/perf \
 && perf --version
RUN /opt/cargo/bin/cargo install flamegraph --version ${FLAMEGRAPH_VERSION} --locked --root /opt/flamegraph \
 && /opt/cargo/bin/cargo install rustfilt --version ${RUSTFILT_VERSION} --locked --root /opt/flamegraph \
 && chmod -R a+rX /opt/flamegraph

# Cargo reads its binaries from the toolchain; the home of cargo is a cache that the caller mounts.
ENV PATH=/opt/rustup/toolchains/${RUST_VERSION}-x86_64-unknown-linux-gnu/bin:/opt/flamegraph/bin:$PATH \
    PYTHONPATH=/opt/libreoffice${LIBREOFFICE_SERIES}/program \
    UNO_PATH=/opt/libreoffice${LIBREOFFICE_SERIES}/program \
    URE_BOOTSTRAP=vnd.sun.star.pathname:/opt/libreoffice${LIBREOFFICE_SERIES}/program/fundamentalrc \
    LC_ALL=C.UTF-8 LANG=C.UTF-8 LANGUAGE= \
    SHEETRS_ORACLE_RUNNER=local
