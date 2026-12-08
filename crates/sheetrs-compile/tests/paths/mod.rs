//! The paths in the directory for temporary files that the tests write to.

use std::path::PathBuf;

/// A path of its own for each call, in this process and in any other that runs the tests at the same
/// time: the tests run side by side, and several trees of the project share the directory.
pub fn unique_path(stem: &str, extension: &str) -> PathBuf {
    static NEXT: std::sync::atomic::AtomicUsize = std::sync::atomic::AtomicUsize::new(0);
    let count = NEXT.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    // The identifier of the process is not available under WASI.
    let stamp = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map_or(0, |elapsed| elapsed.as_nanos());
    // The standard library knows no directory for temporary files under WASI.
    let directory = if cfg!(target_os = "wasi") {
        PathBuf::from("/tmp")
    } else {
        std::env::temp_dir()
    };
    directory.join(format!("{stem}_{stamp}_{count}.{extension}"))
}
