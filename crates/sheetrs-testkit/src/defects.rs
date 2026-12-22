//! The open defects of the engine against the oracle: each cause is a file of `data/` named
//! `<set>_open_defects_<cause>.tsv` (`docs/specs/model/l10n.md`), so a set is the union of its files.

use std::error::Error as StdError;
use std::fs;
use std::path::Path;

/// The rows of the files of `data` named `<set>_open_defects_*.tsv`, with the comment lines left out
/// (a `#` alone or followed by a space, so that a row can be a formula that starts with `#REF!`), in the order of
/// the file names. A row that starts with `# ` is written with a backslash before the `#`, which is not part of it.
///
/// # Errors
///
/// Returns an error if the directory or a file cannot be read.
pub fn rows(data: &Path, set: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    rows_named(data, &format!("{set}_open_defects_"))
}

/// The rows of the files of `data` whose name starts with `prefix`, read as [`rows`] reads them.
///
/// # Errors
///
/// Returns an error if the directory or a file cannot be read.
pub fn rows_named(data: &Path, prefix: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let mut files = Vec::new();
    for entry in fs::read_dir(data)? {
        let path = entry?.path();
        let named = path
            .file_name()
            .and_then(|name| name.to_str())
            .is_some_and(|name| name.starts_with(prefix));
        if named && path.extension().is_some_and(|extension| extension == "tsv") {
            files.push(path);
        }
    }
    files.sort();
    let mut rows = Vec::new();
    for file in files {
        rows.extend(
            fs::read_to_string(file)?
                .lines()
                .filter(|line| !line.is_empty() && line != &"#" && !line.starts_with("# "))
                .map(|line| {
                    line.strip_prefix('\\')
                        .filter(|rest| rest.starts_with('#'))
                        .unwrap_or(line)
                        .to_owned()
                }),
        );
    }
    Ok(rows)
}
