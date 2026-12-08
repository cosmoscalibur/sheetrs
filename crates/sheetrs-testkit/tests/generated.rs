//! The tables that a generator writes are the ones that the generator writes from the data in the repository:
//! `collation_data.rs` from `collation.json` and `ideographs.json` and `locale_data.rs` from `locales.json`, formatted as `cargo fmt`
//! formats them. The check needs `python3` and `rustfmt`, and fails without them.

use std::error::Error as StdError;
use std::fs;
use std::path::Path;
use std::process::Command;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");
const ROOT: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../..");

/// Runs `generator` on `inputs` and compares what it writes with the file `committed`.
fn assert_generator_writes_the_file(
    generator: &str,
    inputs: &[&str],
    committed: &str,
) -> Result<(), Box<dyn StdError>> {
    for tool in ["python3", "rustfmt"] {
        assert!(
            Command::new(tool).arg("--version").output().is_ok(),
            "{tool} is needed to check the generated tables: run the tests in the container"
        );
    }
    let output = format!(
        "{DIR}/{}",
        Path::new(committed).display().to_string().replace('/', "_")
    );
    let status = Command::new("python3")
        .arg(format!("{ROOT}/crates/sheetrs-testkit/oracle/{generator}"))
        .args(inputs.iter().map(|input| format!("{ROOT}/{input}")))
        .arg(&output)
        .status()?;
    assert!(status.success(), "{generator} failed");
    let formatted = Command::new("rustfmt")
        .args(["--edition", "2024", &output])
        .status()?;
    assert!(formatted.success(), "rustfmt failed");
    assert!(
        fs::read(&output)? == fs::read(format!("{ROOT}/{committed}"))?,
        "{committed} is not what {generator} writes from {inputs:?}: run it again"
    );
    Ok(())
}

#[test]
fn collation_data_is_what_its_generator_writes() -> Result<(), Box<dyn StdError>> {
    assert_generator_writes_the_file(
        "gen_collation_data.py",
        &[
            "crates/sheetrs-testkit/data/collation.json",
            "crates/sheetrs-testkit/data/ideographs.json",
        ],
        "crates/sheetrs-formula/src/collation_data.rs",
    )
}

#[test]
fn locale_data_is_what_its_generator_writes() -> Result<(), Box<dyn StdError>> {
    assert_generator_writes_the_file(
        "gen_locale_data.py",
        &["crates/sheetrs-core/data/locales.json"],
        "crates/sheetrs-core/src/locale_data.rs",
    )
}
