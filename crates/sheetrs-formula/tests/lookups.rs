//! The functions that look a value up in a list calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookups_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookups_observations.tsv"
);
const KNOWN_FILE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookups_known.txt"
);

/// The inputs that the parser does not read: the empty array written as `{}`: M4.
const UNREAD: &[&str] = &["LOOKUP(2,{})", "COLUMNS(LOOKUP(2,{}))"];

#[test]
fn lookups_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    // The inputs where the oracle answers `Err:504` to an error written as the value to look up,
    // where its binary search of a list out of order stops elsewhere, and where it takes an empty
    // text as smaller than any: M4.
    let known_file = fs::read_to_string(KNOWN_FILE)?;
    let known: Vec<&str> = known_file.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], UNREAD, &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
