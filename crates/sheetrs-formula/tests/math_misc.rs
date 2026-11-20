//! The aggregates, the series sum, the raw subtraction, the rounding to significant digits and
//! the random functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_misc_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_misc_observations.tsv"
);
const KNOWN_FILE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_misc_known.txt"
);

/// The inputs that the parser does not read: the empty array written as `{}`, which the oracle
/// takes as no coefficients: M4.
const UNREAD: &[&str] = &["SERIESSUM(2,0,1,{})"];

#[test]
fn aggregates_and_the_rest_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    // The inputs where the oracle's deviation of a range with a position differs in the last
    // places, and a text position of a percentile that it ignores: M4.
    let known_file = fs::read_to_string(KNOWN_FILE)?;
    let known: Vec<&str> = known_file.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], UNREAD, &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
