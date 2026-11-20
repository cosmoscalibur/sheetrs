//! `OPT_PROB_HIT` calculates what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/options_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/options_observations.tsv"
);
const KNOWN_FILE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/options_known.txt"
);

#[test]
fn options_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    // The last places of the series and the normal distribution: M4.
    let known_file = fs::read_to_string(KNOWN_FILE)?;
    let known: Vec<&str> = known_file.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
