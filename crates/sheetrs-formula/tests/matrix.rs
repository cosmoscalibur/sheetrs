//! The functions that work on rectangles calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/matrix_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/matrix_observations.tsv"
);
const KNOWN_FILE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/matrix_known.txt"
);

#[test]
fn matrix_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    // The inputs that differ: which of several equal bins of `FREQUENCY` gets the count, the last
    // places of `MINVERSE` of order three and of the regressions: M4.
    let known_file = fs::read_to_string(KNOWN_FILE)?;
    let known: Vec<&str> = known_file.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
