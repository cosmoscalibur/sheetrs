//! The distributions functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/distributions_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/distributions_observations.tsv"
);
/// The inputs whose result differs from the oracle's in one to three of the last places, one in
/// each line: M4. See `docs/specs/formulas/values.md`.
const KNOWN: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/distributions_known.txt"
);

#[test]
fn distributions_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let known = fs::read_to_string(KNOWN)?;
    let known: Vec<&str> = known.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
