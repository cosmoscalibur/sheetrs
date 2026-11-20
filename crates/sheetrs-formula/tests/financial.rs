//! The financial functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/financial_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/financial_observations.tsv"
);
/// The inputs this stage does not calculate as the oracle does, one in each line: `RATE`, which
/// the oracle iterates in its own way, and results that differ from the oracle's in more than the
/// last place for the algorithm each uses: M4. See `docs/specs/formulas/values.md`.
const KNOWN: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/financial_known.txt"
);

#[test]
fn financial_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let known = fs::read_to_string(KNOWN)?;
    let known: Vec<&str> = known.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
