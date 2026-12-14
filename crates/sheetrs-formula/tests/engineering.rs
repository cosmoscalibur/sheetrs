//! The engineering functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/engineering_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/engineering_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the cause of each;
/// see `docs/specs/formulas/values.md`.
/// Results that differ in the last of their 15 digits, from the way the oracle calculates them.
const COMPLEX_RESULTS_LAST_DIGIT: &[&str] = &[
    "IMCOT(\"1E2+3i\")",
    "IMCOT(\"-2-3i\")",
    "IMSQRT(\"i\")",
    "IMSQRT(\"-i\")",
];

#[test]
fn engineering_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, COMPLEX_RESULTS_LAST_DIGIT, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
