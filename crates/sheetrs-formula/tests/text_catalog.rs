//! The text functions of the catalog calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text2_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text2_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the stage that closes each;
/// see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // An error written in the call that precedes a text that is not a number: M4.
    "FIXED(#N/A,\"a\")",
    "FIXED(1/0,\"a\")",
];

#[test]
fn catalog_text_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, KNOWN, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
