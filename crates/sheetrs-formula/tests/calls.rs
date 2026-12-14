//! The functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/call_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/call_observations.tsv"
);

#[test]
fn functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    // ODS keeps a number with 15 digits, and this input has more.
    let found = common::differences(
        INPUTS,
        TABLE,
        &[],
        &[],
        &[],
        &["ROUND(502458821290627.3,2)"],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
