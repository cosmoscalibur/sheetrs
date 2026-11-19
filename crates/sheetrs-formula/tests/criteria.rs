//! The functions of criteria, arrays and conditions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/criteria_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/criteria_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the stage that closes each;
/// see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // A `LET` that binds a name that an outer `LET` binds is a name that is not found: M2.6.
    "_xlfn.LET(x,A1,_xlfn.LET(x,2,x)+x)",
];

#[test]
fn conditional_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, KNOWN, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
