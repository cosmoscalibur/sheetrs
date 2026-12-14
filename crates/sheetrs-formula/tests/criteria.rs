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

/// The inputs this stage does not calculate as the oracle does, with the cause of each;
/// see `docs/specs/formulas/values.md`.
/// A `LET` that binds a name that an outer `LET` binds is a name that is not found.
const LET_BINDING_A_NAME_OF_AN_OUTER_LET: &[&str] = &["_xlfn.LET(x,A1,_xlfn.LET(x,2,x)+x)"];

#[test]
fn conditional_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(
        INPUTS,
        TABLE,
        LET_BINDING_A_NAME_OF_AN_OUTER_LET,
        &[],
        &[],
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
