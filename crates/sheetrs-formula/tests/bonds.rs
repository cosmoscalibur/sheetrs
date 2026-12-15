//! The functions on securities and on the depreciation of assets calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bonds_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bonds_observations.tsv"
);

#[test]
fn security_and_depreciation_functions_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "bonds")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
