//! The financial functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/financial_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/financial_observations.tsv"
);

#[test]
fn financial_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "financial")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
