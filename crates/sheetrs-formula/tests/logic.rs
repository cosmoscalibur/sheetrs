//! The logical and information functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/logic_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/logic_observations.tsv"
);

#[test]
fn logical_and_information_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>>
{
    let found = common::differences(INPUTS, TABLE, "logic")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
