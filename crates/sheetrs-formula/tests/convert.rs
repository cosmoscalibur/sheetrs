//! `CONVERT` calculates what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/convert_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/convert_observations.tsv"
);

#[test]
fn convert_gives_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "convert")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
