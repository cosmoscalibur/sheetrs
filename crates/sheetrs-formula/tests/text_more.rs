//! The functions that split, convert and encode a text calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_more_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_more_observations.tsv"
);

#[test]
fn text_conversions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, &[], &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
