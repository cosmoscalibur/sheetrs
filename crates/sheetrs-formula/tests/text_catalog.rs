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

#[test]
fn catalog_text_functions_calculate() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, &[], &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
