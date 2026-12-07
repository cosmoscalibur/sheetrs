//! `TEXT` with the sections, colors, conditions and era codes of a format gives what the oracle gave.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_sections_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_sections_observations.tsv"
);

#[test]
fn text_sections_calculate() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, &[], &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
