//! `CONVERT` calculates what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/convert_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/convert_observations.tsv"
);
const TEMPERATURE_ROUNDINGS_DIFFER: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/convert_temperature_roundings.txt"
);

#[test]
fn convert_gives_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    // Two temperatures that the oracle calculates through other roundings.
    let listed = [TEMPERATURE_ROUNDINGS_DIFFER]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
