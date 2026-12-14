//! `FOURIER` calculates what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/fourier_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/fourier_observations.tsv"
);
const FOURIER_NON_POWER_OF_TWO_DIFFERS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/fourier_non_power_of_two.txt"
);

#[test]
fn fourier_gives_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    // The transforms of a size that is not a power of two, which the oracle does by another route and whose last places differ, and the sign of a zero.
    let listed = [FOURIER_NON_POWER_OF_TWO_DIFFERS]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
