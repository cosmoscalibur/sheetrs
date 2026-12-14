//! The distributions functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/distributions_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/distributions_observations.tsv"
);
/// The inputs whose result differs from the oracle's in one to three of the last places, one in
/// each line. See `docs/specs/formulas/values.md`.
const DISTRIBUTIONS_LAST_PLACES_DIFFER: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/distributions_last_places.txt"
);

#[test]
fn distribution_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let listed = [DISTRIBUTIONS_LAST_PLACES_DIFFER]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
