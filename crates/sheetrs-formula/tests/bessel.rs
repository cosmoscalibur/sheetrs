//! The Bessel functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bessel_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bessel_observations.tsv"
);
const BESSEL_LAST_PLACES_DIFFER: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bessel_last_places.txt"
);

#[test]
fn bessel_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    // The inputs where the last places differ from the oracle (its series and recurrences round
    // differently).
    let listed = [BESSEL_LAST_PLACES_DIFFER]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
