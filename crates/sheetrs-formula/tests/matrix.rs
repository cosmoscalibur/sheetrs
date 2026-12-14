//! The functions that work on rectangles calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/matrix_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/matrix_observations.tsv"
);
const MATRIX_REGRESSION_LAST_PLACES_DIFFER: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/matrix_regression_last_places.txt"
);

#[test]
fn matrix_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    // The inputs that differ: which of several equal bins of `FREQUENCY` gets the count, the last
    // places of `MINVERSE` of order three and of the regressions.
    let listed = [MATRIX_REGRESSION_LAST_PLACES_DIFFER]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
