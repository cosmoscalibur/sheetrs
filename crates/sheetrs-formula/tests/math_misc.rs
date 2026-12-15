//! The aggregates, the series sum, the raw subtraction, the rounding to significant digits and
//! the random functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_misc_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_misc_observations.tsv"
);

#[test]
fn aggregates_series_and_random_functions_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "math_misc")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
