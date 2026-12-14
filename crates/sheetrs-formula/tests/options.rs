//! `OPT_PROB_HIT` calculates what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/options_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/options_observations.tsv"
);
const OPTIONS_LAST_PLACES_DIFFER: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/options_last_places.txt"
);

#[test]
fn opt_prob_hit_gives_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    // The last places of the series and the normal distribution.
    let listed = [OPTIONS_LAST_PLACES_DIFFER]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
