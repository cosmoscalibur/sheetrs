//! `OPT_PROB_HIT` calculates what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/options_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/options_observations.tsv"
);

#[test]
fn opt_prob_hit_gives_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "options")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
