//! The functions that look a value up in a list calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookups_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookups_observations.tsv"
);

#[test]
fn functions_that_look_a_value_up_in_a_list_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "lookups")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
