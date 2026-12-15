//! The errors of a function that does not exist, of a union and of an intersection of errors are
//! those the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/error_forms_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/error_forms_observations.tsv"
);

#[test]
fn the_errors_of_unknown_functions_unions_and_intersections_are_those_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "error_forms")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
