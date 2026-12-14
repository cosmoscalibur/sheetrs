//! The reference and lookup functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookup_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookup_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the cause of each;
/// see `docs/specs/formulas/values.md`.
/// The position of a value in a list that is not in order, or mixes texts and numbers, depends
/// on how the oracle halves it.
const POSITION_IN_A_LIST_OUT_OF_ORDER: &[&str] =
    &["HLOOKUP(\"w\",H1:K4,2,TRUE)", "MATCH(2,A1:A5,-1)"];
/// The names that are cell addresses are written with `_` in ODS.
const NAME_THAT_IS_A_CELL_ADDRESS: &[&str] = &["N1"];

#[test]
fn reference_and_lookup_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(
        INPUTS,
        TABLE,
        &[POSITION_IN_A_LIST_OUT_OF_ORDER, NAME_THAT_IS_A_CELL_ADDRESS].concat(),
        &[],
        &[],
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
