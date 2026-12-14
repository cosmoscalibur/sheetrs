//! The financial functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/financial_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/financial_observations.tsv"
);
/// The inputs this stage does not calculate as the oracle does, one in each line: `RATE`, which
/// the oracle iterates in its own way, and results that differ from the oracle's in more than the
/// last place for the algorithm each uses. See `docs/specs/formulas/values.md`.
const DECLINING_BALANCE_DIFFERS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/financial_declining_balance.txt"
);

#[test]
fn financial_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let listed = [DECLINING_BALANCE_DIFFERS]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
