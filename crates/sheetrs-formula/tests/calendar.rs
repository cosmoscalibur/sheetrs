//! The calendar functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/calendar_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/calendar_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the cause of each;
/// see `docs/specs/formulas/values.md`.
/// A date without a year is of the year the oracle runs in.
const DATE_WITHOUT_YEAR_IS_OF_THE_CURRENT_YEAR: &[&str] = &["DATEVALUE(\"1/1\")"];
/// A text with a negative year.
const TEXT_WITH_A_NEGATIVE_YEAR: &[&str] = &["\"-2023-01-15\"+0"];

#[test]
fn calendar_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(
        INPUTS,
        TABLE,
        &[
            DATE_WITHOUT_YEAR_IS_OF_THE_CURRENT_YEAR,
            TEXT_WITH_A_NEGATIVE_YEAR,
        ]
        .concat(),
        &[],
        &[],
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
