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

/// The inputs this stage does not calculate as the oracle does, with the stage that closes each;
/// see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // A date without a year, which is of the year the oracle runs in, a time of 60 minutes that
    // `TIMEVALUE` accepts, a negative year and a date of the year 1, which the oracle counts two
    // days from the calendar: M4.
    "DATEVALUE(\"1/1\")",
    "TIMEVALUE(\"10:60\")",
    "\"-2023-01-15\"+0",
    "\"0001-01-01\"+0",
];

#[test]
fn calendar_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, KNOWN, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
