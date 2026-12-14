//! The functions of numbers, dates and references calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/date_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/date_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the cause of each;
/// see `docs/specs/formulas/values.md`.
/// The oracle counts the days of the extreme dates in 32 bits, and wraps them.
const DAYS360_OF_EXTREME_DATES: &[&str] =
    &["DAYS360(-2147483648,2147483647)", "DAYS360(2147483647,1)"];

#[test]
fn functions_of_numbers_dates_and_references_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(
        INPUTS,
        TABLE,
        DAYS360_OF_EXTREME_DATES,
        &[],
        &[],
        &["LN(2.718281828459045)"],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

const INPUTS_1904: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/date1904_inputs.txt"
);
const TABLE_1904: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/date1904_observations.tsv"
);

#[test]
fn date_functions_give_the_values_of_the_oracle_in_the_1904_system() -> Result<(), Box<dyn StdError>>
{
    let found = common::differences_in(
        sheetrs_core::DateSystem::Date1904,
        INPUTS_1904,
        TABLE_1904,
        &[],
        &[],
        &[],
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
