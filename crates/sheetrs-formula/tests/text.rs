//! The text functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the cause of each;
/// see `docs/specs/formulas/values.md`.
/// A date without a year read from a text.
const DATE_WITHOUT_YEAR_READ_FROM_A_TEXT: &[&str] = &["VALUE(\"1/2\")"];

/// The formats of dates and of letters that are not quoted, which the localization writes.
const TEXT_FORMAT_WITH_UNQUOTED_LETTERS: &[&str] = &["TEXT(0,\"0.00;-0.00;zero\")"];

#[test]
fn text_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(
        INPUTS,
        TABLE,
        DATE_WITHOUT_YEAR_READ_FROM_A_TEXT,
        TEXT_FORMAT_WITH_UNQUOTED_LETTERS,
        &[],
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
