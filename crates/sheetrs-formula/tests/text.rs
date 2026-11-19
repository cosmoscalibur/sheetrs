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

/// The inputs this stage does not calculate as the oracle does, with the stage that closes each;
/// see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // Dates, times, currency, thousands separators and accounting negatives read from a text: M4.
    "VALUE(\"$1\")",
    "VALUE(\"1,000\")",
    "VALUE(\"1/2\")",
    "VALUE(\"2020-01-01\")",
    "VALUE(\"1:30\")",
    "VALUE(\"(1)\")",
];

/// `CHAR`, which depends on the code page of the oracle (M2.7), and the formats of dates and of
/// letters that are not quoted, which the localization writes (M4).
const KNOWN_CALLS: &[&str] = &[
    "CHAR(",
    "TEXT(43831,\"yyyy-mm-dd\")",
    "TEXT(43831,\"dd/mm/yyyy\")",
    "TEXT(43831,\"mmmm\")",
    "TEXT(0.5,\"hh:mm\")",
    "TEXT(0,\"0.00;-0.00;zero\")",
];

#[test]
fn text_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, KNOWN, KNOWN_CALLS, &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
