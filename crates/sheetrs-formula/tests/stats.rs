//! The statistical functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/stats_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/stats_observations.tsv"
);

const KNOWN_FILE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/stats_known.txt"
);

/// The inputs this stage does not calculate as the oracle does, with the stage that closes each;
/// see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // A product of 170 factors that the oracle gives two units of the last place from the exact
    // one: M4.
    "PERMUT(170,170)",
    // A pattern that matches every text on cells that are not text, and a single value for the
    // range of values: M4.
    "AVERAGEIF(F1:F4,\"*\")",
    "AVERAGEIF(G1:G3,\"*\")",
    "_xlfn.MINIFS(5,A1:A3,\">1\")",
];

#[test]
fn statistical_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    // The inputs of the statistical tests that differ in the last places: M4.
    let known_file = fs::read_to_string(KNOWN_FILE)?;
    let mut known: Vec<&str> = KNOWN.to_vec();
    known.extend(known_file.lines());
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
