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

/// The statistical tests whose results differ from the oracle's in the last places.
const TEST_STATISTICS_LAST_PLACES_DIFFER: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/stats_tests_last_places.txt"
);

/// A product of 170 factors that the oracle gives two units of the last place from the exact one.
const PERMUT_OF_170_FACTORS: &[&str] = &["PERMUT(170,170)"];
/// A pattern that matches every text on cells that are not text.
const WILDCARD_PATTERN_OVER_NUMBERS: &[&str] =
    &["AVERAGEIF(F1:F4,\"*\")", "AVERAGEIF(G1:G3,\"*\")"];
/// A single value for the range of values.
const MINIFS_OF_A_SINGLE_VALUE: &[&str] = &["_xlfn.MINIFS(5,A1:A3,\">1\")"];

#[test]
fn statistical_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let listed = [TEST_STATISTICS_LAST_PLACES_DIFFER]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let mut known: Vec<&str> = [
        PERMUT_OF_170_FACTORS,
        WILDCARD_PATTERN_OVER_NUMBERS,
        MINIFS_OF_A_SINGLE_VALUE,
    ]
    .concat();
    known.extend(listed.lines());
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
