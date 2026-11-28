//! The aggregates, the series sum, the raw subtraction, the rounding to significant digits and
//! the random functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_misc_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_misc_observations.tsv"
);
const KNOWN_FILE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_misc_known.txt"
);

/// The inputs whose text in ODS is not read again as the same: the office writes the empty item of `{}` as
/// `#N/A`, which is an error item when it is read.
const ODS_DIFFERS: &[&str] = &["SERIESSUM(2,0,1,{})"];

#[test]
fn aggregates_rest_calculate() -> Result<(), Box<dyn StdError>> {
    // The text position of a percentile, which the oracle ignores: stage M2.
    let known_file = fs::read_to_string(KNOWN_FILE)?;
    let known: Vec<&str> = known_file.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], ODS_DIFFERS)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
