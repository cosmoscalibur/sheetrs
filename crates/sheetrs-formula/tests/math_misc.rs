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
const PERCENTILE_TEXT_POSITION_DIFFERS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/aggregate_percentile_text_position.txt"
);

/// The inputs whose text in ODS is not read again as the same: the office writes the empty item of `{}` as
/// `#N/A`, which is an error item when it is read.
const SERIESSUM_EMPTY_ITEM_AS_ERROR_IN_ODS: &[&str] = &["SERIESSUM(2,0,1,{})"];

#[test]
fn aggregates_series_and_random_functions_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    // The text position of a percentile, which the oracle ignores.
    let listed = [PERCENTILE_TEXT_POSITION_DIFFERS]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(
        INPUTS,
        TABLE,
        &known,
        &[],
        &[],
        SERIESSUM_EMPTY_ITEM_AS_ERROR_IN_ODS,
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
