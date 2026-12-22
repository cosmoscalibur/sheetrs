//! `CONVERT` calculates what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/convert_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/convert_observations.tsv"
);

#[test]
fn convert_gives_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "convert")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The ODS package leaves the `$` of the second sheet out, and the text that the office shows has
/// it.
#[test]
fn a_run_of_sheets_before_a_range_is_shown_with_both_sheets_absolute() {
    let expression = sheetrs_formula::parse(
        "SUM(S1:S3!A1:A5)",
        sheetrs_formula::Dialect::Ooxml,
        sheetrs_formula::Context::default(),
    )
    .expect("a formula");
    assert_eq!(
        sheetrs_formula::print_native(&expression),
        "SUM($'S1'.A1:$'S3'.A5)"
    );
}
