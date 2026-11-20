//! The functions of the workbook around a cell, and of the euro and of colors, calculate what the
//! oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/workbook_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/workbook_observations.tsv"
);
const KNOWN_FILE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/workbook_known.txt"
);

#[test]
fn workbook_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    // The inputs that tell where the file is and which system the program runs on, which the
    // oracle answers with its own: M4.
    let known_file = fs::read_to_string(KNOWN_FILE)?;
    let known: Vec<&str> = known_file.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
