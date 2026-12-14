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
/// `CELL("filename")` tells where the file is, and the oracle answers with its own place.
const FILE_LOCATION: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/workbook_file_location.txt"
);
/// `INFO` tells which system the program runs on, and the oracle answers with its own.
const SYSTEM_INFORMATION: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/workbook_system_information.txt"
);

#[test]
fn workbook_euro_and_color_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>>
{
    let listed = [FILE_LOCATION, SYSTEM_INFORMATION]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
