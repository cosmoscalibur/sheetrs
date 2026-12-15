//! The functions of the workbook around a cell, and of the euro and of colors, calculate what the
//! oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/workbook_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/workbook_observations.tsv"
);

#[test]
fn workbook_euro_and_color_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>>
{
    let found = common::differences(INPUTS, TABLE, "workbook")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
