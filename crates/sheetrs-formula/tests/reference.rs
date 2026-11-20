//! The functions of references and of the workbook calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/reference_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/reference_observations.tsv"
);

/// The inputs that the parser does not read: the error `#GETTING_DATA`: M4.
const UNREAD: &[&str] = &[
    "ERROR.TYPE(#GETTING_DATA)",
    "_xlfn.ORG.OPENOFFICE.ERRORTYPE(#GETTING_DATA)",
];

#[test]
fn reference_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, &[], &[], UNREAD, &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
