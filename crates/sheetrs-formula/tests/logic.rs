//! The logical and information functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/logic_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/logic_observations.tsv"
);

const KNOWN: &[&str] = &[
    // What a number gives a `SWITCH` whose cases hold a text that is not a number: M2.
    "_xlfn.SWITCH(1.5,1,\"one\",\"a\",\"two\")",
    // `#REF!` written alone is a name that is not found for the oracle, and the evaluator reads it
    // as the error: M2.
    "ISEVEN(#REF!)",
    "ISODD(#REF!)",
];

#[test]
fn logical_information_functions_calculate() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, KNOWN, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
