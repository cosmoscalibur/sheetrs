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
    // A text inside an inline array that a negation reads, and what a number gives a `SWITCH`
    // whose cases hold a text that is not a number: M4.
    "NOT({\"a\",1})",
    "_xlfn.SWITCH(0,1,\"one\",\"a\",\"two\",\"other\")",
    "_xlfn.SWITCH(0,1,\"one\",\"a\",\"two\")",
    "_xlfn.SWITCH(1.5,1,\"one\",\"a\",\"two\")",
];

/// The parity functions give `Err:504` for an error written in the call, and the evaluator, which
/// does not tell it from one that a calculation gave, gives the error: M4.
const KNOWN_CALLS: &[&str] = &["ISEVEN(#", "ISODD(#"];

#[test]
fn logical_and_information_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>>
{
    let found = common::differences(INPUTS, TABLE, KNOWN, KNOWN_CALLS, &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
