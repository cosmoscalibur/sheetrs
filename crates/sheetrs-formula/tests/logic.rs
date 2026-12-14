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

/// What a number gives a `SWITCH` whose cases hold a text that is not a number.
const SWITCH_OF_A_NUMBER_AMONG_TEXT_CASES: &[&str] = &["_xlfn.SWITCH(1.5,1,\"one\",\"a\",\"two\")"];
/// `#REF!` written alone is a name that is not found for the oracle, and the evaluator reads it as
/// the error.
const PARITY_OF_A_BARE_REF_ERROR: &[&str] = &["ISEVEN(#REF!)", "ISODD(#REF!)"];

#[test]
fn logical_and_information_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>>
{
    let found = common::differences(
        INPUTS,
        TABLE,
        &[
            SWITCH_OF_A_NUMBER_AMONG_TEXT_CASES,
            PARITY_OF_A_BARE_REF_ERROR,
        ]
        .concat(),
        &[],
        &[],
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
