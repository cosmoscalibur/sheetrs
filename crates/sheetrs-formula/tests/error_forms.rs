//! The errors of a function that does not exist, of a union and of an intersection of errors are
//! those the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/error_forms_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/error_forms_observations.tsv"
);

/// The intersections with a number or an error written as an operand, which ODS keeps as text with a space
/// where its own intersection is `!`: they are not read again from ODS.
const ODS_KEEPS_SPACE: &[&str] = &[
    "ISERROR(#N/A A1)",
    "ISERROR(A1 #N/A)",
    "SUM(A1:B2 #N/A)",
    "SUM(#N/A A1:B2)",
    "(#N/A A1)",
    "(A1 #N/A)",
    "#N/A A1",
    "A1 #N/A",
    "SUM(A1:B2 1)",
    "SUM(1 A1:B2)",
    "IFERROR(A1:B2 #N/A,3)",
    "IFERROR(SUM(A1:B2 #N/A),3)",
    "ISNA(A1:B2 #N/A)",
    "SUM(A1:B2 #NAME?)",
    "SUM(A1:B2 #DIV/0!)",
    "SUM(A1:B2 #REF!)",
    "COUNT(A1:B2 #N/A)",
];

#[test]
fn the_errors_of_unknown_functions_unions_and_intersections_are_those_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, &[], &[], &[], ODS_KEEPS_SPACE)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
