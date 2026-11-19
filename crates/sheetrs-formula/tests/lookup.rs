//! The reference and lookup functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookup_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookup_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the stage that closes each;
/// see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // A `#REF!` written alone is a name that is not found, not the error: M2.6.
    "ROW(#REF!)",
    // The position of a value in a list that is not in order, or mixes texts and numbers, depends
    // on how the oracle halves it: M2.4.
    "HLOOKUP(\"w\",H1:K4,2,TRUE)",
    "MATCH(3,{1,2,3,2,5},1)",
    "MATCH(2,A1:A5,-1)",
    "MATCH(\"a\",{1,\"a\",2},1)",
    // Functions of the next batches.
    "_xlfn.IFS(A1,1)",
    "COUNTIF(A1:A3,\">1\")",
    "CHAR(1,2)",
    "NOT(1,2)",
    "ISERROR(1,2)",
    "ISNA(1,2)",
    "N(1,2)",
    "SQRT(1,2)",
    "TODAY(1)",
    "NOW(1)",
    "YEAR(1,2)",
    "MONTH(1,2)",
    // The names that are cell addresses are written with `_` in ODS.
    "N1",
];

#[test]
fn lookups_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, KNOWN, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
