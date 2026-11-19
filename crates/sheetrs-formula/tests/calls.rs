//! The functions calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/call_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/call_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the stage that closes each;
/// see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // The error that wins among several differs by the kind of argument that holds it: M2.4.
    "SUM(G1,#N/A)",
    // A function that does not exist, with arguments that are constants inside another call,
    // is a missing operator: M2.6.
    "IFERROR(NOSUCH(1),3)",
    // A sum whose partial result is a fraction near 1E15 loses it and one whose result is a whole
    // number keeps it, which the interpreter does not distinguish: M2.4.
    "SUM(1E15,1,-1E15)",
    "SUM(1E15,1,1,-1E15)",
    "SUM(1E15,0.5,-1E15)",
    "SUM(1E15,1E-3,-1E15)",
    "AVERAGE(1E15,1,-1E15)",
];

#[test]
fn functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    // ODS keeps a number with 15 digits, and this input has more.
    let found = common::differences(
        INPUTS,
        TABLE,
        KNOWN,
        &[],
        &[],
        &["ROUND(502458821290627.3,2)", "IFERROR(#REF!,1)"],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
