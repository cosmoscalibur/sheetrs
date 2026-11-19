//! The functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::CellPos;
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

mod common;
use common::{FORMULA_COLUMN, same, workbook};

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
    let workbook = workbook()?;
    let table = fs::read_to_string(TABLE)?;
    let inputs = fs::read_to_string(INPUTS)?;
    let names = ["N1"];
    let mut differences = Vec::new();
    let inputs: Vec<&str> = inputs.lines().filter(|l| !l.trim().is_empty()).collect();
    for (index, (input, line)) in inputs.into_iter().zip(table.lines()).enumerate() {
        let observed = line.rsplit('\t').next().unwrap_or_default();
        if KNOWN.contains(&input) {
            continue;
        }
        let Ok(expression) = parse(input, Dialect::Ooxml, Context { names: &names }) else {
            differences.push(format!("{input:?}: not read"));
            continue;
        };
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: CellPos {
                row: u32::try_from(index)?,
                col: FORMULA_COLUMN,
            },
        };
        let value = evaluate(&expression, &site);
        // The same formula in the grammar of ODS is calculated alike.
        let ods = sheetrs_formula::print(&expression, Dialect::OpenFormula);
        match parse(&ods, Dialect::OpenFormula, Context { names: &names }) {
            Ok(again) if evaluate(&again, &site) == value => {}
            // ODS keeps a number with 15 digits, and this input has more.
            _ if input == "ROUND(502458821290627.3,2)" => {}
            _ => differences.push(format!("{input:?} in ODS as {ods:?} differs")),
        }
        if !same(&value, observed) {
            differences.push(format!(
                "{input:?}: oracle {observed}, calculated {value:?}"
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
