//! The mathematical functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{CellPos, DateSystem};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/math_observations.tsv"
);

/// The inputs this stage does not calculate as the oracle does, with the cause of each;
/// see `docs/specs/formulas/values.md`.
/// A multinomial whose sum is 171 or more, and the limit above which the oracle refuses one.
const MULTINOMIAL_OF_A_SUM_OF_171_OR_MORE: &[&str] = &[
    "MULTINOMIAL(1E10)",
    "MULTINOMIAL(1E300)",
    "MULTINOMIAL(1,171)",
    "MULTINOMIAL(1,172)",
    "MULTINOMIAL(1,200)",
    "MULTINOMIAL(1,500)",
    "MULTINOMIAL(1,1000)",
    "MULTINOMIAL(1,1E5)",
    "MULTINOMIAL(1,1E6)",
];

#[test]
fn mathematical_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(
        INPUTS,
        TABLE,
        MULTINOMIAL_OF_A_SUM_OF_171_OR_MORE,
        &[],
        &[],
        &[],
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The functions that `LibreOffice` names without a prefix in ODS, probed through an ODS file.
const NATIVE_TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/native_rounding_observations.tsv"
);

#[test]
fn native_rounding_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(NATIVE_TABLE)?;
    let workbook = common::workbook(&[], DateSystem::Date1900)?;
    let mut differences = Vec::new();
    for line in table.lines() {
        let Some((input, observed)) = line.split_once('\t') else {
            continue;
        };
        let expression = parse(
            input,
            Dialect::OpenFormula,
            Context {
                names: &[],
                sheets: None,
            },
        )
        .map_err(|error| format!("{input}: {error:?}"))?;
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: CellPos {
                row: 0,
                col: common::FORMULA_COLUMN,
            },
            now: common::NOW,
            resolver: None,
        };
        let value = evaluate(&expression, &site);
        if !common::same_at(&value, observed, "", &mut None) {
            differences.push(format!("{input}: oracle {observed}, calculated {value:?}"));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
