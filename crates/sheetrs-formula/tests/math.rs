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

/// The inputs this stage does not calculate as the oracle does, with the stage that closes each;
/// see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // A multinomial whose sum is 171 or more, and the limit above which the oracle refuses one: M4.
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

/// [`differences`] where a number of an input that starts with one of `libm` may differ from the
/// observed one by up to `LIBM_TOLERANCE` (relative): the last digit of the functions of the
/// library of mathematics depends on the platform that runs the test.
fn differences_libm(
    inputs: &str,
    table: &str,
    known: &[&str],
    libm: &[&str],
) -> Result<Vec<String>, Box<dyn StdError>> {
    let found = common::differences(inputs, table, known, &[], &[], &[])?;
    let tolerated = |line: &str| {
        let Some(rest) = line.strip_prefix('"') else {
            return false;
        };
        let Some((input, tail)) = rest.split_once("\": oracle ") else {
            return false;
        };
        let Some((observed, calculated)) = tail.split_once(", calculated Number(") else {
            return false;
        };
        let (Some(observed), Some(calculated)) = (
            observed
                .strip_prefix("n:")
                .and_then(|n| n.parse::<f64>().ok()),
            calculated
                .strip_suffix(')')
                .and_then(|n| n.parse::<f64>().ok()),
        ) else {
            return false;
        };
        libm.iter().any(|name| input.starts_with(name)) && within_one_ulp(observed, calculated)
    };
    Ok(found.into_iter().filter(|line| !tolerated(line)).collect())
}

/// Whether two numbers are the same or neighbours among the doubles: the difference that the
/// functions of the library of mathematics may have between platforms, because the oracle's result
/// depends on the version of glibc it links.
fn within_one_ulp(a: f64, b: f64) -> bool {
    if a.is_sign_negative() != b.is_sign_negative() {
        return a.abs().to_bits() == 0 && b.abs().to_bits() == 0;
    }
    a.to_bits().abs_diff(b.to_bits()) <= 1
}

/// The functions whose last digit comes from the library of mathematics of the platform.
const LIBM: &[&str] = &[
    "COSH(",
    "SINH(",
    "TANH(",
    "_xlfn.COTH(",
    "_xlfn.CSCH(",
    "_xlfn.SECH(",
    "EXP(",
    "COS(",
    "SIN(",
    "TAN(",
    "_xlfn.COT(",
    "_xlfn.CSC(",
    "_xlfn.SEC(",
    "ACOS(",
    "ASIN(",
    "ATAN(",
    "ATAN2(",
    "ASINH(",
    "ACOSH(",
    "ATANH(",
    "_xlfn.ACOT(",
    "_xlfn.ACOTH(",
    "LOG(",
    "LOG10(",
];

#[test]
fn mathematical_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let found = differences_libm(INPUTS, TABLE, KNOWN, LIBM)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The functions that `LibreOffice` names without a prefix in ODS, probed through an ODS file.
const NATIVE_TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/native_rounding_observations.tsv"
);

#[test]
fn native_rounding_functions_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(NATIVE_TABLE)?;
    let workbook = common::workbook(&[], DateSystem::Date1900)?;
    let mut differences = Vec::new();
    for line in table.lines() {
        let Some((input, observed)) = line.split_once('\t') else {
            continue;
        };
        let expression = parse(input, Dialect::OpenFormula, Context { names: &[] })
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
        if !common::same(&value, observed) {
            differences.push(format!("{input}: oracle {observed}, calculated {value:?}"));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
