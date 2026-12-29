//! The mathematical functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{CellPos, DateSystem, ErrorKind, Value};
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

#[test]
fn mathematical_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "math")?;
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

/// Each formula and the number that the oracle saves for it: the sign of a zero is part of it.
const ZEROS: [(&str, &str); 23] = [
    ("PRODUCT(-1,0)", "0"),
    ("(-1*0)^1", "-0"),
    ("POWER(-1*0,3)", "-0"),
    ("(-1*0)^2", "0"),
    ("_xlfn.CEILING.MATH(-1*0)", "0"),
    ("_xlfn.FLOOR.MATH(-1*0)", "0"),
    ("_xlfn.CEILING.PRECISE(-1*0)", "0"),
    ("CEILING(-1*0,1)", "0"),
    ("FLOOR(-0.5,-1)", "-0"),
    ("MAX(0,-1*0)", "-0"),
    ("MAX(-1*0,0)", "0"),
    ("MIN(0,-1*0)", "-0"),
    ("MIN(-1*0,0)", "0"),
    ("MAXA(-1*0,0)", "0"),
    ("MINA(0,-1*0)", "-0"),
    ("MODE(-1*0,0)", "0"),
    ("MMULT(-1*0,1)", "0"),
    ("LCM(-1*0)", "0"),
    ("GCD(-1*0)", "-0"),
    ("NPER(0,1,-1*0)", "0"),
    ("CRITBINOM(-1*0,-1*0,1)", "0"),
    ("IMREAL(-1*0)", "0"),
    ("_xlfn.BITAND(-1*0,1)", "0"),
];

/// Each formula of the two-argument `CEILING` and `FLOOR` of XLSX and what the oracle gives.
const NEGATIVE_STEPS: [(&str, &str); 5] = [
    ("CEILING(-2.5,-2)", "-4"),
    ("CEILING(-2.5,2)", "-2"),
    ("CEILING(-0.5,-1)", "-1"),
    ("FLOOR(-2.5,-2)", "-2"),
    ("FLOOR(-2.5,2)", "-4"),
];

/// The formulas of XLSX that do not give the number that is written.
fn other_than_written(cases: &[(&str, &str)]) -> Result<Vec<String>, Box<dyn StdError>> {
    let workbook = common::workbook(&[], DateSystem::Date1900)?;
    let mut differences = Vec::new();
    for (input, observed) in cases {
        let context = Context {
            names: &[],
            sheets: None,
        };
        let expression =
            parse(input, Dialect::Ooxml, context).map_err(|error| format!("{input}: {error:?}"))?;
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
        if !matches!(value, Value::Number(number) if number.to_string() == *observed) {
            differences.push(format!("{input}: oracle {observed}, calculated {value:?}"));
        }
    }
    Ok(differences)
}

#[test]
fn zeros_have_the_sign_that_the_oracle_saves() -> Result<(), Box<dyn StdError>> {
    let found = other_than_written(&ZEROS)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn a_negative_step_turns_the_direction_of_ceiling_and_floor() -> Result<(), Box<dyn StdError>> {
    let found = other_than_written(&NEGATIVE_STEPS)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// Among the zeros of a range the first cell gives `MAX` and `MIN` its sign, and `XMATCH` finds
/// `-0` as `0`.
#[test]
fn the_first_of_the_zeros_of_a_range_gives_the_extreme_its_sign() -> Result<(), Box<dyn StdError>> {
    let workbook = common::workbook(&[("=-1*0", "n:-0"), ("=0", "n:0")], DateSystem::Date1900)?;
    for (input, observed) in [
        ("D1", "-0"),
        ("MAX(D1:D2)", "-0"),
        ("MIN(D1:D2)", "-0"),
        ("SUBTOTAL(4,D1:D2)", "-0"),
        ("_xlfn.XMATCH(0,D1:D2)", "1"),
    ] {
        let context = Context {
            names: &[],
            sheets: None,
        };
        let expression =
            parse(input, Dialect::Ooxml, context).map_err(|error| format!("{input}: {error:?}"))?;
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
        assert!(
            matches!(value, Value::Number(n) if n.to_string() == observed),
            "{input}: {value:?}"
        );
    }
    Ok(())
}

#[test]
fn degenerate_arguments_give_what_the_office_gives() -> Result<(), String> {
    let workbook =
        common::workbook(&[], DateSystem::Date1900).map_err(|error| error.to_string())?;
    for (input, observed) in [
        ("CHISQDIST(3,2)", "0.77686983985157"),
        ("ZTEST(0,-1,0)", "Err:502"),
        ("GEOMEAN(0,-1)", "Err:502"),
        ("GEOMEAN(-1,0)", "0"),
        ("TTEST({1,2},{3,4},3,1)", "Err:502"),
        ("_xlfn.LOGNORM.DIST(0,0,1,1)", "0"),
        ("_xlfn.LOGNORM.DIST(0,0,1,0)", "Err:502"),
        ("_xlfn.EXPON.DIST(-1,1,0)", "0"),
        ("NPER(1,0,0,0)", "0"),
        ("NPER(0,0,5,-5)", "0"),
        ("SERIESSUM(0,-1,0,5)", "0"),
        ("SERIESSUM(0,-1,1,{5,7})", "0"),
        ("XNPV(0.1,{-1},{1})", "Err:502"),
        ("DISC(0,1,1,1)", "Err:502"),
        ("YIELDDISC(0,1,1,1)", "Err:502"),
        ("TBILLYIELD(40000,40000,98)", "Err:502"),
    ] {
        let context = Context {
            names: &[],
            sheets: None,
        };
        let expression =
            parse(input, Dialect::Ooxml, context).map_err(|error| format!("{input}: {error:?}"))?;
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
        let same = match (&value, observed.parse::<f64>()) {
            (Value::Number(number), Ok(expected)) => (number - expected).abs() < 1e-12,
            (Value::Error(ErrorKind::Other(code)), Err(_)) => &**code == observed,
            _ => false,
        };
        assert!(same, "{input}: {value:?}");
    }
    Ok(())
}
