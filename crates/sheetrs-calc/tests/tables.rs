//! A recalculation gives, to the formulas of the tables of the oracle, what the oracle calculated:
//! the formulas read each other (column `D` of the workbook), so the order matters.

use std::error::Error as StdError;
use std::fs;
use std::path::Path;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, DateSystem, Value, ValueRef};
use sheetrs_testkit::{defects, tolerance};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// The tables whose formulas are calculated.
const TABLES: &[(&str, &str)] = &[
    ("eval_inputs.txt", "eval_observations.tsv"),
    ("call_inputs.txt", "call_observations.tsv"),
    ("text_inputs.txt", "text_observations.tsv"),
    ("lookup_inputs.txt", "lookup_observations.tsv"),
    ("criteria_inputs.txt", "criteria_observations.tsv"),
    ("date_inputs.txt", "date_observations.tsv"),
    ("format_inputs.txt", "format_observations.tsv"),
];

/// Whether a value is what a line of a table of the oracle says for `input`, to the bit or within
/// the tolerance approved for its functions; a boolean is a number there.
fn is(value: &Value, observed: &str, input: &str) -> bool {
    match (value, observed.split_once(':')) {
        (Value::Number(n), Some(("n", text))) => text.parse::<f64>().is_ok_and(|o| {
            tolerance::ulps(*n, o).is_some_and(|ulps| ulps <= tolerance::allowed(input))
        }),
        (Value::Bool(flag), Some(("n", text))) => {
            text.parse::<f64>().ok() == Some(f64::from(u8::from(*flag)))
        }
        (Value::Text(text), Some(("s", expected))) => **text == expected.replace("\\n", "\n"),
        (Value::Error(kind), Some(("e", rest))) => rest
            .split_once(':')
            .is_some_and(|(_, text)| text == kind.as_text()),
        _ => false,
    }
}

/// A formula of a table, with what the oracle observed for it and what a recalculation of the workbook that holds
/// the formulas of its table gave it.
struct Case {
    input: String,
    observed: String,
    value: Value,
}

/// Recalculates the workbook of each of `TABLES` and gives the value of each of its formulas.
fn recalculated() -> Result<Vec<Case>, Box<dyn StdError>> {
    let mut cases = Vec::new();
    for (inputs, table) in TABLES {
        let inputs = fs::read_to_string(format!("{DATA}/{inputs}"))?;
        let table = fs::read_to_string(format!("{DATA}/{table}"))?;
        let inputs: Vec<&str> = inputs.lines().filter(|l| !l.trim().is_empty()).collect();
        let observed: Vec<&str> = table
            .lines()
            .map(|line| line.rsplit('\t').next().unwrap_or_default())
            .collect();
        let pairs: Vec<(&str, &str)> = inputs
            .iter()
            .copied()
            .zip(observed.iter().copied())
            .collect();
        let mut workbook = sheetrs_testkit::formulas::fixture(&pairs, DateSystem::Date1900, false)?;
        recalculate(
            &mut workbook,
            Options {
                now: Clock::Fixed(46_200.5),
                all: false,
            },
        )?;
        let sheet = workbook.sheets().next().ok_or("no sheet")?;
        for (row, (input, observed)) in pairs.iter().enumerate() {
            let cell = sheet
                .get(CellPos {
                    row: u32::try_from(row)?,
                    col: 3,
                })
                .ok_or("no cell")?;
            let value = match cell.value {
                ValueRef::Empty => Value::Empty,
                ValueRef::Number(n) => Value::Number(n),
                ValueRef::Bool(b) => Value::Bool(b),
                ValueRef::Text(t) => Value::Text(t.into()),
                ValueRef::Error(kind) => Value::Error(kind),
            };
            cases.push(Case {
                input: (*input).to_owned(),
                observed: (*observed).to_owned(),
                value,
            });
        }
    }
    Ok(cases)
}

/// The inputs that are not calculated as the oracle does, from the files `tables_open_defects_*.tsv` (one for
/// each cause); see `docs/specs/formulas/values.md`.
fn open_defects() -> Result<Vec<String>, Box<dyn StdError>> {
    defects::rows(Path::new(DATA), "tables")
}

#[test]
fn table_formulas_that_read_each_other_calculate_as_the_oracle_does()
-> Result<(), Box<dyn StdError>> {
    let open_defects = open_defects()?;
    let cases = recalculated()?;
    let checked: Vec<&Case> = cases
        .iter()
        .filter(|case| !open_defects.contains(&case.input))
        .collect();
    let differences: Vec<String> = checked
        .iter()
        .filter(|case| !is(&case.value, &case.observed, &case.input))
        .map(|case| {
            format!(
                "{:?}: oracle {}, calculated {:?}",
                case.input, case.observed, case.value
            )
        })
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert!(checked.len() > 1000);
    Ok(())
}

#[test]
fn the_open_defects_of_the_tables_are_not_calculated_as_the_oracle_does()
-> Result<(), Box<dyn StdError>> {
    let open_defects = open_defects()?;
    let cases = recalculated()?;
    let alike: Vec<&str> = cases
        .iter()
        .filter(|case| {
            open_defects.contains(&case.input) && is(&case.value, &case.observed, &case.input)
        })
        .map(|case| case.input.as_str())
        .collect();
    assert!(
        alike.is_empty(),
        "an open defect calculated as the oracle: {alike:?}"
    );
    Ok(())
}

#[test]
fn every_open_defect_of_the_tables_is_a_formula_of_a_table() -> Result<(), Box<dyn StdError>> {
    let cases = recalculated()?;
    let absent: Vec<String> = open_defects()?
        .into_iter()
        .filter(|entry| !cases.iter().any(|case| &case.input == entry))
        .collect();
    assert!(
        absent.is_empty(),
        "an open defect that is not in a table: {absent:?}"
    );
    Ok(())
}

#[test]
fn a_row_of_the_tolerance_table_says_the_units_of_the_last_place_of_its_case()
-> Result<(), Box<dyn StdError>> {
    let open_defects = open_defects()?;
    let mut differences = Vec::new();
    for case in recalculated()?
        .iter()
        .filter(|case| !open_defects.contains(&case.input))
    {
        let distance = match (&case.value, case.observed.split_once(':')) {
            (Value::Number(n), Some(("n", text))) => text
                .parse::<f64>()
                .ok()
                .and_then(|oracle| tolerance::ulps(*n, oracle)),
            _ => None,
        };
        for exception in tolerance::rows_of_case(&case.input) {
            if distance.unwrap_or(0) != exception.ulps {
                differences.push(format!(
                    "{:?}: the row of {} in numeric_tolerances.tsv says {} units of the last place and the case has {}",
                    case.input,
                    exception.function,
                    exception.ulps,
                    distance.unwrap_or(0),
                ));
            }
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
