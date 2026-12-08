//! A recalculation gives, to the formulas of the tables of the oracle, what the oracle calculated:
//! the formulas read each other (column `D` of the workbook), so the order matters.

use std::error::Error as StdError;
use std::fs;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, DateSystem, Value, ValueRef};
use sheetrs_testkit::tolerance;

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
        (Value::Text(text), Some(("s", expected))) => &**text == expected,
        (Value::Error(kind), Some(("e", rest))) => rest
            .split_once(':')
            .is_some_and(|(_, text)| text == kind.as_text()),
        _ => false,
    }
}

#[test]
fn tables_calculate_reading_order() -> Result<(), Box<dyn StdError>> {
    let mut checked = 0;
    // For each entry of `EXACT` and `IGNORED`: the inputs it holds out and whether all of them are
    // calculated as the oracle does.
    let mut held_out: std::collections::BTreeMap<&str, (usize, bool)> =
        std::collections::BTreeMap::new();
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
                now: Clock::Fixed(46_000.5),
                all: false,
            },
        )?;
        let sheet = workbook.sheets().next().ok_or("no sheet")?;
        let mut differences = Vec::new();
        for (row, (input, observed)) in pairs.iter().enumerate() {
            let entry = EXACT
                .iter()
                .find(|exact| *exact == input)
                .or_else(|| IGNORED.iter().find(|ignored| input.starts_with(**ignored)));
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
            if let Some(entry) = entry {
                let held = held_out.entry(entry).or_insert((0, true));
                held.0 += 1;
                held.1 &= is(&value, observed, input);
                continue;
            }
            checked += 1;
            if !is(&value, observed, input) {
                differences.push(format!(
                    "{input:?}: oracle {observed}, calculated {value:?}"
                ));
            }
            // A row of the table of exceptions says the units of the last place of its case.
            let distance = match (&value, observed.split_once(':')) {
                (Value::Number(n), Some(("n", text))) => text
                    .parse::<f64>()
                    .ok()
                    .and_then(|oracle| tolerance::ulps(*n, oracle)),
                _ => None,
            };
            for exception in tolerance::rows_of_case(input) {
                if distance.unwrap_or(0) != exception.ulps {
                    differences.push(format!(
                        "{input:?}: the row of {} in numeric_tolerances.tsv says {} units of the last place and the case has {}",
                        exception.function,
                        exception.ulps,
                        distance.unwrap_or(0),
                    ));
                }
            }
        }
        assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    }
    // An entry that holds out no input, or only inputs that are calculated as the oracle does, leaves
    // its list.
    let stale: Vec<&str> = EXACT
        .iter()
        .chain(IGNORED)
        .filter(|entry| held_out.get(*entry).is_none_or(|(_, all_alike)| *all_alike))
        .copied()
        .collect();
    assert!(stale.is_empty(), "held out without a difference: {stale:?}");
    assert!(checked > 1000);
    Ok(())
}

/// The inputs that the parser does not read, which have an error of the oracle of their own: stage M2.
const EXACT: &[&str] = &["1,2", "\"a"];

/// The inputs that the evaluation tests do not calculate as the oracle does, which they list with
/// the stage that closes each; a recalculation gives them the same value. Those that start with
/// one of these are not compared.
const IGNORED: &[&str] = &[
    "CHAR(",
    "TEXT(0,\"0.00;-0.00;zero\")",
    "VALUE(\"",
    "\"1/2\"",
    "\"$-1\"",
    "\"1$\"",
    "MATCH(2,A1:A5,-1)",
    "HLOOKUP(\"w\"",
    "DAYS360(-2147483648",
    "DAYS360(2147483647",
    "_xlfn.LET(x,A1,_xlfn.LET",
];
