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
            if EXACT.contains(input) || IGNORED.iter().any(|ignored| input.starts_with(ignored)) {
                continue;
            }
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
    assert!(checked > 1000);
    Ok(())
}

/// The inputs that the parser does not read, which have an error of the oracle of their own, and
/// those that call a function that comes in a later batch: stage M2. `(1` is incomplete: the oracle
/// closes the parenthesis, and the engine gives `Err:508` and leaves the text as it is.
const EXACT: &[&str] = &[
    "(1",
    "1+*2",
    ")",
    "1 2",
    "1,2",
    "\"a",
    "#REF! A1",
    "A1 #REF!",
    "A1:#REF!",
    "NOT(1,2)",
    "ISERROR(1,2)",
    "ISNA(1,2)",
    "N(1,2)",
];

/// The inputs that the evaluation tests do not calculate as the oracle does, which they list with
/// the stage that closes each; a recalculation gives them the same value. Those that start with
/// one of these are not compared.
const IGNORED: &[&str] = &[
    "CHAR(",
    "TEXT(43831,\"yyyy-mm-dd\")",
    "TEXT(43831,\"dd/mm/yyyy\")",
    "TEXT(43831,\"mmmm\")",
    "TEXT(0.5,\"hh:mm\")",
    "TEXT(0,\"0.00;-0.00;zero\")",
    "VALUE(\"",
    "\"1/2\"",
    "\"$1\"",
    "\"1:30\"",
    "\"2020",
    "\"1,000\"",
    "\"(1)\"",
    "\"-$1\"",
    "\"$-1\"",
    "\"1$\"",
    "\"é\"",
    "\"ä\"",
    "1+4E-15",
    "ROW(#REF!)",
    "SUM(G1,#N/A)",
    "IFERROR(NOSUCH",
    "SUM(1E15",
    "AVERAGE(1E15",
    "MATCH(3,{1,2,3,2,5}",
    "MATCH(\"a\",{1,\"a\",2}",
    "MATCH(2,A1:A5,-1)",
    "HLOOKUP(\"w\"",
    "YEAR(2147483647)",
    "MONTH(2147483647)",
    "DAYS360(-2147483648",
    "DAYS360(2147483647",
    "N1",
    "_xlfn.LET(x,A1,_xlfn.LET",
    "123456789",
    "9007199254740993",
    "12345678901234567",
    "1.2345678901234567",
];
