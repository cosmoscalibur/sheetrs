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
fn table_formulas_that_read_each_other_calculate_as_the_oracle_does()
-> Result<(), Box<dyn StdError>> {
    let open_defects = open_defects();
    let mut checked = 0;
    // The open defects that are calculated as the oracle does.
    let mut alike: Vec<String> = Vec::new();
    let mut open_defects_seen: Vec<String> = Vec::new();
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
            let entry = open_defects.iter().find(|held| *held == input);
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
            if entry.is_some() {
                open_defects_seen.push((*input).to_owned());
                if is(&value, observed, input) {
                    alike.push((*input).to_owned());
                }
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
    // An entry that is not in a table, or that is calculated as the oracle does, leaves its list.
    let absent: Vec<&&str> = open_defects
        .iter()
        .filter(|entry| !open_defects_seen.iter().any(|held| held == **entry))
        .collect();
    assert!(
        absent.is_empty(),
        "an open defect that is not in a table: {absent:?}"
    );
    assert!(
        alike.is_empty(),
        "an open defect calculated as the oracle: {alike:?}"
    );
    assert!(checked > 1000);
    Ok(())
}

/// The parser does not read them, and the oracle has an error of its own for each.
const TEXTS_THE_PARSER_REJECTS: &[&str] = &["1,2", "\"a"];
/// Dates and currency read from a text; see `docs/specs/formulas/values.md`.
const DATES_AND_CURRENCY_READ_FROM_A_TEXT: &[&str] =
    &["\"1/2\"+1", "\"$-1\"+1", "\"1$\"+1", "VALUE(\"1/2\")"];
/// A line feed written by `CHAR(10)`.
const CHAR_OF_A_LINE_FEED: &[&str] = &["CHAR(10)"];
/// A format of text with letters that are not quoted, which the localization writes; see
/// `docs/specs/formulas/text.md`.
const TEXT_FORMAT_WITH_UNQUOTED_LETTERS: &[&str] = &["TEXT(0,\"0.00;-0.00;zero\")"];
/// The position of a value in a list out of order depends on how the oracle halves it.
const POSITION_IN_A_LIST_OUT_OF_ORDER: &[&str] =
    &["HLOOKUP(\"w\",H1:K4,2,TRUE)", "MATCH(2,A1:A5,-1)"];
/// A `LET` that binds a name that an outer `LET` binds.
const LET_BINDING_A_NAME_OF_AN_OUTER_LET: &[&str] = &["_xlfn.LET(x,A1,_xlfn.LET(x,2,x)+x)"];
/// The oracle counts the days of the extreme dates in 32 bits.
const DAYS360_OF_EXTREME_DATES: &[&str] =
    &["DAYS360(-2147483648,2147483647)", "DAYS360(2147483647,1)"];

/// Every input that is not calculated as the oracle does: the evaluation tests list them and a
/// recalculation gives them the same value.
fn open_defects() -> Vec<&'static str> {
    [
        TEXTS_THE_PARSER_REJECTS,
        DATES_AND_CURRENCY_READ_FROM_A_TEXT,
        CHAR_OF_A_LINE_FEED,
        TEXT_FORMAT_WITH_UNQUOTED_LETTERS,
        POSITION_IN_A_LIST_OUT_OF_ORDER,
        LET_BINDING_A_NAME_OF_AN_OUTER_LET,
        DAYS360_OF_EXTREME_DATES,
    ]
    .concat()
}
