//! What the tests of the evaluator share: the workbook of the oracle and the comparison with what
//! it observed.

use std::error::Error as StdError;

use std::fs;

use sheetrs_core::{CellPos, DateSystem, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};
use sheetrs_testkit::tolerance;

/// The moment of the calculations of the tests, as a serial date.
pub const NOW: f64 = 46_000.5;

/// The column of the formulas in the workbook of the oracle.
pub const FORMULA_COLUMN: u32 = 3;

/// The workbook of the oracle, with `formulas` (input and observation) in column `D`.
pub fn workbook(
    formulas: &[(&str, &str)],
    system: DateSystem,
) -> Result<Workbook, Box<dyn StdError>> {
    sheetrs_testkit::formulas::fixture(formulas, system, true)
}

/// What the oracle reports for a boolean is a number, so a boolean matches `n:0` and `n:1`. A number
/// is the observed one to the bit, or as near as the tolerance approved for the functions of
/// `input` (`sheetrs_testkit::tolerance`). The units of the last place of a number that is not the
/// observed one are returned in `distance`.
pub fn same_at(value: &Value, observed: &str, input: &str, distance: &mut Option<u64>) -> bool {
    let number = |text: &str| text.parse::<f64>().ok();
    match (value, observed.split_once(':')) {
        (Value::Number(n), Some(("n", text))) => number(text).is_some_and(|o| {
            let ulps = tolerance::ulps(*n, o);
            *distance = ulps;
            ulps.is_some_and(|u| u <= tolerance::allowed(input))
        }),
        (Value::Bool(flag), Some(("n", text))) => number(text) == Some(f64::from(u8::from(*flag))),
        (Value::Text(t), Some(("s", text))) => **t == text.replace("\\n", "\n"),
        (Value::Error(kind), Some(("e", rest))) => rest
            .split_once(':')
            .is_some_and(|(_, e)| e == kind.as_text()),
        _ => false,
    }
}

/// Calculates every input of a table of the oracle where the oracle did, in the grammar of XLSX and
/// of ODS, and lists the inputs whose value is not the observed one. `known` are skipped, so are
/// the calls of the functions in `known_calls` (`TEXT(`), the inputs that the parser does not read
/// are exactly `unread`, and `ods_differs` are not read again in ODS.
pub fn differences(
    inputs: &str,
    table: &str,
    known: &[&str],
    known_calls: &[&str],
    unread: &[&str],
    ods_differs: &[&str],
) -> Result<Vec<String>, Box<dyn StdError>> {
    differences_in(
        DateSystem::Date1900,
        inputs,
        table,
        known,
        known_calls,
        unread,
        ods_differs,
    )
}

/// [`differences`] on a workbook in a date system.
pub fn differences_in(
    system: DateSystem,
    inputs: &str,
    table: &str,
    known: &[&str],
    known_calls: &[&str],
    unread: &[&str],
    ods_differs: &[&str],
) -> Result<Vec<String>, Box<dyn StdError>> {
    let skips = Skips {
        known,
        known_calls,
        unread,
        ods_differs,
        stale_known_fails: true,
    };
    differences_skipping(system, inputs, table, &skips)
}

/// [`differences`] for the functions of the library of mathematics, whose known inputs are the
/// ones that differ on some platform: one that is calculated as the oracle on this platform stays
/// in the list.
pub fn differences_on_platforms(
    inputs: &str,
    table: &str,
    known: &[&str],
) -> Result<Vec<String>, Box<dyn StdError>> {
    let skips = Skips {
        known,
        known_calls: &[],
        unread: &[],
        ods_differs: &[],
        stale_known_fails: false,
    };
    differences_skipping(DateSystem::Date1900, inputs, table, &skips)
}

/// The inputs that a comparison does not hold to the oracle.
struct Skips<'a> {
    known: &'a [&'a str],
    known_calls: &'a [&'a str],
    unread: &'a [&'a str],
    ods_differs: &'a [&'a str],
    /// Whether a known input that is calculated as the oracle is a difference of its own.
    stale_known_fails: bool,
}

fn differences_skipping(
    system: DateSystem,
    inputs: &str,
    table: &str,
    skips: &Skips<'_>,
) -> Result<Vec<String>, Box<dyn StdError>> {
    let Skips {
        known,
        known_calls,
        unread,
        ods_differs,
        stale_known_fails,
    } = *skips;
    let table = fs::read_to_string(table)?;
    let inputs = fs::read_to_string(inputs)?;
    let inputs: Vec<&str> = inputs.lines().filter(|l| !l.trim().is_empty()).collect();
    let observations: Vec<&str> = table
        .lines()
        .map(|line| line.rsplit('\t').next().unwrap_or_default())
        .collect();
    let pairs: Vec<(&str, &str)> = inputs
        .iter()
        .copied()
        .zip(observations.iter().copied())
        .collect();
    let workbook = workbook(&pairs, system)?;
    let names = ["N1"];
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let mut differences = Vec::new();
    let mut not_read = Vec::new();
    for (index, (input, observed)) in pairs.iter().copied().enumerate() {
        let is_known =
            known.contains(&input) || known_calls.iter().any(|call| input.starts_with(call));
        // The text as the reader of XLSX keeps it: a `#REF!` that is a name not found is `#ref!`.
        let loaded = sheetrs_formula::loaded_ooxml(input);
        let Ok(expression) = parse(&loaded, Dialect::Ooxml, context) else {
            if !is_known {
                not_read.push(input);
            }
            continue;
        };
        let before = differences.len();
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: CellPos {
                row: u32::try_from(index)?,
                col: FORMULA_COLUMN,
            },
            now: NOW,
            resolver: None,
        };
        let value = evaluate(&expression, &site);
        let ods = sheetrs_formula::print(&expression, Dialect::OpenFormula);
        match parse(&ods, Dialect::OpenFormula, context) {
            Ok(again) if evaluate(&again, &site) == value => {}
            _ if ods_differs.contains(&input) => {}
            _ => differences.push(format!("{input:?} in ODS as {ods:?} differs")),
        }
        let mut distance = None;
        if !same_at(&value, observed, input, &mut distance) {
            differences.push(format!(
                "{input:?}: oracle {observed}, calculated {value:?}, {} units of the last place, allowed {}",
                distance.map_or_else(|| "incomparable".to_owned(), |ulps| ulps.to_string()),
                tolerance::allowed(input),
            ));
        }
        for row in tolerance::rows_of_case(input) {
            if distance.unwrap_or(0) != row.ulps {
                differences.push(format!(
                    "{input:?}: the row of {} in numeric_tolerances.tsv says {} units of the last place and the case has {}",
                    row.function,
                    row.ulps,
                    distance.unwrap_or(0),
                ));
            }
        }
        if is_known {
            // A known input is calculated otherwise than the oracle does; once it is not, it
            // leaves the list.
            let calculated_as_the_oracle = differences.len() == before;
            differences.truncate(before);
            if calculated_as_the_oracle && stale_known_fails {
                differences.push(format!(
                    "{input:?} is listed as known and is calculated as the oracle"
                ));
            }
        }
    }
    if not_read != unread {
        differences.push(format!("not read: {not_read:?}, expected {unread:?}"));
    }
    Ok(differences)
}
