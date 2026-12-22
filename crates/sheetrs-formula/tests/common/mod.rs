//! What the tests of the evaluator share: the workbook of the oracle and the comparison with what
//! it observed.

use std::error::Error as StdError;
use std::fs;
use std::path::Path;

use sheetrs_core::{CellPos, DateSystem, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};
use sheetrs_testkit::{defects, tolerance};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// The moment of the calculations of the tests, as a serial date: a day of 2026, the year of the
/// observations, which a date written without a year takes.
pub const NOW: f64 = 46_200.5;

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

/// A line for each row of `numeric_tolerances.tsv` for `input` that does not say the units of the last place
/// that `distance` is.
fn stale_tolerance_rows(input: &str, distance: Option<u64>) -> Vec<String> {
    tolerance::rows_of_case(input)
        .filter(|row| distance.unwrap_or(0) != row.ulps)
        .map(|row| {
            format!(
                "{input:?}: the row of {} in numeric_tolerances.tsv says {} units of the last place and the case has {}",
                row.function,
                row.ulps,
                distance.unwrap_or(0),
            )
        })
        .collect()
}

/// The open defects of a table of the oracle, from the files of three sets: the inputs calculated otherwise
/// than the oracle does, those that the parser does not read, and those that ODS does not read again as the same.
struct Defects {
    differing: Vec<String>,
    unparsed: Vec<String>,
    different_in_ods: Vec<String>,
}

impl Defects {
    fn of(set: &str) -> Result<Self, Box<dyn StdError>> {
        let data = Path::new(DATA);
        let mut unparsed = defects::rows(data, &format!("{set}_unparsed"))?;
        unparsed.sort();
        Ok(Self {
            differing: defects::rows(data, set)?,
            unparsed,
            different_in_ods: defects::rows_named(
                data,
                &format!("{set}_ods_changed_by_the_office_"),
            )?,
        })
    }
}

/// Calculates every input of a table of the oracle where the oracle did, in the grammar of XLSX and
/// of ODS, and lists the inputs whose value is not the observed one. The inputs of the files
/// `<set>_open_defects_*.tsv` are skipped, and one of them that is calculated as the oracle fails (within
/// the tolerance of `numeric_tolerances.tsv` for its function). The inputs that the parser does not read
/// are exactly those of `<set>_unparsed_open_defects_*.tsv`, and those of
/// `<set>_ods_changed_by_the_office_*.tsv` are exactly the ones not read again as the same in ODS, where the
/// office writes and reads them the same way.
pub fn differences(inputs: &str, table: &str, set: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    differences_in(DateSystem::Date1900, inputs, table, set)
}

/// [`differences`] on a workbook in a date system.
pub fn differences_in(
    system: DateSystem,
    inputs: &str,
    table: &str,
    set: &str,
) -> Result<Vec<String>, Box<dyn StdError>> {
    let Defects {
        differing,
        unparsed,
        different_in_ods,
    } = Defects::of(set)?;
    let table = fs::read_to_string(table)?;
    let inputs = fs::read_to_string(inputs)?;
    let inputs: Vec<&str> = inputs.lines().filter(|l| !l.trim().is_empty()).collect();
    let observations: Vec<&str> = table
        .lines()
        .map(|line| line.rsplit('\t').next().unwrap_or_default())
        .collect();
    assert_eq!(
        inputs.len(),
        observations.len(),
        "every input has one observation, and every observation one input"
    );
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
        let is_open_defect = differing.iter().any(|row| row == input);
        // The text as the reader of XLSX keeps it: a `#REF!` that is a name not found is `#ref!`.
        let loaded = sheetrs_formula::loaded_ooxml(input);
        let Ok(expression) = parse(&loaded, Dialect::Ooxml, context) else {
            if !is_open_defect {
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
        let mut ods_reads_again = false;
        match parse(&ods, Dialect::OpenFormula, context) {
            Ok(again) if evaluate(&again, &site) == value => ods_reads_again = true,
            _ if different_in_ods.iter().any(|row| row == input) => {}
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
        differences.extend(stale_tolerance_rows(input, distance));
        if is_open_defect {
            // A differing input is calculated otherwise than the oracle does; once it is not, it
            // leaves the list.
            let calculated_as_the_oracle = differences.len() == before;
            differences.truncate(before);
            if calculated_as_the_oracle {
                differences.push(format!(
                    "{input:?} is listed as differing and is calculated as the oracle"
                ));
            }
        }
        // An input listed in `different_in_ods` that reads again in ODS leaves the list.
        if ods_reads_again && different_in_ods.iter().any(|row| row == input) {
            differences.push(format!(
                "{input:?} is listed as differing in ODS and reads again as {ods:?}"
            ));
        }
    }
    not_read.sort_unstable();
    if not_read != unparsed {
        differences.push(format!("not read: {not_read:?}, expected {unparsed:?}"));
    }
    for row in differing.iter().chain(&different_in_ods) {
        if !pairs.iter().any(|(input, _)| input == row) {
            differences.push(format!(
                "{row:?} is listed as an open defect and is not an input"
            ));
        }
    }
    Ok(differences)
}
