//! How far the inputs of the open defects of the formula tables (`bessel_open_defects_last_places.tsv` and the other
//! files of the sets listed in `FAMILIES`) are from what the oracle observed: `open_defect_distance` prints, for each
//! family, how many are the same, within 1 unit of the last place, within 25, farther, or another kind of
//! value; `open_defect_distance same` lists the ones that are the same.

use std::collections::BTreeMap;
use std::fs;
use std::path::Path;

use sheetrs_core::{CellPos, DateSystem, Value};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};
use sheetrs_testkit::defects;
use sheetrs_testkit::tolerance::ulps;

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// The families whose open defects are measured: the prefix of their inputs and observations, which is also the
/// set of their files `<prefix>_open_defects_*.tsv`.
const FAMILIES: &[&str] = &[
    "bessel",
    "bonds",
    "convert",
    "distributions",
    "ets",
    "financial",
    "fourier",
    "math_misc",
    "matrix",
    "options",
    "stats",
    "workbook",
];

fn main() -> Result<(), Box<dyn std::error::Error>> {
    for prefix in FAMILIES {
        let name = prefix;
        let inputs = fs::read_to_string(format!("{DATA}/{prefix}_inputs.txt"))?;
        let table = fs::read_to_string(format!("{DATA}/{prefix}_observations.tsv"))?;
        let known = defects::rows(Path::new(DATA), prefix)?.join("\n");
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
        let workbook = sheetrs_testkit::formulas::fixture(&pairs, DateSystem::Date1900, true)?;
        let mut tally: BTreeMap<&str, usize> = BTreeMap::new();
        for line in known.lines().filter(|l| !l.trim().is_empty()) {
            let Some(index) = inputs.iter().position(|input| *input == line) else {
                *tally.entry("not in the table").or_default() += 1;
                continue;
            };
            let Ok(expression) = parse(
                line,
                Dialect::Ooxml,
                Context {
                    names: &["N1"],
                    sheets: None,
                },
            ) else {
                *tally.entry("not read").or_default() += 1;
                continue;
            };
            let site = Site {
                workbook: &workbook,
                sheet: 0,
                cell: CellPos {
                    row: u32::try_from(index)?,
                    col: 3,
                },
                now: 46_000.5,
                resolver: None,
            };
            let value = evaluate(&expression, &site);
            let class = match (&value, observed[index].split_once(':')) {
                (Value::Number(n), Some(("n", text))) => {
                    match text.parse::<f64>().ok().and_then(|o| ulps(*n, o)) {
                        Some(0) => "same",
                        Some(1) => "1 unit",
                        Some(2..=25) => "2 to 25 units",
                        Some(_) => "more than 25 units",
                        None => "not comparable",
                    }
                }
                (Value::Bool(flag), Some(("n", text))) => {
                    if text.parse::<f64>().ok() == Some(f64::from(u8::from(*flag))) {
                        "same"
                    } else {
                        "other value"
                    }
                }
                (Value::Text(t), Some(("s", text))) => {
                    if **t == text.replace("\\n", "\n") {
                        "same"
                    } else {
                        "other text"
                    }
                }
                (Value::Error(kind), Some(("e", rest))) => {
                    if rest
                        .split_once(':')
                        .is_some_and(|(_, e)| e == kind.as_text())
                    {
                        "same"
                    } else {
                        "other error"
                    }
                }
                _ => "other kind",
            };
            if class == "same" && std::env::args().nth(1).as_deref() == Some("same") {
                println!("SAME\t{name}\t{line}");
            }
            if std::env::args().nth(1).as_deref() == Some("dump")
                && let (Value::Number(n), Some(("n", text))) =
                    (&value, observed[index].split_once(':'))
                && let Some(units) = text.parse::<f64>().ok().and_then(|o| ulps(*n, o))
            {
                println!("DUMP\t{name}\t{units}\t{line}");
            }
            *tally.entry(class).or_default() += 1;
        }
        println!("{name}\t{tally:?}");
    }
    Ok(())
}
