//! A text read as a number follows the conversion that the application is set to: the cells of
//! `conversion_observations.tsv`, which `observe_conversion.py` writes from the oracle for each
//! setting, are calculated by the engine under the same setting.
//!
//! The setting is one value of the process, so everything that depends on it is one test.

use std::collections::BTreeMap;
use std::path::Path;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_formula::{StringConversion, TextConversion, set_text_conversion};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");
const TABLE: &str = include_str!("../../sheetrs-testkit/data/conversion_observations.tsv");

fn unescaped(text: &str) -> String {
    text.replace("\\t", "\t").replace("\\\\", "\\")
}

fn formula(text: String) -> Cell {
    Cell {
        value: Value::Empty,
        formula: Some(Formula::Text(text)),
        stale: true,
    }
}

fn shown(value: &Value) -> String {
    match value {
        Value::Number(number) => format!("n:{:016x}", number.to_bits()),
        Value::EmptyResult | Value::Empty => format!("n:{:016x}", 0.0_f64.to_bits()),
        Value::Bool(flag) => format!("n:{:016x}", f64::from(u8::from(*flag)).to_bits()),
        Value::Text(text) => format!("s:{text}"),
        Value::Error(kind) => format!("e:{}", kind.as_text()),
    }
}

fn escaped(text: &str) -> String {
    text.replace('\\', "\\\\").replace('\t', "\\t")
}

/// A cell of the table of one setting: the mode, the text and the formula.
type OpenCell = (u8, String, String);

/// The cells that differ from the oracle by one unit of the last place, from the files
/// `conversion_open_defects_*.tsv` (one for each cause); see `docs/specs/formulas/values.md`.
fn open_defects() -> Result<Vec<OpenCell>, Box<dyn std::error::Error>> {
    sheetrs_testkit::defects::rows(Path::new(DATA), "conversion")?
        .into_iter()
        .map(|row| {
            let fields: Vec<&str> = row.split('\t').collect();
            let [mode, text, formula] = fields[..] else {
                return Err(format!("not a row: {row:?}").into());
            };
            Ok((mode.parse()?, text.to_owned(), formula.to_owned()))
        })
        .collect()
}

/// The lines of the table of one setting, as (text, formula, result).
type Group = Vec<(String, String, String)>;

fn settings() -> BTreeMap<(u8, bool), Group> {
    let mut groups: BTreeMap<(u8, bool), Group> = BTreeMap::new();
    for line in TABLE.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [mode, empty, text, formula, result] = fields[..] else {
            panic!("conversion_observations.tsv: {line:?}");
        };
        groups
            .entry((mode.parse().expect("mode"), empty == "1"))
            .or_default()
            .push((unescaped(text), formula.to_owned(), result.to_owned()));
    }
    groups
}

#[test]
fn text_conversion_follows_the_setting() -> TestResult {
    let open_defects = open_defects()?;
    let mut found = Vec::new();
    for ((mode, empty_as_zero), group) in settings() {
        set_text_conversion(TextConversion {
            mode: match mode {
                0 => StringConversion::Error,
                1 => StringConversion::Zero,
                2 => StringConversion::Unambiguous,
                _ => StringConversion::Locale,
            },
            empty_as_zero,
        });
        let mut texts: Vec<&str> = group.iter().map(|(text, _, _)| text.as_str()).collect();
        texts.dedup();
        let mut formulas: Vec<&str> = Vec::new();
        for (_, text, _) in &group {
            if !formulas.contains(&text.as_str()) {
                formulas.push(text);
            }
        }
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        for (row, text) in texts.iter().enumerate() {
            let row_at = u32::try_from(row)?;
            sheet.set(
                CellPos {
                    row: row_at,
                    col: 0,
                },
                &formula(format!("\"{}\"", text.replace('"', "\"\""))),
            )?;
            for (column, text) in formulas.iter().enumerate() {
                sheet.set(
                    CellPos {
                        row: row_at,
                        col: u32::try_from(column + 1)?,
                    },
                    &formula(
                        text.replace(';', ",")
                            .replace("A1", &format!("A{}", row + 1)),
                    ),
                )?;
            }
        }
        sheet.finish();
        recalculate(
            &mut workbook,
            Options {
                now: Clock::Fixed(45_000.0),
                all: true,
            },
        )?;
        let view = workbook.sheets().next().ok_or("no sheet")?;
        let mut line = 0;
        for (row, text) in texts.iter().enumerate() {
            for (column, expression) in formulas.iter().enumerate() {
                let pos = CellPos {
                    row: u32::try_from(row)?,
                    col: u32::try_from(column + 1)?,
                };
                let ours = view.get(pos).map_or_else(
                    || "empty".to_owned(),
                    |cell| escaped(&shown(&cell.to_cell().value)),
                );
                let theirs = &group[line].2;
                if open_defects
                    .iter()
                    .any(|(open_mode, open_text, open_formula)| {
                        *open_mode == mode && open_text == text && open_formula == expression
                    })
                {
                    // One unit of the last place away, in the one direction that was measured.
                    let bits = |shown: &str| u64::from_str_radix(&shown[2..], 16).ok();
                    assert_eq!(
                        bits(&ours).zip(bits(theirs)).map(|(a, b)| a.abs_diff(b)),
                        Some(1),
                        "{text:?} {expression}: oracle {theirs}, engine {ours}"
                    );
                } else if ours != *theirs {
                    found.push(format!(
                        "mode {mode} empty-as-zero {empty_as_zero} {text:?} {expression}: oracle {theirs}, engine {ours}"
                    ));
                }
                line += 1;
            }
        }
    }
    set_text_conversion(TextConversion::default());
    assert!(
        found.is_empty(),
        "{} differ\n{}",
        found.len(),
        found.join("\n")
    );
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn text_conversion_data_is_what_the_oracle_reads() -> TestResult {
    let script = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../sheetrs-testkit/oracle/observe_conversion.py"
    );
    let output = format!("{}/conversion.tsv", env!("CARGO_TARGET_TMPDIR"));
    let run = std::process::Command::new("python3")
        .args([script, &output])
        .output()?;
    assert!(
        run.status.success(),
        "{}",
        String::from_utf8_lossy(&run.stderr)
    );
    assert_eq!(std::fs::read_to_string(output)?, TABLE);
    Ok(())
}
