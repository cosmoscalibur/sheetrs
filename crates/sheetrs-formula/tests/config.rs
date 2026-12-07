//! The settings of a document change what its formulas give as they change what the oracle gives:
//! each variant of `config_variants.tsv` is the properties set in the oracle, and the settings that
//! the engine reads from the document.

use std::collections::HashMap;
use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{Cell, CellPos, DateSystem, SearchMode, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const DATA: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/config_data.txt"
);
const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/config_inputs.txt"
);
const VARIANTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/config_variants.tsv"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/config_observations.tsv"
);

/// The inputs that the engine does not calculate as the oracle does, with the stage that closes each.
const KNOWN: &[&str] = &[];

/// Whether a value is the one the oracle observed, a boolean being a number there.
fn same(value: &Value, observed: &str) -> bool {
    match (value, observed.split_once(':')) {
        (Value::Number(n), Some(("n", text))) => text
            .parse::<f64>()
            .is_ok_and(|o| o.to_bits() == n.to_bits()),
        (Value::Bool(flag), Some(("n", text))) => {
            text.parse::<f64>() == Ok(f64::from(u8::from(*flag)))
        }
        (Value::Text(t), Some(("s", text))) => **t == text.replace("\\n", "\n"),
        (Value::Error(kind), Some(("e", rest))) => rest
            .split_once(':')
            .is_some_and(|(_, e)| e == kind.as_text()),
        _ => false,
    }
}

fn column(letters: &str) -> u32 {
    letters
        .bytes()
        .fold(0, |n, b| n * 26 + u32::from(b - b'A' + 1))
        - 1
}

fn workbook() -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    for line in fs::read_to_string(DATA)?.lines().filter(|l| !l.is_empty()) {
        let (address, content) = line.split_once('\t').ok_or("cell line")?;
        let letters: String = address
            .chars()
            .take_while(char::is_ascii_alphabetic)
            .collect();
        let row: u32 = address[letters.len()..].parse()?;
        let value = match content.split_once(':') {
            Some(("s", text)) => Value::Text(text.into()),
            Some((_, number)) => Value::Number(number.parse()?),
            None => return Err("kind".into()),
        };
        sheet.set(
            CellPos {
                row: row - 1,
                col: column(&letters),
            },
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    Ok(book)
}

/// The settings that the properties of a variant set, on top of those of a workbook of XLSX.
fn settings_of(properties: &str) -> Settings {
    let mut settings = Settings::xlsx_absent();
    let (mut wildcards, mut regex) = (true, false);
    for item in properties.split(';').filter(|item| !item.is_empty()) {
        let (key, value) = item.split_once('=').unwrap_or_default();
        let flag = value == "true";
        match key {
            "IgnoreCase" => settings.case_sensitive = !flag,
            "MatchWholeCell" => settings.whole_cell = flag,
            "Wildcards" => wildcards = flag,
            "RegularExpressions" => regex = flag,
            "CalcAsShown" => settings.precision_as_shown = flag,
            "IsIterationEnabled" => settings.iteration.enabled = flag,
            "LookUpLabels" => {
                settings.label_lookup = if flag {
                    sheetrs_core::LabelLookup::Automatic
                } else {
                    sheetrs_core::LabelLookup::Off
                };
            }
            "IterationCount" => settings.iteration.steps = value.parse().unwrap_or(100),
            "IterationEpsilon" => {
                settings.iteration.minimum_change = value.parse().unwrap_or(0.001);
            }
            other => panic!("unknown property {other}"),
        }
    }
    settings.search = if wildcards {
        SearchMode::Wildcards
    } else if regex {
        SearchMode::Regex
    } else {
        SearchMode::Literal
    };
    settings
}

#[test]
fn settings_calculate() -> Result<(), Box<dyn StdError>> {
    let inputs = fs::read_to_string(INPUTS)?;
    let inputs: Vec<&str> = inputs.lines().filter(|l| !l.trim().is_empty()).collect();
    let mut observed: HashMap<(String, usize), String> = HashMap::new();
    for line in fs::read_to_string(TABLE)?.lines() {
        let mut parts = line.splitn(3, '\t');
        let (variant, row, value) = (
            parts.next().ok_or("v")?,
            parts.next().ok_or("r")?,
            parts.next().ok_or("o")?,
        );
        observed.insert((variant.to_owned(), row.parse()?), value.to_owned());
    }
    let mut found = Vec::new();
    for line in fs::read_to_string(VARIANTS)?
        .lines()
        .filter(|l| !l.is_empty())
    {
        let (name, properties) = line.split_once('\t').unwrap_or((line, ""));
        let mut book = workbook()?;
        book.set_settings(settings_of(properties));
        book.set_date_system(DateSystem::Date1900);
        for (index, input) in inputs.iter().enumerate() {
            if KNOWN.contains(input) {
                continue;
            }
            let expression = parse(
                input,
                Dialect::Ooxml,
                Context {
                    names: &[],
                    sheets: None,
                },
            )
            .map_err(|_| format!("not read: {input}"))?;
            let site = Site {
                workbook: &book,
                sheet: 0,
                cell: CellPos {
                    row: u32::try_from(index)?,
                    col: 7,
                },
                now: 46_000.5,
                resolver: None,
            };
            let value = evaluate(&expression, &site);
            let seen = observed
                .get(&(name.to_owned(), index))
                .ok_or("missing observation")?;
            if !same(&value, seen) {
                found.push(format!(
                    "{name}: {input:?}: oracle {seen}, calculated {value:?}"
                ));
            }
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
