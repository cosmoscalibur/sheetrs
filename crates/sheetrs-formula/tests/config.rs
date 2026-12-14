//! The settings of a document change what its formulas give as they change what the oracle gives:
//! each variant of `config_variants.tsv` is the properties set in the oracle, and the settings that
//! the engine reads from the document.

use std::collections::HashMap;
use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{CellPos, DateSystem, SearchMode, Settings};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

mod cells;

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
fn document_settings_change_the_results_as_they_change_those_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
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
        let mut book = cells::data_workbook(DATA)?;
        book.set_settings(settings_of(properties));
        book.set_date_system(DateSystem::Date1900);
        for (index, input) in inputs.iter().enumerate() {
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
            if !cells::same_bits(&value, seen) {
                found.push(format!(
                    "{name}: {input:?}: oracle {seen}, calculated {value:?}"
                ));
            }
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
