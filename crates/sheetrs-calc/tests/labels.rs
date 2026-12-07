//! A name that is not defined is read as the label of a column or a row that holds it as text, as the oracle
//! reads it in a document of ODS: each case of `labels_cases.tsv` is a sheet and the value that the oracle shows
//! in `labels_observations.tsv` for the cells it reads, with the setting of the document that finds the labels
//! on and off.

use std::collections::HashMap;
use std::error::Error as StdError;
use std::fs;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{
    Cell, CellPos, Formula, FormulaGrammar, LabelLookup, Settings, Value, ValueRef, Workbook,
};

type TestResult = Result<(), Box<dyn StdError>>;

const CASES: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/labels_cases.tsv"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/labels_observations.tsv"
);

/// The cell of an address such as `B12`.
fn at(address: &str) -> Result<CellPos, Box<dyn StdError>> {
    let letters = address.trim_end_matches(|c: char| c.is_ascii_digit());
    let col = letters
        .bytes()
        .fold(0_u32, |col, letter| col * 26 + u32::from(letter - b'A') + 1);
    Ok(CellPos {
        row: address[letters.len()..].parse::<u32>()? - 1,
        col: col - 1,
    })
}

fn shown(workbook: &Workbook, sheet: &str, pos: CellPos) -> String {
    let Some(cell) = workbook.sheet(sheet).and_then(|view| view.get(pos)) else {
        return String::new();
    };
    match cell.value {
        ValueRef::Empty => String::new(),
        ValueRef::Number(number) if number.fract() == 0.0 => format!("{number}"),
        ValueRef::Number(number) => format!("{number:?}"),
        ValueRef::Bool(flag) => flag.to_string().to_uppercase(),
        ValueRef::Text(text) => text.to_owned(),
        ValueRef::Error(kind) => kind.as_text().to_owned(),
    }
}

/// The cases whose formula the parser does not read (see the open defects of `formulas/text.md`).
const OPEN: &[&str] = &["spaces_true", "spaces_false"];

#[test]
fn labels_are_names_as_the_oracle_reads_them() -> TestResult {
    let mut observed: HashMap<(String, String), String> = HashMap::new();
    for line in fs::read_to_string(TABLE)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        observed.insert(
            (fields[0].to_owned(), fields[1].to_owned()),
            fields[2].to_owned(),
        );
    }
    let mut differences = Vec::new();
    for line in fs::read_to_string(CASES)?.lines().filter(|l| !l.is_empty()) {
        let fields: Vec<&str> = line.split('\t').collect();
        if OPEN.contains(&fields[0]) {
            continue;
        }
        let mut workbook = Workbook::new();
        workbook.set_formula_grammar(FormulaGrammar::OpenFormula);
        workbook.set_settings(Settings {
            label_lookup: if fields[1] == "true" {
                LabelLookup::Automatic
            } else {
                LabelLookup::Off
            },
            ..Settings::ods_absent()
        });
        let mut sheet = workbook.sheet_builder(fields[0]);
        for spec in &fields[3..] {
            let (address, content) = spec.split_once('|').ok_or("address")?;
            let (kind, text) = content.split_once(':').ok_or("kind")?;
            let cell = match kind {
                "n" => Cell {
                    value: Value::Number(text.parse()?),
                    formula: None,
                    stale: false,
                },
                "s" => Cell {
                    value: Value::Text(text.into()),
                    formula: None,
                    stale: false,
                },
                _ => Cell {
                    value: Value::Empty,
                    formula: Some(Formula::Text(format!("of:={text}"))),
                    stale: true,
                },
            };
            sheet.set(at(address)?, &cell)?;
        }
        sheet.finish();
        recalculate(
            &mut workbook,
            Options {
                now: Clock::Fixed(46_000.5),
                all: true,
            },
        )?;
        for address in fields[2].split(',') {
            let ours = shown(&workbook, fields[0], at(address)?);
            let theirs = observed
                .get(&(fields[0].to_owned(), address.to_owned()))
                .ok_or("not observed")?;
            if *theirs != ours {
                differences.push(format!(
                    "{} {address}: oracle {theirs:?}, calculated {ours:?}",
                    fields[0]
                ));
            }
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
