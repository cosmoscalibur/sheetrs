//! A name that is not defined is read as the label of a column or a row that holds it as text, as the oracle
//! reads it in a document of ODS: each case of `labels_cases.tsv` is a sheet and the value that the oracle shows
//! in `labels_observations.tsv` for the cells it reads, with the setting of the document that finds the labels
//! on and off. The edits of the cases (`edit:` lines) are made after each case is calculated; the steps of
//! `LABEL_CELLS_THE_ORACLE_ANSWERS_WITH_THE_HELD_VALUE` are the open defect of `model/settings.md` (the oracle keeps the value of a formula that reads a
//! label after a calculation of everything), and the test fails when one of them stops differing.

use std::collections::HashMap;
use std::error::Error as StdError;
use std::fs;

use sheetrs_calc::{Clock, Dependencies, Options, recalculate};
use sheetrs_core::{
    Cell, CellPos, Formula, FormulaGrammar, LabelLookup, Settings, Value, ValueRef, Workbook,
};

type TestResult = Result<(), Box<dyn StdError>>;

const NOW: Clock = Clock::Fixed(46_000.5);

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

/// The cells, by step of the edits, that the oracle answers with the value it held and the engine calculates again
/// from the name (see the open defects of `model/settings.md`).
const LABEL_CELLS_THE_ORACLE_ANSWERS_WITH_THE_HELD_VALUE: &[(&str, &str)] = &[
    ("label_below_text", "D2"),
    ("label_retyped_hard", "D2"),
    ("label_cleared_hard", "D2"),
];

/// The edits of `cases` that are for the case `name`: the step, the cell, what it is given and the cells that are read.
fn edits_of<'a>(cases: &'a str, name: &str) -> Vec<(&'a str, &'a str, &'a str, bool)> {
    cases
        .lines()
        .filter_map(|line| {
            let fields: Vec<&str> = line.split('\t').collect();
            (fields.first().and_then(|first| first.strip_prefix("edit:")) == Some(name)).then(
                || {
                    (
                        fields[1],
                        fields[2],
                        fields[3],
                        fields.get(4) == Some(&"all"),
                    )
                },
            )
        })
        .collect()
}

/// The workbook of a case line: its settings, as the format of the case says, and its cells.
fn build(fields: &[&str]) -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let xlsx = fields[1] == "xlsx";
    workbook.set_formula_grammar(if xlsx {
        FormulaGrammar::Ooxml
    } else {
        FormulaGrammar::OpenFormula
    });
    workbook.set_settings(if xlsx {
        Settings::xlsx_absent()
    } else {
        Settings {
            label_lookup: if fields[1] == "true" {
                LabelLookup::Automatic
            } else {
                LabelLookup::Off
            },
            ..Settings::ods_absent()
        }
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
                formula: Some(Formula::Text(if xlsx {
                    text.to_owned()
                } else {
                    format!("of:={text}")
                })),
                stale: true,
            },
        };
        sheet.set(at(address)?, &cell)?;
    }
    sheet.finish();
    recalculate(
        &mut workbook,
        Options {
            now: NOW,
            all: true,
        },
    )?;
    Ok(workbook)
}

/// Makes the edit of a case and calculates again, as the step says.
fn edit(
    workbook: &mut Workbook,
    case: &str,
    (cell, content, hard): (&str, &str, bool),
) -> TestResult {
    let pos = at(cell)?;
    let index = workbook.find_sheet_position(case).ok_or("sheet")?;
    let value = match content {
        "" => Value::Empty,
        text if text.starts_with("s:") => Value::Text(text[2..].into()),
        number => Value::Number(number.parse()?),
    };
    workbook.set_result(index, pos, &value)?;
    if hard {
        recalculate(
            workbook,
            Options {
                now: NOW,
                all: true,
            },
        )?;
    } else {
        Dependencies::of(workbook).recalculate_changed(workbook, &[(index, pos, pos)], NOW)?;
    }
    Ok(())
}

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
    let mut open = Vec::new();
    let all_cases = fs::read_to_string(CASES)?;
    for line in all_cases
        .lines()
        .filter(|l| !l.is_empty() && !l.starts_with("edit:"))
    {
        let fields: Vec<&str> = line.split('\t').collect();
        let mut workbook = build(&fields)?;
        let mut compare = |workbook: &Workbook, step: &str, cells: &str| -> TestResult {
            for address in cells.split(',') {
                let ours = shown(workbook, fields[0], at(address)?);
                let theirs = observed
                    .get(&(step.to_owned(), address.to_owned()))
                    .ok_or("not observed")?;
                let listed = LABEL_CELLS_THE_ORACLE_ANSWERS_WITH_THE_HELD_VALUE
                    .iter()
                    .find(|(open_step, open_cell)| *open_step == step && *open_cell == address);
                if *theirs == ours {
                    if let Some(listed) = listed {
                        differences.push(format!(
                            "{listed:?} is listed and is calculated as the oracle: close its defect"
                        ));
                    }
                    continue;
                }
                if let Some(listed) = listed {
                    open.push(*listed);
                } else {
                    differences.push(format!(
                        "{step} {address}: oracle {theirs:?}, calculated {ours:?}"
                    ));
                }
            }
            Ok(())
        };
        compare(&workbook, fields[0], fields[2])?;
        for (step, cell, reads, hard) in edits_of(&all_cases, fields[0]) {
            let (address, content) = cell.split_once('=').ok_or("edit")?;
            edit(&mut workbook, fields[0], (address, content, hard))?;
            compare(&workbook, step, reads)?;
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    for listed in LABEL_CELLS_THE_ORACLE_ANSWERS_WITH_THE_HELD_VALUE {
        assert!(
            open.contains(listed),
            "{listed:?} is not in the cases: remove it"
        );
    }
    Ok(())
}
