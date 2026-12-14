//! Formulas that read themselves are iterated as `LibreOffice` iterates them on load: each case of
//! `iteration_cases.tsv` is a workbook whose `calcPr` turns iteration on, with the number the
//! oracle calculated for each of its formulas.

use std::collections::HashMap;
use std::error::Error as StdError;
use std::fs;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Iteration, Settings, Value, ValueRef, Workbook};

const CASES: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/iteration_cases.tsv"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/iteration_observations.tsv"
);

fn text_of(value: ValueRef<'_>) -> String {
    match value {
        ValueRef::Number(n) => format!("n:{n:?}"),
        ValueRef::Text(t) => format!("s:{t}"),
        ValueRef::Error(kind) => format!("e:{}", kind.as_text()),
        ValueRef::Bool(b) => format!("n:{}", f64::from(u8::from(b))),
        ValueRef::Empty => "empty".to_owned(),
    }
}

fn same(calculated: &str, observed: &str) -> bool {
    if let (Some(a), Some(b)) = (calculated.strip_prefix("n:"), observed.strip_prefix("n:")) {
        return a
            .parse::<f64>()
            .ok()
            .zip(b.parse::<f64>().ok())
            .is_some_and(|(x, y)| x.to_bits() == y.to_bits());
    }
    if let (Some(a), Some(b)) = (calculated.strip_prefix("e:"), observed.strip_prefix("e:")) {
        return b.split_once(':').is_some_and(|(_, text)| text == a);
    }
    calculated == observed
}

/// The calculations of everything after a loop that ended as `Err:523`: the oracle goes on from the number
/// of the last step, which the cell no longer holds (see the open defects of `model/settings.md`).
const LOOP_THAT_ENDED_AS_ERR_523_CALCULATED_AGAIN: &[&str] =
    &["self_halve_five@hard", "cap_1400@hard"];

#[test]
fn circular_formulas_iterate_to_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let mut observed: HashMap<(String, usize), String> = HashMap::new();
    let mut still_open: std::collections::HashSet<&str> = std::collections::HashSet::new();
    for line in fs::read_to_string(TABLE)?.lines() {
        let mut parts = line.splitn(3, '\t');
        let (name, row, value) = (
            parts.next().ok_or("n")?,
            parts.next().ok_or("r")?,
            parts.next().ok_or("o")?,
        );
        observed.insert((name.to_owned(), row.parse()?), value.to_owned());
    }
    let mut found = Vec::new();
    for line in fs::read_to_string(CASES)?.lines().filter(|l| !l.is_empty()) {
        let mut fields = line.split('\t');
        let name = fields.next().ok_or("name")?;
        // The text of the file, read as the oracle reads it.
        let steps = Iteration::steps_from_text(fields.next().ok_or("count")?);
        let change = Iteration::change_from_text(fields.next().ok_or("epsilon")?);
        let formulas: Vec<&str> = fields.collect();
        let mut book = Workbook::new();
        let mut sheet = book.sheet_builder("S1");
        sheet.set(
            CellPos { row: 0, col: 0 },
            &Cell {
                value: Value::Number(1.0),
                formula: None,
                stale: false,
            },
        )?;
        for (row, formula) in formulas.iter().enumerate() {
            sheet.set(
                CellPos {
                    row: u32::try_from(row)?,
                    col: 7,
                },
                &Cell {
                    value: Value::Empty,
                    formula: Some(Formula::Text((*formula).to_owned())),
                    stale: true,
                },
            )?;
        }
        sheet.finish();
        let mut settings = Settings::default();
        settings.iteration.enabled = true;
        settings.iteration.steps = steps;
        settings.iteration.minimum_change = change;
        book.set_settings(settings);
        recalculate(
            &mut book,
            Options {
                now: Clock::Fixed(46_000.5),
                all: true,
            },
        )?;
        // The load, and then a calculation of everything, which goes on from what the loop holds.
        for suffix in ["", "@hard"] {
            if !suffix.is_empty() {
                recalculate(
                    &mut book,
                    Options {
                        now: Clock::Fixed(46_000.5),
                        all: true,
                    },
                )?;
            }
            let view = book.sheets().next().ok_or("sheet")?;
            for row in 0..formulas.len() {
                let cell = view
                    .get(CellPos {
                        row: u32::try_from(row)?,
                        col: 7,
                    })
                    .ok_or("cell")?;
                let calculated = text_of(cell.value);
                let key = format!("{name}{suffix}");
                let seen = observed.get(&(key.clone(), row)).ok_or("missing")?;
                let alike = same(&calculated, seen);
                if let Some(open) = LOOP_THAT_ENDED_AS_ERR_523_CALCULATED_AGAIN
                    .iter()
                    .find(|open| **open == key)
                {
                    if !alike {
                        still_open.insert(*open);
                    }
                } else if !alike {
                    found.push(format!(
                        "{key} H{}: oracle {seen}, calculated {calculated}",
                        row + 1
                    ));
                }
            }
        }
    }
    for open in LOOP_THAT_ENDED_AS_ERR_523_CALCULATED_AGAIN {
        assert!(
            still_open.contains(open),
            "{open} no longer differs: close its defect"
        );
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn the_largest_step_count_with_a_change_no_step_reaches_ends_as_err_523()
-> Result<(), Box<dyn StdError>> {
    // The largest count and a minimum change that no step reaches: the loop runs its bounded
    // number of rounds and ends as `Err:523`.
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    sheet.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Empty,
            formula: Some(Formula::Text("A1+1".to_owned())),
            stale: true,
        },
    )?;
    sheet.finish();
    let mut settings = Settings::default();
    settings.iteration.enabled = true;
    settings.iteration.steps = Iteration::MOST_STEPS;
    settings.iteration.minimum_change = -1.0;
    book.set_settings(settings);
    recalculate(
        &mut book,
        Options {
            now: Clock::Fixed(46_000.5),
            all: true,
        },
    )?;
    let view = book.sheets().next().ok_or("sheet")?;
    let cell = view.get(CellPos { row: 0, col: 0 }).ok_or("cell")?;
    assert_eq!(text_of(cell.value), "e:Err:523");
    Ok(())
}
