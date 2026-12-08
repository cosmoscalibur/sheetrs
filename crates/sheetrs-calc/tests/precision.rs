//! A document that calculates with precision as shown reads and stores the numbers as the format of the cell
//! shows them: each case of `precision_cases.tsv` is a number in a cell of a format, the same number read by a
//! formula in a cell of that format, by another in a cell of the general format, and the sum of both;
//! `precision_observations.tsv` holds what the oracle calculated when the file says `fullPrecision="0"` and when the
//! property is set after the load, which give the same numbers.

use std::error::Error as StdError;
use std::fs;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Settings, Value, ValueRef, Workbook};

type TestResult = Result<(), Box<dyn StdError>>;

const CASES: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/precision_cases.tsv"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/precision_observations.tsv"
);

fn formula(text: String) -> Cell {
    Cell {
        value: Value::Empty,
        formula: Some(Formula::Text(text)),
        stale: true,
    }
}

/// The formats whose cells give the cells of the general format that read them the format of their kind, so
/// that the oracle rounds what those calculate (see the open defects of `model/settings.md`); the columns of the
/// formulas of the general format that read them differ for each of these formats, and the test fails when one stops
/// differing.
const FORMATS_THAT_THE_READERS_OF_A_CELL_INHERIT: &[&str] =
    &["$#,##0.00", "[$€-407] #,##0.00", "# ??/??"];

#[test]
fn numbers_are_read_and_stored_as_shown() -> TestResult {
    let cases = fs::read_to_string(CASES)?;
    let mut workbook = Workbook::new();
    workbook.set_settings(Settings {
        precision_as_shown: true,
        ..Settings::default()
    });
    let mut sheet = workbook.sheet_builder("S1");
    let mut styles = Vec::new();
    for line in cases.lines().filter(|line| !line.is_empty()) {
        styles.push(line.split('\t').next().ok_or("format")?.to_owned());
    }
    drop(sheet);
    let ids: Vec<u32> = styles
        .iter()
        .map(|code| workbook.style_for_format(code))
        .collect();
    sheet = workbook.sheet_builder("S1");
    for (row, (line, style)) in cases
        .lines()
        .filter(|line| !line.is_empty())
        .zip(&ids)
        .enumerate()
    {
        let number: f64 = line.split('\t').nth(1).ok_or("number")?.parse()?;
        let row = u32::try_from(row)?;
        let at = |col| CellPos { row, col };
        let number_cell = Cell {
            value: Value::Number(number),
            formula: None,
            stale: false,
        };
        sheet.set(at(0), &number_cell)?;
        sheet.set(at(1), &formula(format!("A{}*1", row + 1)))?;
        sheet.set(at(2), &formula(format!("A{}*3", row + 1)))?;
        sheet.set(at(3), &formula(format!("SUM(A{0}:B{0})", row + 1)))?;
        sheet.set(at(4), &formula(format!("SUBTOTAL(9,A{0}:B{0})", row + 1)))?;
        sheet.set(
            at(5),
            &formula(format!("_xlfn.AGGREGATE(9,6,A{0}:B{0})", row + 1)),
        )?;
        sheet.set_cell_style(at(0), *style);
        sheet.set_cell_style(at(1), *style);
    }
    sheet.finish();
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(46_000.5),
            all: true,
        },
    )?;
    let view = workbook.sheet("S1").ok_or("sheet")?;
    let mut differences = Vec::new();
    let mut open = std::collections::HashSet::new();
    for line in fs::read_to_string(TABLE)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        if fields[0] != "file" {
            continue;
        }
        let row: u32 = fields[1].parse()?;
        let case = cases.lines().nth(usize::try_from(row)?).ok_or("case")?;
        let code = case.split('\t').next().ok_or("format")?;
        for (col, observed) in fields[2..].iter().enumerate() {
            let pos = CellPos {
                row,
                col: u32::try_from(col)?,
            };
            let ours = match view.get(pos).map(|cell| cell.value) {
                Some(ValueRef::Number(number)) => number,
                other => {
                    differences.push(format!("{case} {pos:?}: {other:?}"));
                    continue;
                }
            };
            if ours.to_bits() != observed.parse::<f64>()?.to_bits() {
                if col >= 2 && FORMATS_THAT_THE_READERS_OF_A_CELL_INHERIT.contains(&code) {
                    open.insert(code);
                    continue;
                }
                differences.push(format!(
                    "{case} col {col}: oracle {observed}, calculated {ours:?}"
                ));
            }
        }
    }
    for code in FORMATS_THAT_THE_READERS_OF_A_CELL_INHERIT {
        assert!(
            open.contains(code),
            "{code} no longer differs: close its defect"
        );
    }
    assert!(
        differences.is_empty(),
        "{} differences\n{}",
        differences.len(),
        differences.join("\n")
    );
    Ok(())
}
