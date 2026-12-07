//! `CELL("format")`, `CELL("color")` and `CELL("parentheses")` of a cell give what the oracle
//! gave for a cell of each number format.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{Cell, CellPos, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/cell_format_observations.tsv"
);

#[test]
fn cell_format_follows_number_format() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(TABLE)?;
    let rows: Vec<Vec<&str>> = table
        .lines()
        .map(|line| line.split('\t').collect())
        .collect();
    let mut workbook = Workbook::new();
    let styles: Vec<u32> = rows
        .iter()
        .map(|row| workbook.style_for_format(row[0]))
        .collect();
    let mut sheet = workbook.sheet_builder("S1");
    for (at, style) in styles.iter().enumerate() {
        let pos = CellPos {
            row: u32::try_from(at)?,
            col: 0,
        };
        sheet.set(
            pos,
            &Cell {
                value: Value::Number(45000.5),
                formula: None,
                stale: false,
            },
        )?;
        sheet.set_cell_style(pos, *style);
    }
    sheet.finish();
    let context = Context {
        names: &[],
        sheets: None,
    };
    let mut differences = Vec::new();
    for (at, row) in rows.iter().enumerate() {
        for (kind, expected) in ["format", "color", "parentheses"]
            .into_iter()
            .zip(&row[1..])
        {
            let text = format!("CELL(\"{kind}\",A{})", at + 1);
            let site = Site {
                workbook: &workbook,
                sheet: 0,
                cell: CellPos {
                    row: u32::try_from(at)?,
                    col: 3,
                },
                now: 46_000.5,
                resolver: None,
            };
            let value = evaluate(&parse(&text, Dialect::Ooxml, context)?, &site);
            let shown = match value {
                Value::Text(text) => text.to_string(),
                Value::Number(number) => format!("{number}"),
                other => format!("{other:?}"),
            };
            if shown != *expected {
                differences.push(format!(
                    "{kind} of {:?}: oracle {expected}, calculated {shown}",
                    row[0]
                ));
            }
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
