//! Times the calculation of one compiled formula: `eval_speed [repetitions]`.

use std::time::Instant;

use sheetrs_core::{Cell, CellPos, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, compile, parse};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let repetitions: u32 = std::env::args()
        .nth(1)
        .map_or(Ok(1_000_000), |text| text.parse())?;
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, number) in [(0, 1.0), (1, 2.0)] {
        sheet.set(
            CellPos { row, col: 0 },
            &Cell {
                value: Value::Number(number),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    let expression = parse(
        "(A1+A2)*3-IF(A1>0,1,2)+\"7\"",
        Dialect::Ooxml,
        Context::default(),
    )
    .map_err(|e| e.to_string())?;
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 5, col: 3 },
        now: 46_000.5,
        resolver: None,
    };
    let compiled = compile(&expression, &["S1"], 0);
    let started = Instant::now();
    let mut value = Value::Empty;
    for _ in 0..repetitions {
        value = compiled.evaluate(&site);
    }
    println!(
        "{:?} for {repetitions} repetitions, {value:?}",
        started.elapsed()
    );
    Ok(())
}
