//! Times formulas that the settings and the locale reach, on a workbook without any setting:
//! `config_speed [repetitions]` writes the nanoseconds of one calculation of each.

use std::time::Instant;

use sheetrs_core::{Cell, CellPos, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, compile, parse};

const FORMULAS: &[&str] = &[
    "(A1+A2)*3-IF(A1>0,1,2)",
    "\"abc\"<\"abd\"",
    "\"alpha\"=\"ALPHA\"",
    "COUNTIF(B1:B500,\"k4*\")",
    "COUNTIF(B1:B500,\"<k2\")",
    "MATCH(\"k499\",B1:B500,0)",
    "VLOOKUP(\"k250\",B1:C500,2,FALSE)",
    "A1&\"|\"&A2&\"|\"&1.5",
    "VALUE(\"1234.5\")+VALUE(\"7\")",
    "SEARCH(\"k4\",\"xxk4yy\")",
    "FIXED(1234567.891,2)",
    "TEXT(1234.5,\"#,##0.00\")",
    "SUMPRODUCT(--(B1:B500>\"k2\"))",
];

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let repetitions: u32 = std::env::args()
        .nth(1)
        .map_or(Ok(20_000), |text| text.parse())?;
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, number) in [(0_u32, 1.0), (1, 2.0)] {
        sheet.set(
            CellPos { row, col: 0 },
            &Cell {
                value: Value::Number(number),
                formula: None,
                stale: false,
            },
        )?;
    }
    for row in 0..500_u32 {
        sheet.set(
            CellPos { row, col: 1 },
            &Cell {
                value: Value::Text(format!("k{row}").into()),
                formula: None,
                stale: false,
            },
        )?;
        sheet.set(
            CellPos { row, col: 2 },
            &Cell {
                value: Value::Number(f64::from(row)),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    for text in FORMULAS {
        let expression =
            parse(text, Dialect::Ooxml, Context::default()).map_err(|e| e.to_string())?;
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: CellPos { row: 5, col: 7 },
            now: 46_000.5,
            resolver: None,
        };
        let compiled = compile(&expression, &["S1"], 0);
        // Warm up, then take the best of five runs.
        for _ in 0..repetitions / 10 {
            std::hint::black_box(compiled.evaluate(&site));
        }
        let mut best = u128::MAX;
        for _ in 0..5 {
            let started = Instant::now();
            for _ in 0..repetitions {
                std::hint::black_box(compiled.evaluate(&site));
            }
            best = best.min(started.elapsed().as_nanos() / u128::from(repetitions));
        }
        println!("{best:>9} ns  {text}");
    }
    Ok(())
}
