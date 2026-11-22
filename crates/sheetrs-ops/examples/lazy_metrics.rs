//! What the lazy plan saves on a synthetic workbook, or on a workbook of the caller, against
//! running the same operations in order: `lazy_metrics [workbook.xlsx]`.
//!
//! Without a file it builds three sheets of `ROWS` rows with constants in the first columns and
//! formulas after them, and a plan written as a person would write it: delete the junk columns of
//! the first sheet one by one, delete rows of the three sheets in turn, and convert the formulas
//! of the first sheet to values.

use std::time::Instant;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_ops::{
    Caches, Clipboard, Frame, Operation, Selection, Stats, execute_in, execute_planned_in,
};

const ROWS: u32 = 20_000;
const NOW: Clock = Clock::Fixed(45_000.5);

fn synthetic() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for name in ["S1", "S2", "S3"] {
        let mut sheet = workbook.sheet_builder(name);
        for row in 0..ROWS {
            for col in 0..4 {
                sheet.set(
                    CellPos { row, col },
                    &Cell {
                        value: Value::Number(f64::from(row % 97 + col)),
                        formula: None,
                        stale: false,
                    },
                )?;
            }
            for (col, text) in [
                (4, format!("D{}+1", row + 1)),
                (5, format!("E{}*2", row + 1)),
            ] {
                sheet.set(
                    CellPos { row, col },
                    &Cell {
                        value: Value::Number(0.0),
                        formula: Some(Formula::Text(text)),
                        stale: false,
                    },
                )?;
            }
        }
        sheet.finish();
    }
    recalculate(
        &mut workbook,
        Options {
            now: NOW,
            all: true,
        },
    )?;
    Ok(workbook)
}

fn plan(sheets: &[&str], rows: bool) -> Vec<Operation> {
    let first = sheets[0].to_owned();
    let mut operations = Vec::new();
    for _ in 0..3 {
        operations.push(Operation::DeleteColumns {
            sheet: first.clone(),
            first: 0,
            count: 1,
        });
    }
    for round in 0..if rows { 40 } else { 0 } {
        operations.push(Operation::DeleteRows {
            sheet: sheets[round % sheets.len()].to_owned(),
            first: 10,
            count: 1,
        });
    }
    operations.push(Operation::ToValues {
        sheet: first,
        first: CellPos { row: 0, col: 1 },
        last: CellPos {
            row: ROWS - if rows { 41 } else { 1 },
            col: 2,
        },
    });
    operations
}

fn run(
    base: &Workbook,
    operations: &[Operation],
    lazy: bool,
    caches: Caches,
) -> Result<(Stats, u128, u64), Box<dyn std::error::Error>> {
    let mut workbook = base.clone();
    let started = Instant::now();
    let stats = if lazy {
        execute_planned_in(
            &mut workbook,
            operations,
            Frame::Sequential,
            caches,
            NOW,
            &Clipboard::new(),
            &mut Selection::new(),
        )?
    } else {
        execute_in(
            &mut workbook,
            operations,
            NOW,
            &Clipboard::new(),
            &mut Selection::new(),
        )?
    };
    Ok((stats, started.elapsed().as_millis(), workbook.fingerprint()))
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let file = std::env::args().nth(1);
    let base = match &file {
        Some(path) => sheetrs_xlsx::read(std::fs::File::open(path)?)?,
        None => synthetic()?,
    };
    if file.is_some() {
        // The production flow of `production.rs`, planned from the headers of its table.
        let rules = sheetrs_ops::Rules {
            table: "INPUTS",
            key_header: "Code",
            filter_header: "Resumen Contadia",
            hidden_value: 1.0,
            columns_kept: 5,
            other_sheets: &["INFO_PERSONAL", "BIENES", "DEUDAS"],
        };
        let operations = sheetrs_ops::plan(&base, &rules)?;
        let (order, order_ms, order_print) = run(&base, &operations, false, Caches::Verified)?;
        let (lazy, lazy_ms, lazy_print) = run(&base, &operations, true, Caches::Verified)?;
        println!(
            "production flow; same workbook: {}",
            order_print == lazy_print
        );
        println!("in order: {order:?} {order_ms} ms");
        println!("lazy:     {lazy:?} {lazy_ms} ms");
        return Ok(());
    }
    let names: Vec<String> = base.sheets().map(|view| view.name().to_owned()).collect();
    let names: Vec<&str> = names.iter().map(String::as_str).collect();
    for rows in [true, false] {
        let operations = plan(&names, rows);
        let (order, order_ms, order_print) = run(&base, &operations, false, Caches::Trusted)?;
        let (lazy, lazy_ms, lazy_print) = run(&base, &operations, true, Caches::Trusted)?;
        println!(
            "with deleted rows: {rows}; same workbook: {}",
            order_print == lazy_print
        );
        println!("in order: {order:?} {order_ms} ms");
        println!("lazy:     {lazy:?} {lazy_ms} ms");
    }
    Ok(())
}
