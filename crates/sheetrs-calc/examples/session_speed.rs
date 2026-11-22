//! Times what a [`Session`] saves: the questions a flow asks about the formulas of a workbook,
//! once with the dependencies read again for each and once with a session that keeps them:
//! `session_speed [rows] [questions]`. Its output is counts and times.

use std::time::Instant;

use sheetrs_calc::{Clock, Options, Session, formulas_that_read, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};

const OPTIONS: Options = Options {
    now: Clock::Fixed(46_000.5),
    all: false,
};

/// A sheet of `rows` rows: a number, its double, a sum over the last ten doubles and a formula
/// that reads both, with every hundredth sum stale.
fn workbook(rows: u32) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..rows {
        let n = row + 1;
        let first = n.saturating_sub(9).max(1);
        let cells = [
            (0, Value::Number(f64::from(n)), None),
            (1, Value::Number(0.0), Some(format!("A{n}*2"))),
            (2, Value::Number(0.0), Some(format!("SUM(B{first}:B{n})"))),
            (3, Value::Number(0.0), Some(format!("C{n}+B{n}"))),
        ];
        for (col, value, formula) in cells {
            sheet.set(
                CellPos { row, col },
                &Cell {
                    value,
                    formula: formula.map(Formula::Text),
                    stale: col == 2 && row % 100 == 0,
                },
            )?;
        }
    }
    sheet.finish();
    Ok(workbook)
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let rows: u32 = arguments.next().map_or(Ok(100_000), |text| text.parse())?;
    let questions: u32 = arguments.next().map_or(Ok(3), |text| text.parse())?;
    let mut workbook = workbook(rows)?;
    let (first, last) = (CellPos { row: 0, col: 0 }, CellPos { row: 9, col: 0 });

    let started = Instant::now();
    let mut found = 0;
    for _ in 0..questions {
        found = formulas_that_read(&workbook, 0, first, last).len();
    }
    println!(
        "read again for each question: {:?} for {questions} questions, {found} readers",
        started.elapsed()
    );

    let mut session = Session::new();
    let started = Instant::now();
    for _ in 0..questions {
        found = session.formulas_that_read(&workbook, 0, first, last).len();
    }
    println!(
        "kept by a session:            {:?} for {questions} questions, {found} readers",
        started.elapsed()
    );

    let mut copy = workbook.clone();
    let started = Instant::now();
    let report = recalculate(&mut copy, OPTIONS)?;
    println!(
        "recalculate: {:?}, {} formulas, {} calculated",
        started.elapsed(),
        report.formulas,
        report.calculated
    );
    let started = Instant::now();
    let report = session.recalculate(&mut workbook, OPTIONS)?;
    println!(
        "session recalculate: {:?}, {} formulas, {} calculated",
        started.elapsed(),
        report.formulas,
        report.calculated
    );
    Ok(())
}
