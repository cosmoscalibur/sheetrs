//! Recalculates an XLSX workbook and prints what it did and how long it took:
//! `recalc <workbook>`. The formulas that read themselves are listed by sheet and column.

use std::collections::BTreeMap;
use std::fs::File;
use std::time::Instant;

use sheetrs_calc::{Clock, Options, recalculate};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = std::env::args().nth(1).ok_or("usage: recalc <workbook>")?;
    let started = Instant::now();
    let mut workbook = sheetrs_xlsx::read(File::open(path)?)?;
    let read = started.elapsed();
    let started = Instant::now();
    let report = recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(46_000.5),
            all: false,
        },
    )?;
    println!(
        "read {read:?}, recalculated {:?}, formulas {}, stale {}, calculated {}, circular {}, unread {}",
        started.elapsed(),
        report.formulas,
        report.stale,
        report.calculated,
        report.circular,
        report.unread
    );
    let mut places: BTreeMap<(usize, u32), usize> = BTreeMap::new();
    for (sheet, pos) in &report.circular_at {
        *places.entry((*sheet, pos.col)).or_default() += 1;
    }
    for ((sheet, column), count) in places {
        println!("circular: sheet {sheet}, column {column}: {count}");
    }
    // `CIRCULAR_OUT` names a file for the place of each formula that reads itself.
    if let Ok(path) = std::env::var("CIRCULAR_OUT") {
        use std::fmt::Write as _;
        let mut lines = String::new();
        for (sheet, pos) in &report.circular_at {
            let _ = writeln!(lines, "{sheet}\t{}\t{}", pos.row, pos.col);
        }
        std::fs::write(path, lines)?;
    }
    // `LOOPS_OUT` names a file for the first loops, one formula to a line.
    if let Ok(path) = std::env::var("LOOPS_OUT") {
        use std::fmt::Write as _;
        let mut lines = String::new();
        for (number, found) in report.loops.iter().enumerate() {
            for (sheet, pos) in found {
                let _ = writeln!(lines, "{number}\t{sheet}\t{}\t{}", pos.row, pos.col);
            }
        }
        std::fs::write(path, lines)?;
    }
    Ok(())
}
