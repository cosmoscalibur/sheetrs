//! Recalculates an XLSX workbook and prints what it did and how long it took:
//! `recalc <workbook>`.

use std::fs::File;
use std::time::Instant;

use sheetrs_calc::{Options, recalculate};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = std::env::args().nth(1).ok_or("usage: recalc <workbook>")?;
    let started = Instant::now();
    let mut workbook = sheetrs_xlsx::read(File::open(path)?)?;
    let read = started.elapsed();
    let started = Instant::now();
    let report = recalculate(&mut workbook, Options { now: 46_000.5 })?;
    println!(
        "read {read:?}, recalculated {:?}, {report:?}",
        started.elapsed()
    );
    Ok(())
}
