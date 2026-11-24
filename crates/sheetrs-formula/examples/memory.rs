//! The peak memory of the calculation of one formula: `memory <formula>` prints its value and the
//! peak resident memory of the process in kibibytes (Linux).

use sheetrs_core::Workbook;
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

fn peak_kib() -> Option<u64> {
    std::fs::read_to_string("/proc/self/status")
        .ok()?
        .lines()
        .find_map(|line| line.strip_prefix("VmHWM:"))
        .and_then(|rest| rest.split_whitespace().next()?.parse().ok())
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let text = std::env::args().nth(1).ok_or("usage: memory <formula>")?;
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    let expression =
        parse(&text, Dialect::Ooxml, Context::default()).map_err(|error| error.to_string())?;
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: sheetrs_core::CellPos { row: 0, col: 0 },
        now: 46_000.5,
        resolver: None,
    };
    let value = evaluate(&expression, &site);
    println!(
        "{text}\t{value:?}\t{} KiB",
        peak_kib().map_or_else(|| "?".to_owned(), |kib| kib.to_string())
    );
    Ok(())
}
