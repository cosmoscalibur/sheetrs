//! Times the first calculation of everything of a sheet of dynamic arrays, each a `SEQUENCE(2)` over one
//! cell: `dynamic_arrays <count> [column|row] [runs]`. `column` stacks them every third row, `row` puts them
//! side by side every third column. Its output is the count, the median time of the runs and, where the system gives it, the peak
//! memory of the process (the workbook of the largest run included).

use std::time::Instant;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, Workbook};

fn workbook(count: u32, in_row: bool) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for at in 0..count {
        let pos = if in_row {
            CellPos {
                row: 0,
                col: at * 3,
            }
        } else {
            CellPos {
                row: at * 3,
                col: 0,
            }
        };
        sheet.fill_array(pos, pos, "_xlfn.SEQUENCE(2)")?;
        sheet.mark_dynamic_array(pos);
    }
    sheet.finish();
    Ok(workbook)
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let count: u32 = arguments.next().map_or(Ok(2000), |text| text.parse())?;
    let in_row = arguments.next().is_some_and(|text| text == "row");
    let runs: usize = arguments.next().map_or(Ok(15), |text| text.parse())?;
    let options = Options {
        now: Clock::Fixed(46_000.5),
        all: true,
    };
    let mut times = Vec::new();
    for _ in 0..runs {
        let mut workbook = workbook(count, in_row)?;
        let started = Instant::now();
        recalculate(&mut workbook, options)?;
        times.push(started.elapsed());
    }
    times.sort();
    let peak = std::fs::read_to_string("/proc/self/status")
        .ok()
        .and_then(|status| {
            status
                .lines()
                .find_map(|line| line.strip_prefix("VmHWM:").map(|kb| kb.trim().to_owned()))
        })
        .unwrap_or_default();
    println!(
        "{count} arrays {}: {:?}, peak {peak}",
        if in_row { "in a row" } else { "in a column" },
        times[times.len() / 2]
    );
    Ok(())
}
