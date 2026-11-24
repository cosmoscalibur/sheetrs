//! What fusing deletions saves on a workbook of the caller: `fusion_metrics <workbook.xlsx> <sheet> [count]`.
//!
//! It deletes `count` lines (default 10) of `sheet` as one operation, as `count` operations of one
//! line each applied one after the other, and as those `count` operations through the planner, and prints the
//! counts, the time of the run and whether the three leave the same workbook.

use std::time::Instant;

use sheetrs_calc::Clock;
use sheetrs_core::Workbook;
use sheetrs_ops::{Clipboard, Operation, Selection, Stats, execute_in, execute_in_order_in};

const NOW: Clock = Clock::Fixed(46_000.5);

fn run(
    base: &Workbook,
    operations: &[Operation],
    planned: bool,
) -> Result<(Stats, u128, u64), Box<dyn std::error::Error>> {
    let mut workbook = base.clone();
    let started = Instant::now();
    let run = if planned {
        execute_in
    } else {
        execute_in_order_in
    };
    let stats = run(
        &mut workbook,
        operations,
        NOW,
        &Clipboard::new(),
        &mut Selection::new(),
    )?;
    Ok((stats, started.elapsed().as_millis(), workbook.fingerprint()))
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(path), Some(sheet)) = (arguments.next(), arguments.next()) else {
        return Err("usage: fusion_metrics <workbook.xlsx> <sheet> [count]".into());
    };
    let count: u32 = arguments.next().map_or(Ok(10), |text| text.parse())?;
    let base = sheetrs_xlsx::read(std::fs::File::open(path)?)?;
    for (axis, one, many) in [
        (
            "columns",
            Operation::DeleteColumns {
                sheet: sheet.clone(),
                first: 1,
                count: 1,
            },
            Operation::DeleteColumns {
                sheet: sheet.clone(),
                first: 1,
                count,
            },
        ),
        (
            "rows",
            Operation::DeleteRows {
                sheet: sheet.clone(),
                first: 10,
                count: 1,
            },
            Operation::DeleteRows {
                sheet: sheet.clone(),
                first: 10,
                count,
            },
        ),
    ] {
        let separate: Vec<Operation> = (0..count).map(|_| one.clone()).collect();
        let fused = [many];
        let cases = [
            ("one operation, in order", &fused[..], false),
            ("one by one, in order", &separate[..], false),
            ("one by one, planned", &separate[..], true),
        ];
        let mut first_print = None;
        for (name, operations, planned) in cases {
            let (stats, ms, print) = run(&base, operations, planned)?;
            let same = *first_print.get_or_insert(print) == print;
            println!("{axis}\t{count}\t{name}\t{ms} ms\t{stats:?}\tsame workbook: {same}");
        }
    }
    Ok(())
}
