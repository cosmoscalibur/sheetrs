//! Measures the production flow phase by phase: `bench_production <input.xlsx> <output.xlsx>`.
//!
//! It prints one tab separated line, `phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib` for each of
//! `read`, `plan`, `execute` and `write`, then `total` and a `stats` line with counts only. The
//! peak of a phase is the high-water mark of the resident set (`VmHWM` of `/proc/self/status`),
//! which is reset before the phase through `/proc/self/clear_refs`, so it is the peak reached by
//! that phase alone (it includes what earlier phases left in memory). `FIXED_NOW=<serial>` freezes the clock and `PLAN_JSON=<path>` writes
//! the plan as lines of JSON for `production_uno.py`. `LAZY=1` executes the plan optimized (`execute_planned_in`) instead of in order. `DETAIL=1` runs the operations one at a time
//! and prints how long the calculations and each kind of operation take. `WORKERS=<n>` sets the
//! threads that read the large sheets (the number the machine gives, by default).

use std::fs::File;
use std::time::{Duration, Instant};

use sheetrs_calc::{Clock, Dependencies, Options, recalculate};
use sheetrs_core::Workbook;
use sheetrs_ops::{
    Caches, Clipboard, Frame, Operation, PlanError, Rules, Selection, apply, execute_in,
    execute_planned_in, plan,
};

/// Reads a field of kibibytes of `/proc/self/status`.
fn status_kib(field: &str) -> u64 {
    std::fs::read_to_string("/proc/self/status")
        .ok()
        .and_then(|text| {
            text.lines()
                .find_map(|line| line.strip_prefix(field))
                .and_then(|rest| rest.trim_start_matches(':').split_whitespace().next())
                .and_then(|number| number.parse().ok())
        })
        .unwrap_or(0)
}

/// Starts a phase: the high-water mark of the resident set goes back to the current one.
fn start_phase() -> Instant {
    let _ = std::fs::write("/proc/self/clear_refs", "5");
    Instant::now()
}

/// Ends a phase, prints its line and adds its time to `total` and its peak to `peak`.
fn end_phase(name: &str, started: Instant, total: &mut u128, peak: &mut u64) {
    let elapsed = started.elapsed().as_millis();
    let phase_peak = status_kib("VmHWM");
    println!("{name}\t{elapsed}\t{phase_peak}\t{}", status_kib("VmRSS"));
    *total += elapsed;
    *peak = (*peak).max(phase_peak);
}

fn rules() -> Rules<'static> {
    Rules {
        table: "INPUTS",
        key_header: "Code",
        filter_header: "Resumen Contadia",
        hidden_value: 1.0,
        columns_kept: 5,
        other_sheets: &["INFO_PERSONAL", "BIENES", "DEUDAS"],
    }
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(input), Some(output)) = (arguments.next(), arguments.next()) else {
        return Err("usage: bench_production <input.xlsx> <output.xlsx>".into());
    };
    // `FIXED_NOW=<serial>` freezes `NOW` and `TODAY`, so that two runs write the same bytes.
    let now = match std::env::var("FIXED_NOW") {
        Ok(serial) => Clock::Fixed(serial.parse()?),
        Err(_) => Clock::System {
            utc_offset_minutes: -300,
        },
    };
    let (mut total, mut peak) = (0, 0);

    let started = start_phase();
    // The large sheets are read on as many threads as the machine gives, or `WORKERS=<n>`.
    let workers = match std::env::var("WORKERS") {
        Ok(workers) => workers.parse()?,
        Err(_) => std::thread::available_parallelism().map_or(1, std::num::NonZero::get),
    };
    let mut workbook = sheetrs_xlsx::read_parallel(File::open(input)?, workers)?;
    end_phase("read", started, &mut total, &mut peak);

    let started = start_phase();
    // A workbook without the filter column (an input book of the engine) has no production plan;
    // its flow is the round trip: read, calculate what is due and write.
    let operations = match plan(&workbook, &rules()) {
        Ok(operations) => operations,
        Err(PlanError::NoSuchHeader(_)) => {
            println!("flow\troundtrip");
            Vec::new()
        }
        Err(error) => return Err(error.into()),
    };
    end_phase("plan", started, &mut total, &mut peak);
    if let Ok(path) = std::env::var("PLAN_JSON") {
        std::fs::write(path, plan_json(&operations))?;
    }

    let started = start_phase();
    let stats = if std::env::var("DETAIL").is_ok() {
        detail(&mut workbook, &operations, now)?;
        None
    } else if std::env::var("LAZY").is_ok() {
        Some(execute_planned_in(
            &mut workbook,
            &operations,
            Frame::Sequential,
            Caches::Verified,
            now,
            &Clipboard::new(),
            &mut Selection::new(),
        )?)
    } else {
        Some(execute_in(
            &mut workbook,
            &operations,
            now,
            &Clipboard::new(),
            &mut Selection::new(),
        )?)
    };
    end_phase("execute", started, &mut total, &mut peak);

    let started = start_phase();
    sheetrs_xlsx::write(&workbook, File::create(output)?)?;
    end_phase("write", started, &mut total, &mut peak);

    println!("total\t{total}\t{peak}\t{}", status_kib("VmRSS"));
    let hidden: u32 = operations
        .iter()
        .map(|operation| match operation {
            Operation::HideRows { runs, .. } => runs.iter().map(|(_, count)| *count).sum(),
            _ => 0,
        })
        .sum();
    println!(
        "stats\tsheets={}\toperations={}\trows_hidden={hidden}\t{stats:?}",
        workbook.sheets().count(),
        operations.len()
    );
    Ok(())
}

/// Applies the plan operation by operation as `execute` does, and prints the time of the
/// calculations and of each kind of operation.
fn detail(
    workbook: &mut Workbook,
    operations: &[Operation],
    now: Clock,
) -> Result<(), Box<dyn std::error::Error>> {
    let options = Options { now, all: false };
    let (mut calculating, mut deleting, mut converting, mut hiding) = (
        Duration::ZERO,
        Duration::ZERO,
        Duration::ZERO,
        Duration::ZERO,
    );
    let mut calculated = false;
    // The graph alone: the formulas of the workbook read and their dependencies found.
    let before = status_kib("VmRSS");
    let started = Instant::now();
    let dependencies = Dependencies::of(workbook);
    println!(
        "graph_build\t{}\trss_delta_kib={}",
        started.elapsed().as_millis(),
        status_kib("VmRSS").saturating_sub(before)
    );
    drop(dependencies);
    for operation in operations {
        if matches!(operation, Operation::ToValues { .. }) && !calculated {
            let started = Instant::now();
            let report = recalculate(workbook, options)?;
            println!(
                "calculation\t{}\tformulas={}\tstale={}\tcalculated={}",
                started.elapsed().as_millis(),
                report.formulas,
                report.stale,
                report.calculated
            );
            calculating += started.elapsed();
            calculated = true;
        }
        let started = Instant::now();
        apply(workbook, operation)?;
        let elapsed = started.elapsed();
        match operation {
            Operation::ToValues { .. } => converting += elapsed,
            Operation::HideRows { .. } => hiding += elapsed,
            _ => {
                deleting += elapsed;
                calculated = false;
            }
        }
    }
    let started = Instant::now();
    let report = recalculate(workbook, options)?;
    println!(
        "calculation\t{}\tformulas={}\tstale={}\tcalculated={}",
        started.elapsed().as_millis(),
        report.formulas,
        report.stale,
        report.calculated
    );
    calculating += started.elapsed();
    println!(
        "detail\tcalculating={}\tdeleting={}\tto_values={}\thiding={}",
        calculating.as_millis(),
        deleting.as_millis(),
        converting.as_millis(),
        hiding.as_millis()
    );
    Ok(())
}

/// The plan as lines of JSON for the script that applies it through UNO.
fn plan_json(operations: &[Operation]) -> String {
    let lines: Vec<String> = operations
        .iter()
        .filter_map(|operation| match operation {
            Operation::HideRows { sheet, runs } => {
                let runs: Vec<String> = runs
                    .iter()
                    .map(|(first, count)| format!("[{first},{count}]"))
                    .collect();
                Some(format!(
                    "{{\"op\":\"hide_rows\",\"sheet\":\"{sheet}\",\"runs\":[{}]}}",
                    runs.join(",")
                ))
            }
            Operation::ToValues { sheet, first, last } => Some(format!(
                "{{\"op\":\"to_values\",\"sheet\":\"{sheet}\",\"first\":[{},{}],\"last\":[{},{}]}}",
                first.row, first.col, last.row, last.col
            )),
            Operation::DeleteColumns {
                sheet,
                first,
                count,
            } => Some(format!(
                "{{\"op\":\"delete_columns\",\"sheet\":\"{sheet}\",\"first\":{first},\"count\":{count}}}"
            )),
            Operation::DeleteRows {
                sheet,
                first,
                count,
            } => Some(format!(
                "{{\"op\":\"delete_rows\",\"sheet\":\"{sheet}\",\"first\":{first},\"count\":{count}}}"
            )),
            _ => None,
        })
        .collect();
    lines.join("\n") + "\n"
}
