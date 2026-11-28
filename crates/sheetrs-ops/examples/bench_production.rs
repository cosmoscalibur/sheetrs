//! Measures the production flow phase by phase: `bench_production <input.xlsx> <output.xlsx>`.
//!
//! It prints one tab separated line, `phase<TAB>milliseconds<TAB>peak_kib<TAB>rss_kib` for each of
//! `read`, `plan`, `execute` and `write`, then `total` and a `stats` line with counts only. The
//! peak of a phase is the high-water mark of the resident set (`VmHWM` of `/proc/self/status`),
//! which is reset before the phase through `/proc/self/clear_refs`, so it is the peak reached by
//! that phase alone (it includes what earlier phases left in memory). `FIXED_NOW=<serial>` freezes the clock and `PLAN_JSON=<path>` writes
//! the plan as lines of JSON for `production_uno.py`. `ORDER=1` applies the plan one operation after the other (`execute_in_order_in`) instead of planning the run (`execute_in`). `DETAIL=1` runs the operations one at a time
//! and prints how long the calculations and each operation take, with the peak of the resident set
//! of each, and then measures in the same way the operations of M3 that the plan has not
//! ([`EXTRA_OPERATIONS`]), which the plan of `PLAN_JSON` then has too; the lines of `execute`
//! and `total` then hold the extra operations and the peak of the last one only. `WORKERS=<n>` sets the
//! threads that read the large sheets (the number the machine gives, by default).

use std::fs::File;
use std::time::{Duration, Instant};

use sheetrs_calc::{Clock, Dependencies, Options, recalculate};
use sheetrs_core::{CellPos, Workbook};
use sheetrs_ops::{
    CellsRef, Clipboard, Matching, NameRef, Operation, Reference, Search, SearchIn, SheetRef,
    apply, execute_in, execute_in_order_in, used_range,
};

#[path = "support/production_flow.rs"]
mod production_flow;
use production_flow::{Flow, FlowError};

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

fn flow() -> Flow<'static> {
    Flow {
        table: "INPUTS",
        header_row: 0,
        key_header: "Code",
        filter_header: "Resumen Contadia",
        hidden_text: "1",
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
    let operations = match production_flow::operations(&workbook, &flow()) {
        Ok(operations) => operations,
        Err(FlowError::Header(_)) => {
            println!("flow\troundtrip");
            Vec::new()
        }
        Err(error) => return Err(error.into()),
    };
    end_phase("plan", started, &mut total, &mut peak);
    if let Ok(path) = std::env::var("PLAN_JSON") {
        let mut plan = plan_json(&workbook, &operations);
        if std::env::var("DETAIL").is_ok() && !operations.is_empty() {
            plan.push_str(&extra_operations_json());
        }
        std::fs::write(path, plan)?;
    }

    let started = start_phase();
    let stats = if std::env::var("DETAIL").is_ok() {
        detail(&mut workbook, &operations, now)?;
        None
    } else if std::env::var("ORDER").is_ok() {
        Some(execute_in_order_in(
            &mut workbook,
            &operations,
            now,
            &Clipboard::new(),
        )?)
    } else {
        Some(execute_in(
            &mut workbook,
            &operations,
            now,
            &Clipboard::new(),
        )?)
    };
    end_phase("execute", started, &mut total, &mut peak);

    let started = start_phase();
    sheetrs_xlsx::write(&workbook, File::create(output)?)?;
    end_phase("write", started, &mut total, &mut peak);

    println!("total\t{total}\t{peak}\t{}", status_kib("VmRSS"));
    let hidden = rows_hidden(&operations);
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
    // As the run decides it: a conversion calculates unless nothing has changed since the last
    // calculation, and one that turns no formula into a value changes nothing. Each calculation
    // here builds the graph of the formulas again, which the run keeps from one to the next.
    let mut calculated = false;
    for (index, operation) in operations.iter().enumerate() {
        if matches!(operation, Operation::ToValues { .. }) && !calculated {
            let started = Instant::now();
            let report = recalculate(workbook, options)?;
            println!(
                "calculation\tbefore operation {index}\t{}\tformulas={}\tstale={}\tcalculated={}",
                started.elapsed().as_millis(),
                report.formulas,
                report.stale,
                report.calculated
            );
            calculating += started.elapsed();
            calculated = true;
        }
        let fingerprint = workbook.fingerprint();
        let started = start_phase();
        apply(workbook, operation)?;
        let elapsed = started.elapsed();
        let peak = status_kib("VmHWM");
        if !matches!(operation, Operation::ToValues { .. }) || workbook.fingerprint() != fingerprint
        {
            calculated = false;
        }
        println!(
            "operation\t{index}\t{}\t{}\tpeak_kib={peak}",
            label(operation),
            elapsed.as_millis()
        );
        match operation {
            Operation::ToValues { .. } => converting += elapsed,
            Operation::Hide { .. } => hiding += elapsed,
            _ => deleting += elapsed,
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
    if !operations.is_empty() {
        extra(workbook)?;
    }
    Ok(())
}

/// The operations of M3 that the plan of production has not, applied to the table after the
/// plan, in this order: a replacement of the key header (by [`REPLACEMENT`]) in the formulas and
/// texts of the sheet, a copy of the used range of the table pasted at its right, a name of the
/// workbook ([`PROFILE_NAME`]) for the first cell of the table added and then deleted, and a rename
/// of the sheet (to its name followed by `_R`).
const EXTRA_OPERATIONS: [&str; 5] = [
    "find_replace",
    "copy_paste",
    "add_name",
    "delete_name",
    "rename_sheet",
];

/// What takes the place of the key header in the replacement of [`EXTRA_OPERATIONS`].
const REPLACEMENT: &str = "Codigo";

/// The name that [`EXTRA_OPERATIONS`] adds and deletes.
const PROFILE_NAME: &str = "M3_PROFILE";

/// [`EXTRA_OPERATIONS`] as lines of the plan of `production_uno.py`.
fn extra_operations_json() -> String {
    let flow = flow();
    let table = flow.table;
    [
        format!(
            r#"{{"op":"find_replace","sheet":"{table}","search":"{}","replace":"{REPLACEMENT}"}}"#,
            flow.key_header
        ),
        format!(r#"{{"op":"copy_paste","sheet":"{table}"}}"#),
        format!(
            r#"{{"op":"add_name","sheet":"{table}","name":"{PROFILE_NAME}","expression":"${table}.$A$1"}}"#
        ),
        format!(r#"{{"op":"delete_name","sheet":"{table}","name":"{PROFILE_NAME}"}}"#),
        format!(r#"{{"op":"rename_sheet","sheet":"{table}","name":"{table}_R"}}"#),
    ]
    .map(|line| line + "\n")
    .concat()
}

/// Applies [`EXTRA_OPERATIONS`] one at a time and prints the time and the peak of each.
fn extra(workbook: &mut Workbook) -> Result<(), Box<dyn std::error::Error>> {
    let flow = flow();
    let table = Reference::Sheet(SheetRef {
        sheet: flow.table.to_owned(),
    });
    let Some(used) = used_range(workbook, &table)? else {
        return Ok(());
    };
    let corner = CellPos {
        row: used.first.row,
        col: used.last.col + 1,
    };
    let right = CellsRef {
        sheet: used.sheet.clone(),
        first: corner,
        last: corner,
    };
    let name = NameRef {
        name: PROFILE_NAME.to_owned(),
        sheet: None,
    };
    let steps: [(&str, Vec<Operation>); 5] = [
        (
            EXTRA_OPERATIONS[0],
            vec![Operation::FindReplace {
                within: table.clone().into(),
                search: Search {
                    text: flow.key_header.to_owned(),
                    matching: Matching::Contains,
                    case_sensitive: true,
                    by_row: false,
                    syntax: sheetrs_ops::Syntax::Text,
                    look_in: SearchIn::Formulas,
                    filtered_rows: false,
                },
                replacement: REPLACEMENT.to_owned(),
            }],
        ),
        (
            EXTRA_OPERATIONS[1],
            vec![
                Operation::Copy {
                    target: used.into(),
                },
                Operation::Paste {
                    target: right.into(),
                },
            ],
        ),
        (
            EXTRA_OPERATIONS[2],
            vec![Operation::AddName {
                target: name.clone(),
                expression: format!("{}!$A$1", flow.table),
            }],
        ),
        (EXTRA_OPERATIONS[3], vec![Operation::delete_name(name)]),
        (
            EXTRA_OPERATIONS[4],
            vec![Operation::RenameSheet {
                sheet: flow.table.to_owned(),
                name: format!("{}_R", flow.table),
            }],
        ),
    ];
    for (name, operations) in steps {
        let started = start_phase();
        let outcome = operations
            .iter()
            .try_for_each(|operation| apply(workbook, operation));
        let elapsed = started.elapsed().as_millis();
        let peak = status_kib("VmHWM");
        match outcome {
            Ok(()) => println!("extra\t{name}\t{elapsed}\tpeak_kib={peak}"),
            Err(error) => println!("extra\t{name}\tfailed\t{error}"),
        }
    }
    Ok(())
}

fn label(operation: &Operation) -> String {
    let (verb, target) = match operation {
        Operation::Hide { target } => ("hide", target),
        Operation::Show { target } => ("show", target),
        Operation::ToValues { target } => ("to_values", target),
        Operation::Delete { target } => ("delete", target),
        other => return format!("{other:?}").chars().take(30).collect(),
    };
    let places: Vec<String> = target
        .literal()
        .unwrap_or_default()
        .iter()
        .map(|reference| match reference {
            Reference::Sheet(found) => found.sheet.clone(),
            Reference::Columns(found) => format!("{} x{} columns", found.sheet, found.count),
            Reference::Rows(found) => format!("{} x{} rows", found.sheet, found.count),
            Reference::Cells(found) => found.sheet.clone(),
            Reference::Name(found) => found.name.clone(),
        })
        .collect();
    format!("{verb} {}", places.join(", "))
}

/// The plan as lines of JSON for the script that applies it through UNO: one line for each
/// run of rows or columns that is deleted or hidden and each rectangle that is converted.
fn plan_json(workbook: &Workbook, operations: &[Operation]) -> String {
    let mut lines: Vec<String> = Vec::new();
    for operation in operations {
        match operation {
            Operation::Hide { target } => {
                let runs: Vec<(String, String)> = target
                    .literal()
                    .unwrap_or_default()
                    .into_iter()
                    .filter_map(|reference| match reference {
                        Reference::Rows(rows) => {
                            Some((rows.sheet, format!("[{},{}]", rows.first, rows.count)))
                        }
                        _ => None,
                    })
                    .collect();
                if let Some((sheet, _)) = runs.first() {
                    let runs: Vec<&str> = runs.iter().map(|(_, run)| run.as_str()).collect();
                    lines.push(format!(
                        "{{\"op\":\"hide_rows\",\"sheet\":\"{sheet}\",\"runs\":[{}]}}",
                        runs.join(",")
                    ));
                }
            }
            Operation::ToValues { target } => {
                for reference in target.literal().unwrap_or_default() {
                    // Columns are converted down to the last row that holds data.
                    let cells = match reference {
                        Reference::Cells(cells) => cells,
                        Reference::Columns(columns) => {
                            let sheet = Reference::Sheet(SheetRef {
                                sheet: columns.sheet.clone(),
                            });
                            let last_row = used_range(workbook, &sheet)
                                .ok()
                                .flatten()
                                .map_or(0, |used| used.last.row);
                            CellsRef {
                                sheet: columns.sheet,
                                first: CellPos {
                                    row: 0,
                                    col: columns.first,
                                },
                                last: CellPos {
                                    row: last_row,
                                    col: columns.first + columns.count - 1,
                                },
                            }
                        }
                        _ => continue,
                    };
                    lines.push(format!(
                        "{{\"op\":\"to_values\",\"sheet\":\"{}\",\"first\":[{},{}],\"last\":[{},{}]}}",
                        cells.sheet, cells.first.row, cells.first.col, cells.last.row, cells.last.col
                    ));
                }
            }
            Operation::Delete { target } => {
                for reference in target.literal().unwrap_or_default() {
                    match reference {
                        Reference::Rows(rows) => lines.push(format!(
                            "{{\"op\":\"delete_rows\",\"sheet\":\"{}\",\"first\":{},\"count\":{}}}",
                            rows.sheet, rows.first, rows.count
                        )),
                        Reference::Columns(columns) => lines.push(format!(
                            "{{\"op\":\"delete_columns\",\"sheet\":\"{}\",\"first\":{},\"count\":{}}}",
                            columns.sheet, columns.first, columns.count
                        )),
                        _ => {}
                    }
                }
            }
            _ => {}
        }
    }
    lines.join("\n") + "\n"
}

/// How many rows the operations hide.
fn rows_hidden(operations: &[Operation]) -> u32 {
    operations
        .iter()
        .map(|operation| match operation {
            Operation::Hide { target } => target
                .literal()
                .unwrap_or_default()
                .iter()
                .map(|reference| match reference {
                    Reference::Rows(rows) => rows.count,
                    _ => 0,
                })
                .sum(),
            _ => 0,
        })
        .sum()
}
