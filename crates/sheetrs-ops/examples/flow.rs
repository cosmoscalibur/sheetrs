//! Runs the production flow on a workbook: `flow <input.xlsx> <output.xlsx>`. It prints the plan
//! as counts and the time of each step; the output describes private workbooks and is for
//! reading in the terminal.

use std::fs::File;
use std::time::Instant;

use std::time::Duration;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, Workbook};
use sheetrs_ops::{CellsRef, Operation, Reference, SheetRef, apply, used_range};

#[path = "support/production_flow.rs"]
mod production_flow;
use production_flow::Flow;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(input), Some(output)) = (arguments.next(), arguments.next()) else {
        return Err("usage: flow <input.xlsx> <output.xlsx>".into());
    };
    let started = Instant::now();
    let mut workbook = sheetrs_xlsx::read(File::open(input)?)?;
    println!("read {:?}", started.elapsed());
    let flow = Flow {
        table: "INPUTS",
        header_row: 0,
        key_header: "Code",
        filter_header: "Resumen Contadia",
        hidden_value: 1.0,
        columns_kept: 5,
        other_sheets: &[
            "INFO_PERSONAL",
            "AYUDA_MAPEADA",
            "BIENES",
            "DEUDAS",
            "INGRESOS",
            "RENTAS_LIQUIDAS",
        ],
    };
    let started = Instant::now();
    let operations = production_flow::operations(&workbook, &flow)?;
    println!("planned {:?}", started.elapsed());
    let hidden = rows_hidden(&operations);
    println!("operations {}, rows hidden {hidden}", operations.len());
    for operation in &operations {
        match operation {
            Operation::Delete { target } => {
                for reference in target.literal().unwrap_or_default() {
                    if let Reference::Columns(columns) = reference {
                        println!(
                            "delete columns of {}: from {}, {}",
                            columns.sheet, columns.first, columns.count
                        );
                    }
                }
            }
            Operation::ToValues { target } => {
                for reference in target.literal().unwrap_or_default() {
                    if let Reference::Cells(cells) = reference {
                        println!(
                            "to values in {}: {:?} to {:?}",
                            cells.sheet, cells.first, cells.last
                        );
                    }
                }
            }
            _ => {}
        }
    }
    if let Ok(path) = std::env::var("PLAN_JSON") {
        std::fs::write(path, plan_json(&workbook, &operations))?;
    }
    if std::env::var("PLAN_ONLY").is_ok() {
        return Ok(());
    }
    run_timed(&mut workbook, &operations)?;
    let started = Instant::now();
    sheetrs_xlsx::write(&workbook, File::create(output)?)?;
    println!("written {:?}", started.elapsed());
    Ok(())
}

/// The plan as lines of JSON for the script that applies it with the oracle: one line for each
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

/// Applies the plan as `sheetrs_ops::execute` does, and prints the time of each kind of step: the
/// calculations and each kind of operation.
fn run_timed(
    workbook: &mut Workbook,
    operations: &[Operation],
) -> Result<(), Box<dyn std::error::Error>> {
    let options = Options {
        now: Clock::System {
            utc_offset_minutes: -300,
        },
        all: false,
    };
    let (mut calculating, mut deleting, mut converting, mut hiding) = (
        Duration::ZERO,
        Duration::ZERO,
        Duration::ZERO,
        Duration::ZERO,
    );
    let mut calculated = false;
    let mut calculations = 0;
    for operation in operations {
        if matches!(operation, Operation::ToValues { .. }) && !calculated {
            let started = Instant::now();
            recalculate(workbook, options)?;
            println!(
                "calculation before the first replacement {:?}",
                started.elapsed()
            );
            calculating += started.elapsed();
            calculations += 1;
            calculated = true;
        }
        let started = Instant::now();
        apply(workbook, operation)?;
        let elapsed = started.elapsed();
        match operation {
            Operation::Delete { .. } | Operation::Insert { .. } => {
                deleting += elapsed;
                calculated = false;
            }
            Operation::ToValues { .. } => converting += elapsed,
            Operation::Hide { .. } => hiding += elapsed,
            _ => unreachable!("the flow has only deletions, hiding and values"),
        }
    }
    let started = Instant::now();
    recalculate(workbook, options)?;
    println!("calculation at the end {:?}", started.elapsed());
    calculating += started.elapsed();
    calculations += 1;
    println!("calculating {calculating:?} in {calculations} calculations");
    println!("deleting {deleting:?}");
    println!("replacing by values {converting:?}");
    println!("hiding rows {hiding:?}");
    Ok(())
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
