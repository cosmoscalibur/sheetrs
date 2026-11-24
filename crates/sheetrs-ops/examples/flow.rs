//! Runs the production flow on a workbook: `flow <input.xlsx> <output.xlsx>`. It prints the plan
//! as counts and the time of each step; the output describes private workbooks and is for
//! reading in the terminal.

use std::fs::File;
use std::time::Instant;

use std::time::Duration;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::Workbook;
use sheetrs_ops::{Operation, Rules, apply, plan};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(input), Some(output)) = (arguments.next(), arguments.next()) else {
        return Err("usage: flow <input.xlsx> <output.xlsx>".into());
    };
    let started = Instant::now();
    let mut workbook = sheetrs_xlsx::read(File::open(input)?)?;
    println!("read {:?}", started.elapsed());
    let rules = Rules {
        table: "INPUTS",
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
    let operations = plan(&workbook, &rules)?;
    println!("planned {:?}", started.elapsed());
    let hidden: u32 = operations
        .iter()
        .map(|operation| match operation {
            Operation::HideRows { runs, .. } => runs.iter().map(|(_, count)| *count).sum(),
            _ => 0,
        })
        .sum();
    println!("operations {}, rows hidden {hidden}", operations.len());
    for operation in &operations {
        match operation {
            Operation::DeleteColumns {
                sheet,
                first,
                count,
            } => {
                println!("delete columns of {sheet}: from {first}, {count}");
            }
            Operation::ToValues { sheet, first, last } => {
                println!("to values in {sheet}: {first:?} to {last:?}");
            }
            _ => {}
        }
    }
    if let Ok(path) = std::env::var("PLAN_JSON") {
        std::fs::write(path, plan_json(&operations))?;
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

/// The plan as lines of JSON for the script that applies it with the oracle.
fn plan_json(operations: &[Operation]) -> String {
    let lines: Vec<String> = operations
        .iter()
        .map(|operation| match operation {
            Operation::HideRows { sheet, runs } => {
                let runs: Vec<String> = runs
                    .iter()
                    .map(|(first, count)| format!("[{first},{count}]"))
                    .collect();
                format!(
                    "{{\"op\":\"hide_rows\",\"sheet\":\"{sheet}\",\"runs\":[{}]}}",
                    runs.join(",")
                )
            }
            Operation::ToValues { sheet, first, last } => format!(
                "{{\"op\":\"to_values\",\"sheet\":\"{sheet}\",\"first\":[{},{}],\"last\":[{},{}]}}",
                first.row, first.col, last.row, last.col
            ),
            Operation::DeleteColumns { sheet, first, count } => format!(
                "{{\"op\":\"delete_columns\",\"sheet\":\"{sheet}\",\"first\":{first},\"count\":{count}}}"
            ),
            Operation::DeleteRows { sheet, first, count } => format!(
                "{{\"op\":\"delete_rows\",\"sheet\":\"{sheet}\",\"first\":{first},\"count\":{count}}}"
            ),
            Operation::Clear { .. }
            | Operation::ClearSelected
            | Operation::Copy { .. }
            | Operation::Cut { .. }
            | Operation::Paste { .. }
            | Operation::PasteSpecial { .. }
            | Operation::ToValuesSelected
            | Operation::ToValuesRanges { .. }
            | Operation::Select { .. }
            | Operation::Find { .. }
            | Operation::FindReplace { .. }
            | Operation::DeleteRowRuns { .. }
            | Operation::DeleteColumnRuns { .. }
            | Operation::AddRows { .. }
            | Operation::AddColumns { .. }
            | Operation::ShowRows { .. }
            | Operation::HideColumns { .. }
            | Operation::ShowColumns { .. }
            | Operation::AddSheet { .. }
            | Operation::DuplicateSheet { .. }
            | Operation::MoveSheet { .. }
            | Operation::DeleteSheet { .. }
            | Operation::HideSheet { .. }
            | Operation::ShowSheet { .. }
            | Operation::Calculate { .. }
            | Operation::CalculateAll { .. }
            | Operation::AddName { .. }
            | Operation::DeleteName { .. }
            | Operation::RenameName { .. }
            | Operation::RenameSheet { .. } => {
                unreachable!("the plan of the flow has only deletions, hiding and values")
            }
        })
        .collect();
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
            Operation::DeleteRows { .. }
            | Operation::DeleteColumns { .. }
            | Operation::DeleteRowRuns { .. }
            | Operation::DeleteColumnRuns { .. }
            | Operation::AddRows { .. }
            | Operation::AddColumns { .. } => {
                deleting += elapsed;
                calculated = false;
            }
            Operation::ToValues { .. } | Operation::ToValuesRanges { .. } => {
                converting += elapsed;
            }
            Operation::HideRows { .. } => hiding += elapsed,
            Operation::Clear { .. }
            | Operation::ClearSelected
            | Operation::Copy { .. }
            | Operation::Cut { .. }
            | Operation::Paste { .. }
            | Operation::PasteSpecial { .. }
            | Operation::ToValuesSelected
            | Operation::Select { .. }
            | Operation::Find { .. }
            | Operation::FindReplace { .. }
            | Operation::ShowRows { .. }
            | Operation::HideColumns { .. }
            | Operation::ShowColumns { .. }
            | Operation::AddSheet { .. }
            | Operation::DuplicateSheet { .. }
            | Operation::MoveSheet { .. }
            | Operation::DeleteSheet { .. }
            | Operation::HideSheet { .. }
            | Operation::ShowSheet { .. }
            | Operation::Calculate { .. }
            | Operation::CalculateAll { .. }
            | Operation::AddName { .. }
            | Operation::DeleteName { .. }
            | Operation::RenameName { .. }
            | Operation::RenameSheet { .. } => {
                unreachable!("the flow has only deletions, hiding and values")
            }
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
