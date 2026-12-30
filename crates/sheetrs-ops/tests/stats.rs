//! What a run reports through `Stats`: the operations it applied, the passes that moved cells, and the
//! formulas that it calculated and found circular.

use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};
use sheetrs_ops::{Clipboard, Clock, Operation, Stats, execute, parse_address};
use sheetrs_testkit::ops;

type TestResult = Result<(), Box<dyn std::error::Error>>;

const NOW: Clock = Clock::Fixed(45_000.0);

/// `S1` with the numbers 1 to 3 in `A1:A3`, `B1 = SUM(A1:A3)`, `C1 = 5+1` and, when `circular`, `D1 = D1+1`.
fn book(circular: bool) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    let at = |row, col| CellPos { row, col };
    for (row, value) in [(0, 1.0), (1, 2.0), (2, 3.0)] {
        builder.set(
            at(row, 0),
            &Cell {
                value: Value::Number(value),
                formula: None,
                stale: false,
            },
        )?;
    }
    let mut formulas = vec![(0, 1, "SUM(A1:A3)", 6.0), (0, 2, "5+1", 6.0)];
    if circular {
        formulas.push((0, 3, "D1+1", 0.0));
    }
    for (row, col, text, value) in formulas {
        builder.set(
            at(row, col),
            &Cell {
                value: Value::Number(value),
                formula: Some(Formula::Text(text.to_owned())),
                stale: false,
            },
        )?;
    }
    builder.finish();
    Ok(workbook)
}

#[test]
fn a_run_counts_its_operations_its_rewrites_and_its_calculations() -> TestResult {
    let mut workbook = book(false)?;
    let stats = execute(
        &mut workbook,
        &[ops::delete_rows("S1", 1..2), ops::hide_columns("S1", 0..1)],
        NOW,
        &Clipboard::new(),
    )?;
    assert_eq!(
        stats,
        Stats {
            operations: 2,
            rewrites: 1,
            calculations: 1,
            calculated: 1,
            circular: 0,
            unchanged: Vec::new(),
        }
    );
    Ok(())
}

#[test]
fn only_the_formulas_that_the_operations_marked_are_calculated() -> TestResult {
    let mut workbook = book(false)?;
    let stats = execute(
        &mut workbook,
        &[ops::delete_rows("S1", 1..2)],
        NOW,
        &Clipboard::new(),
    )?;
    // `B1` reads the deleted row; `C1` reads nothing.
    assert_eq!(stats.calculated, 1);
    Ok(())
}

#[test]
fn the_formula_that_the_operations_marked_gets_its_new_value() -> TestResult {
    let mut workbook = book(false)?;
    execute(
        &mut workbook,
        &[ops::delete_rows("S1", 1..2)],
        NOW,
        &Clipboard::new(),
    )?;
    let sum = workbook
        .sheet("S1")
        .and_then(|view| view.get(CellPos { row: 0, col: 1 }))
        .map(|found| found.to_cell().value);
    assert_eq!(sum, Some(Value::Number(4.0)));
    Ok(())
}

#[test]
fn a_formula_that_reads_itself_is_counted_as_circular() -> TestResult {
    let mut workbook = book(true)?;
    workbook.mark_formulas_stale();
    let stats = execute(&mut workbook, &[], NOW, &Clipboard::new())?;
    assert_eq!((stats.calculated, stats.circular), (3, 1));
    Ok(())
}

#[test]
fn formulas_that_do_not_read_themselves_are_not_counted_as_circular() -> TestResult {
    let mut workbook = book(false)?;
    workbook.mark_formulas_stale();
    let stats = execute(&mut workbook, &[], NOW, &Clipboard::new())?;
    assert_eq!((stats.calculated, stats.circular), (2, 0));
    Ok(())
}

/// A step that the office ignores is named by its place among the operations given, whether or
/// not the plan merges others around it.
#[test]
fn the_operations_that_change_nothing_are_named() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for name in ["shown", "other"] {
        let mut builder = workbook.sheet_builder(name);
        builder.set(
            CellPos { row: 0, col: 0 },
            &Cell {
                value: Value::Number(1.0),
                formula: None,
                stale: false,
            },
        )?;
        builder.finish();
    }
    let operations = [
        Operation::delete_rows("shown!5:5")?,
        Operation::RenameSheet {
            sheet: "shown".to_owned(),
            name: "other".to_owned(),
        },
        Operation::hide_sheet("other"),
        Operation::hide_sheet("shown"),
        Operation::Paste {
            target: parse_address("shown!B2")?.into(),
        },
    ];
    let stats = execute(
        &mut workbook,
        &operations,
        Clock::Fixed(45_000.0),
        &Clipboard::new(),
    )?;
    assert_eq!(stats.unchanged, [1, 3, 4]);
    Ok(())
}
