//! The production flow composed from `find`, `select`, `offset`, `used_range` and `span`.

use sheetrs_core::{Cell, CellPos, Value, Workbook};
use sheetrs_ops::{ColumnsRef, Operation, Refs};

#[path = "../examples/support/production_flow.rs"]
mod production_flow;
use production_flow::{Flow, FlowError, operations};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn number(value: f64) -> Cell {
    Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    }
}

fn text(value: &str) -> Cell {
    Cell {
        value: Value::Text(value.into()),
        formula: None,
        stale: false,
    }
}

/// A table whose headers are in row 2, with the key in column F (5), the filter in column D (3)
/// and the last column M (12); the rows whose cell of the filter column shows "1" are hidden, a
/// text "1" as well as the number.
fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook_with(&[])
}

/// The same workbook with more cells in the table.
fn workbook_with(extra: &[(u32, u32, Cell)]) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut table = workbook.sheet_builder("INPUTS");
    table.set(CellPos { row: 0, col: 0 }, &text("title"))?;
    table.set(CellPos { row: 2, col: 0 }, &text("id"))?;
    table.set(CellPos { row: 2, col: 3 }, &text("Filter"))?;
    table.set(CellPos { row: 2, col: 5 }, &text("Key"))?;
    table.set(CellPos { row: 2, col: 12 }, &text("External"))?;
    for (row, filter) in [(3, 1.0), (4, 0.0), (5, 0.0), (6, 1.0), (7, 2.0)] {
        table.set(CellPos { row, col: 3 }, &number(filter))?;
        table.set(CellPos { row, col: 12 }, &number(7.0))?;
    }
    table.set(CellPos { row: 8, col: 3 }, &text("1"))?;
    for (row, col, cell) in extra {
        table.set(
            CellPos {
                row: *row,
                col: *col,
            },
            cell,
        )?;
    }
    table.finish();
    let mut other = workbook.sheet_builder("OTHER");
    other.set(CellPos { row: 0, col: 3 }, &text("data"))?;
    other.finish();
    let mut untouched = workbook.sheet_builder("FIRST");
    untouched.set(CellPos { row: 0, col: 1 }, &text("data"))?;
    untouched.finish();
    Ok(workbook)
}

fn flow<'a>() -> Flow<'a> {
    Flow {
        table: "INPUTS",
        header_row: 2,
        key_header: "Key",
        filter_header: "Filter",
        hidden_text: "1",
        columns_kept: 5,
        other_sheets: &["OTHER", "FIRST"],
    }
}

fn columns(sheet: &str, first: u32, count: u32) -> Refs {
    ColumnsRef {
        sheet: sheet.to_owned(),
        first,
        count,
    }
    .into()
}

#[test]
fn the_flow_hides_converts_and_deletes() -> TestResult {
    let operations = operations(&workbook()?, &flow())?;
    assert_eq!(
        operations,
        vec![
            Operation::hide_rows("INPUTS", &[(3, 1), (6, 1), (8, 1)]),
            Operation::ToValues {
                target: columns("INPUTS", 5, 1)
            },
            Operation::ToValues {
                target: columns("INPUTS", 11, 2)
            },
            Operation::Delete {
                target: columns("INPUTS", 1, 4)
            },
            Operation::Delete {
                target: columns("OTHER", 1, 2)
            },
        ]
    );
    Ok(())
}

#[test]
fn a_missing_header_stops_the_flow() -> TestResult {
    let mut missing = flow();
    missing.filter_header = "Absent";
    assert!(matches!(
        operations(&workbook()?, &missing),
        Err(FlowError::Header(_))
    ));
    Ok(())
}

/// The headers are looked for in the row given: row 0 holds none of them.
#[test]
fn headers_absent_from_the_row_given_stop_the_flow() -> TestResult {
    let mut wrong_row = flow();
    wrong_row.header_row = 0;
    assert!(matches!(
        operations(&workbook()?, &wrong_row),
        Err(FlowError::Header(_))
    ));
    Ok(())
}

#[test]
fn rows_up_to_the_header_are_never_hidden() -> TestResult {
    // A 1 in the filter column above the header.
    let book = workbook_with(&[(0, 3, number(1.0)), (2, 4, number(1.0))])?;
    let operations = operations(&book, &flow())?;
    assert_eq!(
        operations[0],
        Operation::hide_rows("INPUTS", &[(3, 1), (6, 1), (8, 1)])
    );
    Ok(())
}

#[test]
fn a_duplicate_header_stops_the_flow() -> TestResult {
    let book = workbook_with(&[(2, 8, text("Key"))])?;
    assert!(matches!(
        operations(&book, &flow()),
        Err(FlowError::Header(_))
    ));
    Ok(())
}

#[test]
fn no_hidden_row_and_no_column_to_delete_leave_no_operation() -> TestResult {
    let mut book = Workbook::new();
    let mut table = book.sheet_builder("INPUTS");
    table.set(CellPos { row: 0, col: 1 }, &text("Key"))?;
    table.set(CellPos { row: 0, col: 2 }, &text("Filter"))?;
    table.set(CellPos { row: 1, col: 2 }, &number(0.0))?;
    table.finish();
    let flow = Flow {
        table: "INPUTS",
        header_row: 0,
        key_header: "Key",
        filter_header: "Filter",
        hidden_text: "1",
        columns_kept: 5,
        other_sheets: &[],
    };
    // The key is in column B: nothing is hidden, nothing is deleted, the key becomes values and
    // the table does not reach the columns after the kept ones.
    assert_eq!(
        operations(&book, &flow)?,
        vec![Operation::ToValues {
            target: columns("INPUTS", 1, 1)
        }]
    );
    Ok(())
}

#[test]
fn a_missing_sheet_stops_the_flow() -> TestResult {
    let mut missing = flow();
    missing.other_sheets = &["Nope"];
    assert!(matches!(
        operations(&workbook()?, &missing),
        Err(FlowError::Reference(_))
    ));
    Ok(())
}
