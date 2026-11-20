//! The plan of the production flow.

use sheetrs_core::{Cell, CellPos, Value, Workbook};
use sheetrs_ops::{Operation, PlanError, Rules, plan};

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

/// A table whose key is in column F (5), whose filter is in column D (3) and whose last column is
/// M (12); the rows with a 1 in the filter column are the ones that are hidden.
fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut table = workbook.sheet_builder("INPUTS");
    table.set(CellPos { row: 0, col: 0 }, &text("id"))?;
    table.set(CellPos { row: 0, col: 3 }, &text("Filter"))?;
    table.set(CellPos { row: 0, col: 5 }, &text("Key"))?;
    table.set(CellPos { row: 0, col: 12 }, &text("External"))?;
    for (row, filter) in [(1, 1.0), (2, 0.0), (3, 0.0), (4, 1.0), (5, 2.0)] {
        table.set(CellPos { row, col: 3 }, &number(filter))?;
        table.set(CellPos { row, col: 12 }, &number(7.0))?;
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

fn rules<'a>() -> Rules<'a> {
    Rules {
        table: "INPUTS",
        key_header: "Key",
        filter_header: "Filter",
        hidden_value: 1.0,
        columns_kept: 5,
        other_sheets: &["OTHER", "FIRST"],
    }
}

#[test]
fn the_plan_hides_the_rows_converts_the_columns_and_deletes_the_ones_before_the_key() -> TestResult
{
    let operations = plan(&workbook()?, &rules())?;
    let table = "INPUTS".to_owned();
    assert_eq!(
        operations,
        vec![
            Operation::HideRows {
                sheet: table.clone(),
                runs: vec![(1, 1), (4, 1)],
            },
            Operation::ToValues {
                sheet: table.clone(),
                first: CellPos { row: 0, col: 5 },
                last: CellPos { row: 5, col: 5 },
            },
            Operation::ToValues {
                sheet: table.clone(),
                first: CellPos { row: 0, col: 11 },
                last: CellPos { row: 5, col: 12 },
            },
            Operation::DeleteColumns {
                sheet: table,
                first: 1,
                count: 4,
            },
            Operation::DeleteColumns {
                sheet: "OTHER".to_owned(),
                first: 1,
                count: 2,
            },
        ]
    );
    Ok(())
}

#[test]
fn a_missing_header_stops_the_plan() -> TestResult {
    let mut missing = rules();
    missing.filter_header = "Absent";
    assert_eq!(
        plan(&workbook()?, &missing),
        Err(PlanError::NoSuchHeader("Absent".to_owned()))
    );
    Ok(())
}
