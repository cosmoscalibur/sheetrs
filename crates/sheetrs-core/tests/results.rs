//! The result of a formula cell is replaced in place.

use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, Value, ValueRef, Workbook};

fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(1.0),
            formula: Some(Formula::Text("1+0".to_owned())),
            stale: true,
        },
    )?;
    sheet.finish();
    Ok(workbook)
}

#[test]
fn a_text_result_replaces_the_value() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let pos = CellPos { row: 0, col: 0 };
    assert!(workbook.set_result(0, pos, &Value::Text("hello".into()))?);
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    assert_eq!(
        sheet.get(pos).ok_or("no cell")?.value,
        ValueRef::Text("hello")
    );
    Ok(())
}

#[test]
fn a_boolean_result_replaces_the_value() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let pos = CellPos { row: 0, col: 0 };
    assert!(workbook.set_result(0, pos, &Value::Bool(true))?);
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    assert_eq!(sheet.get(pos).ok_or("no cell")?.value, ValueRef::Bool(true));
    Ok(())
}

#[test]
fn an_error_result_replaces_the_value() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let pos = CellPos { row: 0, col: 0 };
    assert!(workbook.set_result(0, pos, &Value::Error(ErrorKind::Na))?);
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    assert_eq!(
        sheet.get(pos).ok_or("no cell")?.value,
        ValueRef::Error(ErrorKind::Na)
    );
    Ok(())
}

#[test]
fn a_number_result_replaces_the_value() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let pos = CellPos { row: 0, col: 0 };
    assert!(workbook.set_result(0, pos, &Value::Number(2.5))?);
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    assert_eq!(
        sheet.get(pos).ok_or("no cell")?.value,
        ValueRef::Number(2.5)
    );
    Ok(())
}

#[test]
fn a_result_clears_the_stale_mark() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let pos = CellPos { row: 0, col: 0 };
    assert!(workbook.set_result(0, pos, &Value::Number(2.5))?);
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    assert!(!sheet.get(pos).ok_or("no cell")?.stale);
    Ok(())
}

#[test]
fn a_result_keeps_the_formula() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    let pos = CellPos { row: 0, col: 0 };
    assert!(workbook.set_result(0, pos, &Value::Number(2.5))?);
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    assert!(sheet.get(pos).ok_or("no cell")?.formula.is_some());
    Ok(())
}

#[test]
fn a_result_for_a_place_without_a_cell_changes_nothing() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = workbook()?;
    assert!(!workbook.set_result(0, CellPos { row: 5, col: 0 }, &Value::Number(1.0))?);
    assert!(!workbook.set_result(0, CellPos { row: 0, col: 3 }, &Value::Number(1.0))?);
    assert!(!workbook.set_result(4, CellPos { row: 0, col: 0 }, &Value::Number(1.0))?);
    Ok(())
}
