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
fn a_result_replaces_the_value_and_clears_the_stale_mark() -> Result<(), Box<dyn std::error::Error>>
{
    let mut workbook = workbook()?;
    let pos = CellPos { row: 0, col: 0 };
    for (value, expected) in [
        (Value::Text("hello".into()), ValueRef::Text("hello")),
        (Value::Bool(true), ValueRef::Bool(true)),
        (Value::Error(ErrorKind::Na), ValueRef::Error(ErrorKind::Na)),
        (Value::Number(2.5), ValueRef::Number(2.5)),
    ] {
        assert!(workbook.set_result(0, pos, &value)?);
        let sheet = workbook.sheets().next().ok_or("no sheet")?;
        let cell = sheet.get(pos).ok_or("no cell")?;
        assert_eq!(cell.value, expected);
        assert!(!cell.stale);
        assert!(cell.formula.is_some());
    }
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
