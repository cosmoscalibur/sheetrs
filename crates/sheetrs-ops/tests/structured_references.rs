//! A structured reference keeps its text when lines are deleted, and its formula is flagged to be
//! calculated again.

use std::error::Error as StdError;

use sheetrs_core::{Cell, CellPos, Formula, Table, Value, Workbook};
use sheetrs_ops::{Operation, apply};

#[test]
fn a_deletion_in_a_table_marks_the_formulas_that_read_it_in_another_sheet()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut data = workbook.sheet_builder("Data");
    data.add_table(Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 0 }, CellPos { row: 3, col: 0 }),
        header: true,
        totals: false,
        columns: vec!["Col".to_owned()],
    });
    data.finish();
    let mut report = workbook.sheet_builder("Report");
    report.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(6.0),
            formula: Some(Formula::Text("SUM(Table1[Col])".to_owned())),
            stale: false,
        },
    )?;
    report.finish();
    apply(&mut workbook, &Operation::delete_rows("Data", 1, 1))?;
    let report = workbook.sheet("Report").ok_or("no sheet")?;
    let cell = report.get(CellPos { row: 0, col: 0 }).ok_or("no cell")?;
    assert!(cell.stale);
    let data = workbook.sheet("Data").ok_or("no sheet")?;
    let table = data.named_tables().first().ok_or("no table")?;
    assert_eq!(table.area.1, CellPos { row: 2, col: 0 });
    Ok(())
}
