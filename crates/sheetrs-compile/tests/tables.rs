//! The compiled form of a workbook keeps the tables that structured references read.

use std::error::Error as StdError;

use sheetrs_compile::{decode, encode};
use sheetrs_core::{CellPos, Table, Workbook};

#[test]
fn a_table_is_in_the_compiled_workbook() -> Result<(), Box<dyn StdError>> {
    let table = Table {
        name: "Table1".to_owned(),
        area: (CellPos { row: 0, col: 2 }, CellPos { row: 3, col: 3 }),
        header: true,
        totals: true,
        columns: vec!["Col".to_owned(), "Col2".to_owned()],
    };
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_table(table.clone());
    sheet.finish();
    let (bytes, _) = encode(&workbook, None)?;
    let read = decode(&bytes)?;
    let sheet = read.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.named_tables(), [table]);
    Ok(())
}
