//! The compiled form of a workbook keeps the tables that structured references read.

use std::error::Error as StdError;

use sheetrs_compile::{decode, encode};
use sheetrs_core::{CachedValue, CellPos, ExternalCache, NamedExpression, Table, Workbook};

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

#[test]
fn the_caches_of_other_documents_and_the_base_of_a_name_are_in_the_compiled_workbook()
-> Result<(), Box<dyn StdError>> {
    let cache = ExternalCache {
        sheets: vec![(
            "Data".to_owned(),
            [
                (CellPos { row: 0, col: 0 }, CachedValue::Number(5.0)),
                (
                    CellPos { row: 2, col: 1 },
                    CachedValue::Text("x".to_owned()),
                ),
            ]
            .into(),
        )],
    };
    let name = NamedExpression {
        name: "here".to_owned(),
        scope: None,
        expression: "1".to_owned(),
        base: CellPos { row: 4, col: 2 },
        base_sheet: 0,
        hidden: false,
    };
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    workbook.add_numbered_external_link(1, "file:///tmp/a.ods");
    workbook.set_external_cache(1, cache.clone());
    workbook.define_name(name.clone());
    let (bytes, _) = encode(&workbook, None)?;
    let read = decode(&bytes)?;
    assert_eq!(read.external_cache(1), Some(&cache));
    assert_eq!(read.external_number_of("file:///tmp/a.ods"), Some(1));
    assert_eq!(read.names(), [name]);
    Ok(())
}
