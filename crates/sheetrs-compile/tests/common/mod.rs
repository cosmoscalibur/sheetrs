//! Workbooks for the tests, built cell by cell.

use sheetrs_core::{Cell, CellPos, CellRef, Formula, NamedExpression, Value, Workbook};

pub type TestResult = Result<(), Box<dyn std::error::Error>>;

pub fn at(address: &str) -> Result<CellPos, Box<dyn std::error::Error>> {
    let reference = CellRef::from_a1(address)?;
    Ok(CellPos {
        row: reference.row.index,
        col: reference.col.index,
    })
}

pub fn num(value: f64) -> Cell {
    Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    }
}

pub fn text(value: &str) -> Cell {
    Cell {
        value: Value::Text(value.into()),
        formula: None,
        stale: false,
    }
}

pub fn formula(body: &str) -> Cell {
    Cell {
        value: Value::Number(0.0),
        formula: Some(Formula::Text(body.to_owned())),
        stale: true,
    }
}

/// A sheet: its name and its cells by address.
pub type SheetSpec<'a> = (&'a str, Vec<(&'a str, Cell)>);

pub fn workbook(
    sheets: &[SheetSpec<'_>],
    names: &[(&str, &str)],
    arrays: &[(&str, &str, &str, &str)],
) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    for (name, cells) in sheets {
        let mut builder = workbook.sheet_builder(*name);
        for (sheet, first, last, text) in arrays {
            if sheet == name {
                builder.fill_array(at(first)?, at(last)?, text)?;
            }
        }
        for (address, cell) in cells {
            builder.set(at(address)?, cell)?;
        }
        builder.finish();
    }
    for (name, expression) in names {
        workbook.define_name(NamedExpression {
            name: (*name).to_owned(),
            scope: None,
            expression: (*expression).to_owned(),
            hidden: false,
        });
    }
    Ok(workbook)
}

/// A directory the tests write in: the one of the system, and `/tmp` under WASI, where the
/// standard library does not know one.
pub fn scratch() -> std::path::PathBuf {
    if cfg!(target_os = "wasi") {
        std::path::PathBuf::from("/tmp")
    } else {
        std::env::temp_dir()
    }
}
