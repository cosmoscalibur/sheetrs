//! The text of a formula that cannot be read calculates to the error of its kind and gives way to
//! the result that its file cached when it has no kind of error; a text left open calculates
//! closed. A text that names an external workbook by a number that no external link has is
//! `#NAME?`. The text is kept as the file wrote it.

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn formula(text: &str) -> Cell {
    Cell {
        value: Value::Number(42.0),
        formula: Some(Formula::Text(text.to_owned())),
        stale: true,
    }
}

const TEXTS: [(&str, Option<&str>); 15] = [
    ("A1+", Some("Err:520")),
    ("SUM(A1:A2)+", Some("Err:520")),
    ("A1:", Some("Err:520")),
    ("Table1[Col]", Some("Err:509")),
    ("SUM(Table1[Col])", Some("Err:508")),
    ("*1", Some("Err:510")),
    ("1+*2", Some("Err:510")),
    ("SUM(1,*2)", Some("Err:510")),
    ("(1+)", Some("Err:511")),
    ("SUM(1+,2)", Some("Err:511")),
    ("(-)", Some("Err:511")),
    ("ROUND(1+", Some("Err:511")),
    ("SUM(1,2))", Some("Err:508")),
    ("[1]Ext!A1", Some("Err:540")),
    // No external link has the number 2.
    ("[2]Ext!A1", Some("#NAME?")),
];

/// The workbook with each text of `TEXTS` as the formula of a cell of the column B, calculated.
fn calculated_texts() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    workbook.add_numbered_external_link(1, "ext.xlsx");
    let mut builder = workbook.sheet_builder("S");
    for (row, (text, _)) in TEXTS.iter().enumerate() {
        builder.set(
            CellPos {
                row: u32::try_from(row)?,
                col: 1,
            },
            &formula(text),
        )?;
    }
    builder.finish();
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    Ok(workbook)
}

#[test]
fn unreadable_texts_calculate_to_their_error() -> TestResult {
    let workbook = calculated_texts()?;
    let view = workbook.sheet("S").expect("sheet");
    for (row, (text, error)) in TEXTS.iter().enumerate() {
        let cell = view
            .get(CellPos {
                row: u32::try_from(row)?,
                col: 1,
            })
            .expect("cell");
        match error {
            Some(error) => assert_eq!(
                cell.to_cell().value,
                Value::Error(sheetrs_core::ErrorKind::from_text(error)),
                "{text}"
            ),
            None => assert_eq!(cell.to_cell().value, Value::Number(42.0), "{text}"),
        }
    }
    Ok(())
}

/// The text is kept as it was, not repaired.
#[test]
fn an_unreadable_text_is_kept_as_it_was_written() -> TestResult {
    let workbook = calculated_texts()?;
    let view = workbook.sheet("S").expect("sheet");
    for (row, (text, _)) in TEXTS.iter().enumerate() {
        let cell = view
            .get(CellPos {
                row: u32::try_from(row)?,
                col: 1,
            })
            .expect("cell");
        assert_eq!(
            cell.to_cell().formula,
            Some(Formula::Text((*text).to_owned())),
            "{text}"
        );
    }
    Ok(())
}

#[test]
fn a_text_left_open_calculates_closed() -> TestResult {
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S");
    builder.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(5.0),
            formula: None,
            stale: false,
        },
    )?;
    builder.set(CellPos { row: 0, col: 1 }, &formula("SUM(A1,(A1+2"))?;
    builder.finish();
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let cell = workbook
        .sheet("S")
        .expect("sheet")
        .get(CellPos { row: 0, col: 1 })
        .expect("cell")
        .to_cell();
    assert_eq!(cell.value, Value::Number(12.0));
    assert_eq!(cell.formula, Some(Formula::Text("SUM(A1,(A1+2".to_owned())));
    Ok(())
}
