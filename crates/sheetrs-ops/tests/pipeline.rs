//! The chained edits of a book run as the operations they write.

use sheetrs_core::{Cell, CellPos, LineVisibility, NamedExpression, Value, Workbook};
use sheetrs_ops::{
    Book, CellsRef, Clipboard, ColumnsRef, Error, NameRef, Operation, Reference, RowsRef, Search,
    parse_address,
};

type TestResult = Result<(), Box<dyn std::error::Error>>;

fn now() -> sheetrs_calc::Clock {
    sheetrs_calc::Clock::Fixed(45_000.0)
}

fn pos(row: u32, col: u32) -> CellPos {
    CellPos { row, col }
}

/// A sheet `calc` with the texts `total` and `other` in the column H, and `inputs` naming A1:A2.
fn workbook() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("calc");
    for (at, value) in [
        (pos(0, 0), Value::Number(1.0)),
        (pos(1, 0), Value::Number(2.0)),
        (pos(0, 7), Value::Text("total".into())),
        (pos(1, 7), Value::Text("other".into())),
    ] {
        sheet.set(
            at,
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    workbook.define_name_replacing(NamedExpression {
        name: "inputs".into(),
        scope: None,
        expression: "calc!$A$1:$A$2".into(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    Ok(workbook)
}

fn value(workbook: &Workbook, row: u32, col: u32) -> Value {
    workbook
        .sheet("calc")
        .and_then(|sheet| {
            sheet
                .cells_in(pos(row, col), pos(row, col))
                .next()
                .map(|(_, cell)| cell.to_cell().value)
        })
        .unwrap_or(Value::Empty)
}

#[test]
fn an_address_writes_a_reference_of_each_kind() -> TestResult {
    let sheet = || "S 1".to_owned();
    let cells = |first, last| {
        Reference::from(CellsRef {
            sheet: sheet(),
            first,
            last,
        })
    };
    for (address, expected) in [
        ("S 1!B2", cells(pos(1, 1), pos(1, 1))),
        ("S 1!A1:$C$3", cells(pos(0, 0), pos(2, 2))),
        (
            "'S 1'!H",
            ColumnsRef {
                sheet: sheet(),
                first: 7,
                count: 1,
            }
            .into(),
        ),
        (
            "S 1!2:4",
            RowsRef {
                sheet: sheet(),
                first: 1,
                count: 3,
            }
            .into(),
        ),
        (
            "S 1!totals",
            NameRef {
                name: "totals".into(),
                sheet: Some(sheet()),
            }
            .into(),
        ),
        (
            "inputs",
            NameRef {
                name: "inputs".into(),
                sheet: None,
            }
            .into(),
        ),
    ] {
        assert_eq!(parse_address(address)?, expected, "{address}");
    }
    assert_eq!(
        parse_address("'it''s'!A1")?,
        CellsRef {
            sheet: "it's".into(),
            first: pos(0, 0),
            last: pos(0, 0),
        }
        .into()
    );
    Ok(())
}

#[test]
fn an_address_that_writes_nothing_is_refused() {
    for address in ["", "S!", "!A1", "'S!A1", "S!B:A", "S!A:3", "S!0"] {
        assert!(
            matches!(parse_address(address), Err(Error::InvalidAddress(_))),
            "{address:?}"
        );
    }
}

#[test]
fn a_chain_runs_its_operations_in_order() -> TestResult {
    let edited = Book::new(workbook()?)
        .select((Search::containing("total"), "calc!H"))
        .clear(false)
        .delete_columns("calc!G")
        .select("calc!2")
        .hide()
        .apply(now())?;
    assert_eq!(value(&edited, 0, 6), Value::Empty);
    assert_eq!(value(&edited, 1, 6), Value::Text("other".into()));
    assert_eq!(
        edited
            .sheet("calc")
            .and_then(|sheet| sheet.row_attrs_at(1))
            .map(|attrs| attrs.visibility),
        Some(LineVisibility::Hidden)
    );
    Ok(())
}

#[test]
fn a_chain_copies_a_name_and_pastes_it() -> TestResult {
    let edited = Book::new(workbook()?)
        .select("inputs")
        .copy()
        .select("calc!C1")
        .paste()
        .apply(now())?;
    assert_eq!(value(&edited, 1, 2), Value::Number(2.0));
    Ok(())
}

#[test]
fn a_bad_address_stops_the_chain_before_it_changes_anything() -> TestResult {
    let result = Book::new(workbook()?)
        .select("calc!1")
        .delete()
        .select("calc!B:A")
        .hide()
        .apply(now());
    assert!(matches!(result, Err(Error::InvalidAddress(_))));
    Ok(())
}

#[test]
fn the_waiting_operations_are_those_the_chain_asked_for() -> TestResult {
    let book = Book::new(workbook()?)
        .delete_rows("calc!2")
        .select("calc!A1")
        .to_values();
    assert!(matches!(
        book.operations(),
        [Operation::Delete { .. }, Operation::ToValues { .. }]
    ));
    Ok(())
}

#[test]
fn lines_of_the_other_kind_are_not_deleted_as_all_lines() -> TestResult {
    for book in [
        Book::new(workbook()?).delete_columns("calc!5"),
        Book::new(workbook()?).insert_rows("calc!H"),
    ] {
        assert!(matches!(book.apply(now()), Err(Error::InvalidAddress(_))));
    }
    Ok(())
}

#[test]
fn a_clipboard_can_be_shared_between_books() -> TestResult {
    let clipboard = Clipboard::new();
    Book::new(workbook()?)
        .with_clipboard(clipboard.clone())
        .select("inputs")
        .copy()
        .apply(now())?;
    let edited = Book::new(workbook()?)
        .with_clipboard(clipboard)
        .select("calc!C1")
        .paste()
        .apply(now())?;
    assert_eq!(value(&edited, 1, 2), Value::Number(2.0));
    Ok(())
}
