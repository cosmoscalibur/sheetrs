//! Opening, saving and reading a workbook as bytes.

use std::error::Error as StdError;

use sheetrs_book::{Error, Format, Session, Value, read, values, write};
use sheetrs_ops::Clock;

type TestResult = Result<(), Box<dyn StdError>>;

#[test]
fn a_written_workbook_is_read_back_with_its_format() -> TestResult {
    let (workbook, format) = read(b"a,1\n,TRUE\n", "Data")?;
    assert_eq!(format, Format::Csv);
    for format in [Format::Xlsx, Format::Ods, Format::Csv] {
        let (again, found) = read(&write(&workbook, format)?, "Data")?;
        assert_eq!(found, format);
        assert_eq!(
            values(&again, "Data!A1:B2")?,
            [
                [Value::Text("a".into()), Value::Number(1.0)],
                [Value::Empty, Value::Text("TRUE".into())],
            ],
            "{format:?}"
        );
    }
    Ok(())
}

#[test]
fn rows_columns_and_sheets_stop_at_the_used_range() -> TestResult {
    let (workbook, _) = read(b"1,2\n3,4\n", "Data")?;
    let number = Value::Number;
    assert_eq!(values(&workbook, "Data!2:9")?, [[number(3.0), number(4.0)]]);
    assert_eq!(
        values(&workbook, "Data!B:D")?,
        [[number(2.0)], [number(4.0)]]
    );
    assert_eq!(values(&workbook, "Data!8:9")?, Vec::<Vec<Value>>::new());
    assert_eq!(
        values(&workbook, "Data!A3:A3")?,
        [[Value::Empty]],
        "cells that are asked for are given"
    );
    Ok(())
}

#[test]
fn a_compound_file_is_not_read_as_text() {
    let bytes = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    assert!(matches!(read(&bytes, "Data"), Err(Error::Unrecognized)));
}

#[test]
fn a_sheet_that_is_not_there_is_an_error() -> TestResult {
    let (workbook, _) = read(b"1\n", "Data")?;
    assert!(matches!(
        values(&workbook, "Other!A1"),
        Err(Error::Address(_))
    ));
    Ok(())
}

#[test]
fn a_range_written_backwards_is_read() -> TestResult {
    let (workbook, _) = read(b"1,2\n3,4\n", "Data")?;
    assert_eq!(
        values(&workbook, "Data!B2:A1")?,
        values(&workbook, "Data!A1:B2")?
    );
    Ok(())
}

#[test]
fn a_range_of_too_many_cells_is_an_error() -> TestResult {
    let (workbook, _) = read(b"1\n", "Data")?;
    assert!(matches!(
        values(&workbook, "Data!A1:XFD1048576"),
        Err(Error::TooManyCells(_))
    ));
    Ok(())
}

#[test]
fn markup_and_documents_are_not_read_as_text() {
    for bytes in [
        &b"<?xml version=\"1.0\"?>"[..],
        b"<HTML>",
        b"%PDF-1.7",
        &[0x1F, 0x8B, 8],
    ] {
        assert!(matches!(read(bytes, "Data"), Err(Error::Unrecognized)));
    }
}

#[test]
fn a_moment_of_the_host_is_a_serial_date_in_utc() -> TestResult {
    let session = Session::open(b"1\n", "Data")?;
    // 2026-01-01T12:00:00Z.
    assert_eq!(
        session.clock_at(1_767_268_800_000.0)?,
        Clock::Fixed(46_023.5)
    );
    assert!(matches!(session.clock_at(f64::NAN), Err(Error::Moment)));
    Ok(())
}

#[test]
fn a_moment_outside_the_years_of_a_workbook_is_an_error() -> TestResult {
    let session = Session::open(b"1\n", "Data")?;
    // 10000-01-01T00:00:00Z and the last millisecond before it.
    assert!(matches!(
        session.clock_at(253_402_300_800_000.0),
        Err(Error::Moment)
    ));
    assert!(session.clock_at(253_402_300_799_999.0).is_ok());
    Ok(())
}

#[test]
fn operations_wait_until_they_run() -> TestResult {
    let mut session = Session::open(b"a\nb\n", "Data")?;
    session.plan_at("Data!1:1", |book| book.delete_rows("Data!1:1"))?;
    assert_eq!(session.pending(), 1);
    assert!(matches!(
        session.values("Data!A1"),
        Err(Error::PendingOperations)
    ));
    let (stats, bytes) = session.written(Clock::Utc)?;
    assert_eq!((stats.operations, session.pending()), (1, 0));
    assert_eq!(bytes, b"b\n");
    Ok(())
}

#[test]
fn a_run_that_fails_leaves_no_workbook() -> TestResult {
    let mut session = Session::open(b"1\n", "Data")?;
    session.plan(|book| book.delete_sheet("Absent"))?;
    assert!(matches!(session.run(Clock::Utc), Err(Error::Address(_))));
    assert!(matches!(session.values("Data!A1"), Err(Error::Failed)));
    Ok(())
}
