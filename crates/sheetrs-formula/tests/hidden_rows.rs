//! `SUBTOTAL` and `AGGREGATE` leave out the rows that are hidden, and the cells that hold
//! `SUBTOTAL` or `AGGREGATE`, as the oracle does.
//!
//! The numbers are the ones `LibreOffice` 26.8 gives for the same workbook, which
//! `sheetrs-ops` checks against it in `subtotal_aggregate_skip_hidden_rows`.

use std::error::Error as StdError;

use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, LineAttrs, LineVisibility, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const NOW: f64 = 46_000.5;

fn number(value: f64) -> Cell {
    Cell {
        value: Value::Number(value),
        formula: None,
        stale: false,
    }
}

fn formula(text: &str, value: f64) -> Cell {
    Cell {
        value: Value::Number(value),
        formula: Some(Formula::Text(text.to_owned())),
        stale: false,
    }
}

fn hide(
    workbook: &mut Workbook,
    sheet: usize,
    first: u32,
    last: u32,
) -> Result<(), Box<dyn StdError>> {
    let attrs = LineAttrs {
        visibility: LineVisibility::Hidden,
        ..LineAttrs::default()
    };
    workbook.replace_row_attrs(sheet, first, last, &attrs)?;
    Ok(())
}

/// `S1` and `S2` with the powers of two from 1 to 512 in `A2:A11` and a header in `A1`; the
/// rows 4 and 5 (4 and 8) of `S1` are hidden.
fn workbook() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    for name in ["S1", "S2"] {
        let mut sheet = workbook.sheet_builder(name);
        sheet.set(
            CellPos { row: 0, col: 0 },
            &Cell {
                value: Value::Text("h".into()),
                formula: None,
                stale: false,
            },
        )?;
        for (row, power) in (1..=10).zip(0..) {
            sheet.set(CellPos { row, col: 0 }, &number(f64::from(1_u32 << power)))?;
        }
        sheet.finish();
    }
    hide(&mut workbook, 0, 3, 4)?;
    Ok(workbook)
}

fn value(workbook: &Workbook, text: &str) -> Result<Value, Box<dyn StdError>> {
    let site = Site {
        workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 20 },
        now: NOW,
        resolver: None,
    };
    let expression = parse(
        text,
        Dialect::Ooxml,
        Context {
            names: &[],
            sheets: None,
        },
    )
    .map_err(|e| e.to_string())?;
    Ok(evaluate(&expression, &site))
}

fn numbers(workbook: &Workbook, cases: &[(&str, f64)]) -> Result<(), Box<dyn StdError>> {
    for (text, expected) in cases {
        assert_eq!(value(workbook, text)?, Value::Number(*expected), "{text}");
    }
    Ok(())
}

#[test]
fn subtotal_codes_101_111_skip_hidden() -> Result<(), Box<dyn StdError>> {
    let workbook = workbook()?;
    numbers(
        &workbook,
        &[
            ("SUBTOTAL(1,A2:A11)", 1023.0 / 10.0),
            ("SUBTOTAL(2,A2:A11)", 10.0),
            ("SUBTOTAL(3,A2:A11)", 10.0),
            ("SUBTOTAL(4,A2:A11)", 512.0),
            ("SUBTOTAL(5,A2:A11)", 1.0),
            ("SUBTOTAL(6,A2:A11)", 35_184_372_088_832.0),
            ("SUBTOTAL(9,A2:A11)", 1023.0),
            ("SUBTOTAL(101,A2:A11)", 1011.0 / 8.0),
            ("SUBTOTAL(102,A2:A11)", 8.0),
            ("SUBTOTAL(103,A2:A11)", 8.0),
            ("SUBTOTAL(104,A2:A11)", 512.0),
            ("SUBTOTAL(105,A2:A11)", 1.0),
            ("SUBTOTAL(106,A2:A11)", 1_099_511_627_776.0),
            ("SUBTOTAL(109,A2:A11)", 1011.0),
            ("SUBTOTAL(109.9,A2:A11)", 1011.0),
        ],
    )
}

/// The workbook of [`workbook`] with the rows 7 and 8 (32 and 64) of `S1` hidden by a filter.
fn filtered_workbook() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = workbook()?;
    let attrs = LineAttrs {
        visibility: LineVisibility::Filtered,
        ..LineAttrs::default()
    };
    workbook.replace_row_attrs(0, 6, 7, &attrs)?;
    Ok(workbook)
}

#[test]
fn filter_hides_subtotal_codes() -> Result<(), Box<dyn StdError>> {
    let workbook = filtered_workbook()?;
    numbers(
        &workbook,
        &[
            ("SUBTOTAL(2,A2:A11)", 8.0),
            ("SUBTOTAL(9,A2:A11)", 927.0),
            ("SUBTOTAL(9,A2:A5,A7:A11)", 911.0),
            ("SUBTOTAL(102,A2:A11)", 6.0),
            ("SUBTOTAL(109,A2:A11)", 915.0),
            ("SUBTOTAL(109,A7)", 0.0),
            ("SUBTOTAL(9,A7)", 0.0),
            ("SUBTOTAL(9,A4)", 4.0),
            ("SUBTOTAL(9,S2!A2:A11)", 1023.0),
        ],
    )
}

#[test]
fn filter_hides_aggregate_options() -> Result<(), Box<dyn StdError>> {
    let workbook = filtered_workbook()?;
    numbers(
        &workbook,
        &[
            ("_xlfn.AGGREGATE(9,0,A2:A11)", 1023.0),
            ("_xlfn.AGGREGATE(9,2,A2:A11)", 1023.0),
            ("_xlfn.AGGREGATE(9,4,A2:A11)", 1023.0),
            ("_xlfn.AGGREGATE(9,6,A2:A11)", 1023.0),
            ("_xlfn.AGGREGATE(9,1,A2:A11)", 915.0),
            ("_xlfn.AGGREGATE(9,3,A2:A11)", 915.0),
            ("_xlfn.AGGREGATE(9,5,A2:A11)", 915.0),
            ("_xlfn.AGGREGATE(9,7,A2:A11)", 915.0),
            ("_xlfn.AGGREGATE(15,4,A2:A11,3)", 4.0),
            ("_xlfn.AGGREGATE(15,5,A2:A11,3)", 16.0),
        ],
    )
}

#[test]
fn pieces_leave_out_hidden_rows_per_sheet() -> Result<(), Box<dyn StdError>> {
    let mut workbook = workbook()?;
    numbers(
        &workbook,
        &[
            // The rows between the pieces are not in the reference.
            ("SUBTOTAL(109,A2:A5,A7:A11)", 995.0),
            ("SUBTOTAL(9,A2:A5,A7:A11)", 1007.0),
            ("SUBTOTAL(109,S1:S2!A2:A11)", 2034.0),
            ("SUBTOTAL(109,S2!A2:A11)", 1023.0),
            ("SUBTOTAL(109,1000,A2:A11)", 2011.0),
            // A cell that is hidden, and one that is not.
            ("SUBTOTAL(109,A4)", 0.0),
            ("SUBTOTAL(109,A3)", 2.0),
            ("SUBTOTAL(109,A3:C3)", 2.0),
        ],
    )?;
    hide(&mut workbook, 1, 1, 2)?;
    numbers(
        &workbook,
        &[
            ("SUBTOTAL(109,S2!A2:A11)", 1020.0),
            ("SUBTOTAL(109,S1:S2!A2:A11)", 2031.0),
            ("_xlfn.AGGREGATE(9,5,S1:S2!A2:A11)", 2031.0),
        ],
    )
}

#[test]
fn aggregate_options_1_3_5_7_leave_out_hidden() -> Result<(), Box<dyn StdError>> {
    let workbook = workbook()?;
    for option in [1, 3, 5, 7] {
        numbers(
            &workbook,
            &[
                (&format!("_xlfn.AGGREGATE(9,{option},A2:A11)"), 1011.0),
                (&format!("_xlfn.AGGREGATE(12,{option},A2:A11)"), 48.0),
                (&format!("_xlfn.AGGREGATE(14,{option},A2:A11,8)"), 1.0),
                (&format!("_xlfn.AGGREGATE(15,{option},A2:A11,3)"), 16.0),
                (&format!("_xlfn.AGGREGATE(9,{option},A2:A5,A7:A11)"), 995.0),
            ],
        )?;
    }
    for option in [0, 2, 4, 6] {
        numbers(
            &workbook,
            &[
                (&format!("_xlfn.AGGREGATE(9,{option},A2:A11)"), 1023.0),
                (&format!("_xlfn.AGGREGATE(12,{option},A2:A11)"), 24.0),
                (&format!("_xlfn.AGGREGATE(14,{option},A2:A11,8)"), 4.0),
                (&format!("_xlfn.AGGREGATE(15,{option},A2:A11,3)"), 4.0),
            ],
        )?;
    }
    Ok(())
}

#[test]
fn hidden_rows_that_hold_errors_and_texts_are_left_out_without_reading_them()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(CellPos { row: 0, col: 0 }, &number(1.0))?;
    sheet.set(
        CellPos { row: 1, col: 0 },
        &Cell {
            value: Value::Error(ErrorKind::DivZero),
            formula: Some(Formula::Text("1/0".to_owned())),
            stale: false,
        },
    )?;
    sheet.set(CellPos { row: 2, col: 0 }, &number(4.0))?;
    sheet.set(CellPos { row: 3, col: 0 }, &number(8.0))?;
    sheet.set(
        CellPos { row: 4, col: 0 },
        &Cell {
            value: Value::Text("t".into()),
            formula: None,
            stale: false,
        },
    )?;
    sheet.finish();
    numbers(
        &workbook,
        &[("SUBTOTAL(103,A1:A5)", 5.0), ("SUBTOTAL(102,A1:A5)", 3.0)],
    )?;
    hide(&mut workbook, 0, 1, 1)?;
    numbers(
        &workbook,
        &[
            ("SUBTOTAL(109,A1:A5)", 13.0),
            ("_xlfn.AGGREGATE(9,5,A1:A5)", 13.0),
            ("_xlfn.AGGREGATE(9,6,A1:A5)", 13.0),
            ("_xlfn.AGGREGATE(9,7,A1:A5)", 13.0),
            ("_xlfn.AGGREGATE(14,5,A1:A5,1)", 8.0),
            ("SUBTOTAL(103,A1:A5)", 4.0),
        ],
    )?;
    // The error of a row that is shown, or of an option that keeps the hidden rows, stays.
    for text in ["SUBTOTAL(9,A1:A5)", "_xlfn.AGGREGATE(9,4,A1:A5)"] {
        assert_eq!(
            value(&workbook, text)?,
            Value::Error(ErrorKind::DivZero),
            "{text}"
        );
    }
    Ok(())
}

#[test]
fn nested_subtotals_left_out() -> Result<(), Box<dyn StdError>> {
    let mut workbook = workbook()?;
    let mut sheet = workbook.sheet_builder("S3");
    sheet.set(CellPos { row: 1, col: 0 }, &number(1000.0))?;
    for (row, text, value) in [
        (2, "SUBTOTAL(9,S1!A2:A3)", 3.0),
        (3, "_xlfn.AGGREGATE(9,4,S1!A2:A3)", 3.0),
        (4, "SUM(S1!A2:A3)", 3.0),
        (5, "S1!A2+S1!A3", 3.0),
        // A call inside a larger formula counts; a formula that only reads one does not.
        (6, "1+SUBTOTAL(9,S1!A2:A3)", 4.0),
        (7, "A3+1", 4.0),
    ] {
        sheet.set(CellPos { row, col: 0 }, &formula(text, value))?;
    }
    sheet.finish();
    numbers(
        &workbook,
        &[
            ("SUBTOTAL(9,S3!A2:A8)", 1010.0),
            ("SUBTOTAL(2,S3!A2:A8)", 4.0),
            ("SUBTOTAL(3,S3!A2:A8)", 4.0),
            ("_xlfn.AGGREGATE(9,0,S3!A2:A8)", 1010.0),
            ("_xlfn.AGGREGATE(9,1,S3!A2:A8)", 1010.0),
            ("_xlfn.AGGREGATE(9,2,S3!A2:A8)", 1010.0),
            ("_xlfn.AGGREGATE(9,3,S3!A2:A8)", 1010.0),
            ("_xlfn.AGGREGATE(9,4,S3!A2:A8)", 1020.0),
            ("_xlfn.AGGREGATE(9,5,S3!A2:A8)", 1020.0),
            ("_xlfn.AGGREGATE(9,6,S3!A2:A8)", 1020.0),
            ("_xlfn.AGGREGATE(9,7,S3!A2:A8)", 1020.0),
            ("SUM(S3!A2:A8)", 1020.0),
        ],
    )?;
    // The two cells that are hidden are a `SUM` and a `SUBTOTAL`.
    hide(&mut workbook, 2, 3, 4)?;
    numbers(
        &workbook,
        &[
            ("SUBTOTAL(109,S3!A2:A8)", 1007.0),
            ("_xlfn.AGGREGATE(9,1,S3!A2:A8)", 1007.0),
            ("_xlfn.AGGREGATE(9,5,S3!A2:A8)", 1014.0),
        ],
    )
}

#[test]
fn unrelated_runs_change_nothing() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..60 {
        sheet.set(CellPos { row, col: 0 }, &number(f64::from(row + 1)))?;
    }
    sheet.finish();
    let sized = LineAttrs {
        size: Some(sheetrs_core::Size::Points(20.0)),
        custom: true,
        ..LineAttrs::default()
    };
    for row in (0..60).step_by(2) {
        workbook.replace_row_attrs(0, row, row, &sized)?;
    }
    // Rows 10 to 19 and 40 are hidden: one run that areas can start or end inside, and a single
    // row.
    hide(&mut workbook, 0, 9, 18)?;
    hide(&mut workbook, 0, 39, 39)?;
    let hidden = |row: u32| (9..=18).contains(&row) || row == 39;
    for (first, last) in [
        (1_u32, 5_u32),
        (1, 12),
        (12, 14),
        (14, 25),
        (19, 30),
        (30, 50),
        (40, 40),
        (1, 60),
    ] {
        let kept: f64 = (first..=last)
            .filter(|row| !hidden(row - 1))
            .map(f64::from)
            .sum();
        numbers(
            &workbook,
            &[(&format!("SUBTOTAL(109,A{first}:A{last})"), kept)],
        )?;
    }
    Ok(())
}
