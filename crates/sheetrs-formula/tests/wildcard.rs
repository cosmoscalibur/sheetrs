//! A wildcard pattern with many `*` is matched in time proportional to the lengths of the pattern
//! and of the text, whatever the function that reads it.

use std::error::Error as StdError;
use std::time::{Duration, Instant};

use sheetrs_core::{Cell, CellPos, ErrorKind, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

fn workbook(text: &str) -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    sheet.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Text(text.into()),
            formula: None,
            stale: false,
        },
    )?;
    sheet.finish();
    Ok(book)
}

fn calculate(book: &Workbook, input: &str) -> Result<Value, Box<dyn StdError>> {
    let expression = parse(
        input,
        Dialect::Ooxml,
        Context {
            names: &[],
            sheets: None,
        },
    )
    .map_err(|_| format!("not read: {input}"))?;
    let site = Site {
        workbook: book,
        sheet: 0,
        cell: CellPos { row: 5, col: 7 },
        now: 46_000.5,
        resolver: None,
    };
    Ok(evaluate(&expression, &site))
}

/// The calls over texts of `a` with no `b` that a pattern of `*a` repeated and then `b` cannot match: a count of 0, a
/// search that is not found, and a lookup that gives `#N/A`. `check` receives the call, what it gave and what it should
/// give.
fn over_long_texts(check: impl Fn(&str, &Value, &Value)) -> Result<(), Box<dyn StdError>> {
    let pattern = format!("{}b", "*a".repeat(40));
    for text in ["a".repeat(20_000), "aß".repeat(10_000)] {
        let book = workbook(&text)?;
        for (input, expected) in [
            (format!(r#"COUNTIF(A1,"{pattern}")"#), Value::Number(0.0)),
            (
                format!(r#"IFERROR(SEARCH("{pattern}",A1),0)"#),
                Value::Number(0.0),
            ),
            (
                format!(r#"IFERROR(SEARCHB("{pattern}",A1),0)"#),
                Value::Number(0.0),
            ),
            (
                format!(r#"_xlfn.XMATCH("{pattern}",A1,2)"#),
                Value::Error(ErrorKind::Na),
            ),
        ] {
            check(&input, &calculate(&book, &input)?, &expected);
        }
    }
    Ok(())
}

#[test]
fn a_pattern_with_many_stars_finds_no_match_in_a_long_text_without_one()
-> Result<(), Box<dyn StdError>> {
    over_long_texts(|input, got, expected| assert_eq!(got, expected, "{input}"))
}

#[test]
fn a_pattern_with_many_stars_over_a_long_text_is_matched_in_bounded_time()
-> Result<(), Box<dyn StdError>> {
    let started = Instant::now();
    over_long_texts(|_, _, _| {})?;
    // A matcher that backtracks over the stars takes longer than the age of the universe on this
    // text, so the bound only has to tell a linear run from that one.
    assert!(started.elapsed() < Duration::from_secs(60));
    Ok(())
}

#[test]
fn a_pattern_with_many_stars_finds_its_match() -> Result<(), Box<dyn StdError>> {
    let book = workbook(&format!("{}b", "a".repeat(5_000)))?;
    let pattern = format!("{}b", "*a".repeat(40));
    assert_eq!(
        calculate(&book, &format!(r#"COUNTIF(A1,"{pattern}")"#))?,
        Value::Number(1.0)
    );
    assert_eq!(
        calculate(&book, &format!(r#"SEARCH("{pattern}",A1)"#))?,
        Value::Number(1.0)
    );
    Ok(())
}
