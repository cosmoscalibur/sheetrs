//! A date written without a year is of the year of the moment of the calculation.

use sheetrs_core::{CellPos, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

fn value_of(text: &str, now: f64) -> Value {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    let expression = parse(text, Dialect::Ooxml, Context::default()).expect("a formula");
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 0 },
        now,
        resolver: None,
    };
    evaluate(&expression, &site)
}

/// 2025-01-01 is the serial 45658 and 2026-01-01 the 46023.
#[test]
fn short_date_takes_year_of_now() {
    assert_eq!(
        value_of("DATEVALUE(\"1/2\")", 46_000.5),
        Value::Number(45_659.0)
    );
    assert_eq!(
        value_of("DATEVALUE(\"1/2\")", 46_100.5),
        Value::Number(46_024.0)
    );
}

#[test]
fn short_date_of_the_last_day_of_the_year_takes_year_of_now() {
    assert_eq!(
        value_of("DATEVALUE(\"12/31\")", 46_100.5),
        Value::Number(46_387.0)
    );
}

/// 2026 is not a leap year.
#[test]
fn short_date_that_does_not_exist_in_the_year_of_now_is_an_error() {
    assert_eq!(
        value_of("VALUE(\"2/29\")", 46_100.5),
        Value::Error(sheetrs_core::ErrorKind::Other("Err:502".into()))
    );
}
