//! Rules read in `LibreOffice` 26.8 (`en_US`) that the tables of observations do not reach.

use sheetrs_core::{CellPos, DateSystem, ErrorKind, Value};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

/// The value of `formula` over the cells of the formula fixture, where `F3` is `TRUE`.
fn value(formula: &str) -> Value {
    let workbook =
        sheetrs_testkit::formulas::fixture(&[], DateSystem::Date1900, false).expect("fixture");
    let context = Context {
        names: &[],
        sheets: Some(&["S1"]),
    };
    let loaded = sheetrs_formula::loaded_ooxml(formula);
    let expression = parse(&loaded, Dialect::Ooxml, context).expect("parses");
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 40 },
        now: 46378.0,
        resolver: None,
    };
    evaluate(&expression, &site)
}

#[test]
fn an_amount_takes_one_sign_and_one_currency_symbol() {
    for text in ["$-1", "-$1", "1$-", "- $ 1", "(1$)"] {
        let formula = format!("\"{text}\"+1");
        assert_eq!(value(&formula), Value::Number(0.0), "{text}");
    }
    for text in ["-$1-", "$$1", "1$$", "-$-1", "-(1$)"] {
        let formula = format!("\"{text}\"+1");
        assert_eq!(value(&formula), Value::Error(ErrorKind::Value), "{text}");
    }
}

#[test]
fn an_amount_with_a_currency_symbol_has_no_percent_exponent_date_or_time() {
    for text in ["$1%", "$1e2", "$1:00", "$1/2/2020"] {
        let formula = format!("\"{text}\"+1");
        assert_eq!(value(&formula), Value::Error(ErrorKind::Value), "{text}");
    }
}

#[test]
fn a_date_of_a_negative_year_counts_back_from_the_year_1() {
    assert_eq!(value("\"-0001-01-01\"+0"), Value::Number(-693_961.0));
    assert_eq!(
        value("\"-2023-01-15 12:00\"+0"),
        Value::Number(-1_432_481.5)
    );
    assert_eq!(value("\"+2023-01-15\"+0"), Value::Number(44_941.0));
    for text in ["-0000-01-01", "+0000-01-01"] {
        let formula = format!("\"{text}\"+0");
        assert_eq!(value(&formula), Value::Error(ErrorKind::Value), "{text}");
    }
}

#[test]
fn a_switch_case_compared_as_it_should_forgets_a_text_that_is_not_a_number() {
    assert_eq!(
        value("_xlfn.SWITCH(1.5,\"a\",\"x\",1,\"one\")"),
        Value::Error(ErrorKind::Na)
    );
    assert_eq!(
        value("_xlfn.SWITCH(1.5,1,\"one\",\"a\",\"two\")"),
        Value::Error(ErrorKind::Value)
    );
}

#[test]
fn a_reference_error_written_in_xlookup_is_a_wrong_parameter() {
    assert_eq!(
        value("_xlfn.XLOOKUP(#REF!,A1:A3,A1:A3)"),
        Value::Error(ErrorKind::Other("Err:504".into()))
    );
}

#[test]
fn a_value_is_no_range_to_add_for_sumif() {
    assert_eq!(
        value("SUMIF(A1:A3,\">1\",5)"),
        Value::Error(ErrorKind::Other("Err:504".into()))
    );
}

#[test]
fn a_pattern_reads_a_boolean_as_the_word_it_shows() {
    assert_eq!(value("COUNTIF(F3,\"TR*\")"), Value::Number(1.0));
    assert_eq!(value("COUNTIF(F3,\"?\")"), Value::Number(0.0));
}
