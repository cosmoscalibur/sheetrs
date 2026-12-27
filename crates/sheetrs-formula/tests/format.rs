//! `TEXT` and `DOLLAR` write numbers as the oracle writes them.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/format_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/format_observations.tsv"
);

#[test]
fn text_and_dollar_write_numbers_as_the_oracle_writes_them() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "format")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The texts are those of the edit line of the oracle, in the English of the United States.
#[test]
fn the_edit_line_writes_times_and_serials_past_the_calendar_as_the_oracle_does() {
    let locale = sheetrs_core::Locale::default();
    let cases = [
        ("HH:MM:SS", -0.25, "-06:00:00"),
        ("HH:MM:SS", 1.5, "36:00:00"),
        ("HH:MM:SS", -61.0 / 86_400.0, "-00:01:01"),
        ("HH:MM:SS", 0.999_999_999_999, "11:59:59 PM"),
        ("[HH]:MM", 0.0, "12:00:00 AM"),
        ("[HH]:MM:SS", 0.3, "07:12:00"),
        ("[HH]:MM:SS.00", 0.25, "06:00:00.00"),
        ("[H]:MM:SS", 0.25, "06:00:00 AM"),
        ("[HH]:MM:SS;@", 0.25, "06:00:00 AM"),
        (
            "YYYY-MM-DD",
            45_000.0 + 1.999 / 86_400.0,
            "2023-03-15 00:00:01",
        ),
        ("YYYY-MM-DD", 5e-324, "1899-12-30 00:00:00"),
        ("YYYY-MM-DD", 12_000_000.0, "12000000"),
        ("0.00%", f64::MAX, "1.7976931348623157E+308"),
    ];
    for (format, number, expected) in cases {
        let value = sheetrs_core::ValueRef::Number(number);
        assert_eq!(
            sheetrs_formula::edit_text(format, &value, &locale).as_deref(),
            Some(expected),
            "{format} {number}"
        );
    }
}

/// The oracle writes one sign before the time of the size of a negative elapsed time.
#[test]
fn a_negative_elapsed_time_is_written_with_one_sign() {
    let locale = std::sync::Arc::new(sheetrs_core::Locale::default());
    let cases = [
        ("[HH]:MM:SS", -61.0, "-00:01:01"),
        ("[MM]:SS", -3661.0, "-61:01"),
        ("[HH]:MM", -0.5, "-00:00"),
        ("[HH]:MM:SS.00", -59.7, "-00:00:59.70"),
        ("[HH]:MM", -0.3, "00:00"),
        ("[HH]:MM", -59.4, "-00:00"),
        ("[HH]:MM", -59.5, "-00:01"),
        ("[HH]:MM", 59.7, "00:01"),
    ];
    for (format, seconds, expected) in cases {
        let value = sheetrs_core::ValueRef::Number(seconds / 86_400.0);
        assert_eq!(
            sheetrs_formula::shown_text(format, &value, &locale).as_deref(),
            Some(expected),
            "{format} {seconds}"
        );
    }
}
