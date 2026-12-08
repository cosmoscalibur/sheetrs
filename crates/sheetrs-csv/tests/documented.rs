//! The behaviors of `docs/specs/io/csv` that the office measured, as functional checks that run
//! without it: the live comparison is in `tests/oracle.rs`.

use std::error::Error as StdError;

use sheetrs_core::{Cell, CellPos, ErrorKind, Value, Workbook};
use sheetrs_csv::{
    Charset, Options, QuotedFields, SpecialNumbers, TextQuotes, WriteOptions, read, write,
};

type TestResult = Result<(), Box<dyn StdError>>;

fn value(bytes: &[u8], options: &Options) -> Result<Option<Value>, Box<dyn StdError>> {
    let workbook = read(bytes, "data", options)?;
    Ok(workbook
        .sheet("data")
        .and_then(|sheet| sheet.get(CellPos { row: 0, col: 0 }))
        .map(|view| view.to_cell().value))
}

fn field(text: &str, options: &Options) -> Result<Option<Value>, Box<dyn StdError>> {
    value(format!("{text}\n").as_bytes(), options)
}

/// The value of a text cell, as a cell that holds it.
macro_rules! text {
    ($text:expr) => {
        Some(Value::Text($text.into()))
    };
}

/// The value of a number cell, as a cell that holds it.
macro_rules! number {
    ($number:expr) => {
        Some(Value::Number($number))
    };
}

fn detected() -> Options {
    Options {
        special_numbers: SpecialNumbers::Detected,
        ..Options::comma_separated()
    }
}

fn serial(text: &str) -> Result<f64, Box<dyn StdError>> {
    match field(text, &Options::comma_separated())? {
        Some(Value::Number(number)) => Ok(number),
        other => Err(format!("{text}: {other:?}").into()),
    }
}

#[test]
fn plain_number_forms() -> TestResult {
    let options = Options::comma_separated();
    for (input, expected) in [
        ("+1", number!(1.0)),
        ("1.", number!(1.0)),
        (".5", number!(0.5)),
        ("-.5", number!(-0.5)),
        ("1E3", number!(1000.0)),
        ("1e+3", number!(1000.0)),
        ("007", number!(7.0)),
        (" 1 ", number!(1.0)),
        ("1,000", number!(1000.0)),
        ("1,00", text!("1,00")),
        ("1e", text!("1e")),
        ("1e999", text!("1e999")),
        ("NaN", text!("NaN")),
        ("inf", text!("inf")),
        ("TRUE", text!("TRUE")),
        ("#N/A", text!("#N/A")),
        ("0x10", text!("0x10")),
        ("1.5.5", text!("1.5.5")),
        ("٣", text!("٣")),
    ] {
        // A comma that is not the separator of a field needs a quote around it.
        let quoted = format!("\"{input}\"");
        assert_eq!(field(&quoted, &options)?, expected, "{input}");
    }
    Ok(())
}

#[test]
fn quoted_fields_as_text_option() -> TestResult {
    let as_text = Options {
        quoted_fields: QuotedFields::Text,
        ..Options::comma_separated()
    };
    assert_eq!(field("\"1\"", &as_text)?, text!("1"));
    assert_eq!(field("\"1\"", &Options::comma_separated())?, number!(1.0));
    Ok(())
}

#[test]
fn quotes_close_at_a_quote_before_a_separator() -> TestResult {
    let options = Options::comma_separated();
    let workbook = read("\"a\"\"b\",\"c\"d\",e\n".as_bytes(), "data", &options)?;
    let sheet = workbook.sheet("data").ok_or("sheet")?;
    let at = |col| {
        sheet
            .get(CellPos { row: 0, col })
            .map(|v| v.to_cell().value)
    };
    assert_eq!(at(0), text!("a\"b"));
    // A quote that no separator follows is content.
    assert_eq!(at(1), text!("c\"d"));
    assert_eq!(at(2), text!("e"));
    Ok(())
}

#[test]
fn line_breaks_and_marks() -> TestResult {
    let options = Options::comma_separated();
    let rows = |bytes: &[u8]| -> Result<u32, Box<dyn StdError>> {
        let workbook = read(bytes, "data", &options)?;
        let sheet = workbook.sheet("data").ok_or("sheet")?;
        Ok((0..8)
            .filter(|row| sheet.get(CellPos { row: *row, col: 0 }).is_some())
            .count()
            .try_into()?)
    };
    assert_eq!(rows(b"a\nb\nc")?, 3);
    assert_eq!(rows(b"a\rb\rc")?, 3);
    assert_eq!(rows(b"a\r\nb\r\nc")?, 3);
    assert_eq!(rows(b"a\n\rb\n\rc")?, 3);
    // A line break inside a quoted field is a line feed of its text.
    assert_eq!(value(b"\"a\r\nb\"\n", &options)?, text!("a\nb"));
    // The byte order mark and the null characters are dropped.
    assert_eq!(value(b"\xef\xbb\xbfa\0b\n", &options)?, text!("ab"));
    // A byte that is not UTF-8 is the replacement character.
    assert_eq!(value(b"a\xffb\n", &options)?, text!("a\u{fffd}b"));
    Ok(())
}

#[test]
fn character_sets_read() -> TestResult {
    let with = |charset| Options {
        charset,
        ..Options::comma_separated()
    };
    assert_eq!(value(b"\xe9\n", &with(Charset::Latin1))?, text!("\u{e9}"));
    assert_eq!(value(b"\x80\n", &with(Charset::Latin1))?, text!("\u{80}"));
    assert_eq!(
        value(b"\x80\n", &with(Charset::Windows1252))?,
        text!("\u{20ac}")
    );
    assert_eq!(
        value(b"\x81\n", &with(Charset::Windows1252))?,
        text!("\u{f181}")
    );
    assert_eq!(
        value(b"\x9d\n", &with(Charset::Windows1252))?,
        text!("\u{f19d}")
    );
    // ASCII is read as Windows 1252.
    assert_eq!(value(b"\x80\n", &with(Charset::Ascii))?, text!("\u{20ac}"));
    let utf16 = with(Charset::Utf16);
    assert_eq!(value(b"\xff\xfea\0\n\0", &utf16)?, text!("a"));
    assert_eq!(value(b"\xfe\xff\0a\0\n", &utf16)?, text!("a"));
    // Without a byte order mark the order is little endian.
    assert_eq!(value(b"a\0\n\0", &utf16)?, text!("a"));
    // The byte order mark of UTF-8 makes the file UTF-8 whatever the set.
    assert_eq!(value(b"\xef\xbb\xbf\xc3\xa9\n", &utf16)?, text!("\u{e9}"));
    assert_eq!(value(b"\xc3\xa9\n", &with(Charset::Utf8))?, text!("\u{e9}"));
    // A file of UTF-16 read as UTF-8 is not detected.
    assert_eq!(
        value(b"\xff\xfea\0\n", &Options::comma_separated())?,
        text!("\u{fffd}\u{fffd}a")
    );
    Ok(())
}

#[test]
fn iso_dates_are_numbers_without_the_detection() -> TestResult {
    assert_eq!(serial("2020-01-02")?, 43_832.0);
    assert_eq!(serial("1900-03-01")?, 61.0);
    assert_eq!(serial(" 2020-01-02 ")?, 43_832.0);
    assert_eq!(serial("2020-01-02T12:00:00")?, 43_832.5);
    assert_eq!(serial("2020-01-02t12:00:00")?, 43_832.5);
    assert_eq!(serial("2020-01-02T24:00:00")?, 43_833.0);
    assert!((serial("\"2020-01-02T00:00:00,5\"")? - 43_832.0 - 0.5 / 86_400.0).abs() < 1e-9);
    // The year has four or five digits, and 0 is none.
    assert!(serial("32767-12-31")? > serial("10000-01-01")?);
    let options = Options::comma_separated();
    for input in [
        "999-01-01",
        "0000-01-01",
        "32768-01-01",
        "2020-1-02",
        "2020-02-30",
        "2020-01-02T24:00:01",
        "2020-01-02T25:00:00",
        "2020-01-02T12:60:00",
        "2020-01-02T12:00:00Z",
        "2020-01-02 12:00:00",
        "2020-01-02T12:00",
        "-0001-02-30",
        "-0002-02-29",
        "1900-02-29",
    ] {
        assert_eq!(field(input, &options)?, text!(input), "{input}");
    }
    Ok(())
}

#[test]
fn dates_run_on_across_the_gregorian_switch() -> TestResult {
    assert_eq!(serial("1582-10-15")? - serial("1582-10-04")?, 1.0);
    let options = Options::comma_separated();
    for input in ["1582-10-05", "1582-10-14"] {
        assert_eq!(field(input, &options)?, text!(input), "{input}");
    }
    Ok(())
}

#[test]
fn dates_before_year_one_have_no_year_zero() -> TestResult {
    assert_eq!(serial("0001-01-01")? - serial("-0001-12-31")?, 1.0);
    // The Gregorian rule on the astronomical year: the year before year 1 is a leap year.
    assert_eq!(serial("-0001-03-01")? - serial("-0001-02-29")?, 1.0);
    assert_eq!(serial("-0001-02-29")? - serial("-0001-02-28")?, 1.0);
    // The Julian calendar counts 29 February of the years that the Gregorian one does not.
    assert_eq!(serial("1500-03-01")? - serial("1500-02-28")?, 2.0);
    Ok(())
}

#[test]
fn special_numbers_are_text_until_detected() -> TestResult {
    let plain = Options {
        separator: ';',
        ..Options::comma_separated()
    };
    let on = Options {
        separator: ';',
        ..detected()
    };
    for (input, expected) in [
        ("TRUE", 1.0),
        ("false", 0.0),
        ("1,000", 1000.0),
        ("12,345,678", 12_345_678.0),
        ("$1,000", 1000.0),
        ("1,000 $", 1000.0),
        ("(1,000)", -1000.0),
        ("12%", 0.12),
        ("-12.5%", -0.125),
        ("1:30", 1.5 / 24.0),
        ("12:00 PM", 0.5),
        ("12:00 AM", 0.0),
        ("25:00", 25.0 / 24.0),
        ("1/2/2020", 43_832.0),
        ("2020-1-2", 43_832.0),
        ("Jan 2 2020", 43_832.0),
        ("Jan.2.2020", 43_832.0),
        ("1-Jan-20", 43_831.0),
        ("2020-Jan-1", 43_831.0),
        ("Mon Jan 2 2020", 43_832.0),
        ("1/2/20", 43_832.0),
        ("1/2/50", 18_265.0),
        ("1/2/49", 54_425.0),
        ("1/2/2020 12:00", 43_832.5),
    ] {
        match field(input, &on)? {
            Some(Value::Number(got)) => {
                assert!(
                    (got - expected).abs() < 1e-9,
                    "{input}: {got}, expected {expected}"
                );
            }
            other => panic!("{input}: {other:?}"),
        }
        if !matches!(input, "1,000" | "12,345,678") {
            assert_eq!(field(input, &plain)?, text!(input), "{input}");
        }
    }
    for input in [
        "1,5",
        "$1,00",
        "12:60",
        "13:00 PM",
        "1:60",
        "2020/01/02",
        "01.02.2020",
        "2 Jan 2020",
        "inf",
        "nan",
        "0x10",
        "#N/A",
        "1 000",
        "EUR 1",
    ] {
        assert_eq!(field(input, &on)?, text!(input), "{input}");
    }
    Ok(())
}

#[test]
fn a_date_without_a_year_takes_the_year_of_the_import() -> TestResult {
    let mut options = Options {
        separator: ';',
        ..detected()
    };
    assert_eq!(field("1/2", &options)?, text!("1/2"));
    options.current_year = Some(2020);
    assert_eq!(field("1/2", &options)?, number!(43_832.0));
    assert_eq!(field("Jan 5", &options)?, number!(43_835.0));
    Ok(())
}

fn sheet_of(cells: &[((u32, u32), Value)]) -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    for ((row, col), value) in cells {
        sheet.set(
            CellPos {
                row: *row,
                col: *col,
            },
            &Cell {
                value: value.clone(),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    Ok(book)
}

fn exported(
    cells: &[((u32, u32), Value)],
    options: &WriteOptions,
) -> Result<Vec<u8>, Box<dyn StdError>> {
    let book = sheet_of(cells)?;
    let mut out = Vec::new();
    write(&book, 0, options, &mut out)?;
    Ok(out)
}

fn number_cell(number: f64) -> Value {
    Value::Number(number)
}

#[test]
fn rows_run_to_the_last_cell_of_the_sheet() -> TestResult {
    let out = exported(
        &[
            ((0, 0), Value::Text("a".into())),
            ((2, 2), Value::Text("b".into())),
        ],
        &WriteOptions::default(),
    )?;
    assert_eq!(String::from_utf8(out)?, "a,,\n,,\n,,b\n");
    Ok(())
}

#[test]
fn text_is_quoted_when_it_needs() -> TestResult {
    let cells = [
        ((0, 0), Value::Text("a,b".into())),
        ((0, 1), Value::Text("say \"x\"".into())),
        ((0, 2), Value::Text("l1\nl2".into())),
        ((0, 3), Value::Text("plain".into())),
        ((0, 4), Value::Bool(true)),
        ((0, 5), Value::Error(ErrorKind::Other("Err:502".into()))),
    ];
    let out = exported(&cells, &WriteOptions::default())?;
    assert_eq!(
        String::from_utf8(out)?,
        "\"a,b\",\"say \"\"x\"\"\",\"l1\nl2\",plain,TRUE,Err:502\n"
    );
    let always = WriteOptions {
        text_quotes: TextQuotes::Always,
        ..WriteOptions::default()
    };
    let out = String::from_utf8(exported(&cells, &always)?)?;
    assert!(out.ends_with(",\"plain\",TRUE,\"Err:502\"\n"), "{out}");
    let none = WriteOptions {
        delimiter: None,
        ..WriteOptions::default()
    };
    let out = exported(&[((0, 0), Value::Text("a,b".into()))], &none)?;
    assert_eq!(String::from_utf8(out)?, "a,b\n");
    Ok(())
}

#[test]
fn general_numbers_show_fifteen_digits() -> TestResult {
    let general = |number: f64| -> Result<String, Box<dyn StdError>> {
        let out = exported(&[((0, 0), number_cell(number))], &WriteOptions::default())?;
        Ok(String::from_utf8(out)?.trim_end().to_owned())
    };
    assert_eq!(general(1234.5)?, "1234.5");
    assert_eq!(general(-3.0)?, "-3");
    assert_eq!(general(3_395.843_825_702_095)?, "3395.8438257021");
    assert_eq!(general(0.0001)?, "0.0001");
    assert_eq!(general(1e15)?, "1000000000000000");
    assert_eq!(general(1e-10)?, "1E-10");
    assert_eq!(general(0.1 + 0.2)?, "0.3");
    Ok(())
}

#[test]
fn characters_without_a_byte_are_question_marks() -> TestResult {
    let cell = [((0, 0), Value::Text("a\u{20ac}\u{1f600}\u{f181}".into()))];
    let latin = WriteOptions {
        charset: Charset::Latin1,
        ..WriteOptions::default()
    };
    // U+20AC has no byte in ISO 8859-1, a character outside the plane of 16 bits is one `?`,
    // and U+F181 is the byte 0x81.
    assert_eq!(exported(&cell, &latin)?, b"a??\x81\n");
    let windows = WriteOptions {
        charset: Charset::Windows1252,
        ..WriteOptions::default()
    };
    assert_eq!(exported(&cell, &windows)?, b"a\x80?\x81\n");
    let ascii = WriteOptions {
        charset: Charset::Ascii,
        ..WriteOptions::default()
    };
    assert_eq!(
        exported(&[((0, 0), Value::Text("\u{e9}".into()))], &ascii)?,
        b"?\n"
    );
    Ok(())
}

#[test]
fn utf16_starts_with_its_byte_order_mark_and_utf8_only_when_asked() -> TestResult {
    let cell = [((0, 0), Value::Text("a".into()))];
    let utf16 = WriteOptions {
        charset: Charset::Utf16,
        ..WriteOptions::default()
    };
    assert_eq!(exported(&cell, &utf16)?, b"\xff\xfea\0\n\0");
    let marked = WriteOptions {
        byte_order_mark: true,
        ..WriteOptions::default()
    };
    assert_eq!(exported(&cell, &marked)?, b"\xef\xbb\xbfa\n");
    assert_eq!(exported(&cell, &WriteOptions::default())?, b"a\n");
    Ok(())
}

#[test]
fn a_sheet_that_does_not_exist_is_refused() -> TestResult {
    let book = sheet_of(&[])?;
    assert!(matches!(
        write(&book, 3, &WriteOptions::default(), Vec::new()),
        Err(sheetrs_csv::Error::NoSheet(3))
    ));
    Ok(())
}
