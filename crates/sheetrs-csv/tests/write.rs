//! The writer: what an export of a sheet writes, and the reader's options that no measured file of
//! `csv_read_observations.jsonl` states. The live comparison of the export is in `tests/oracle.rs`.

use std::error::Error as StdError;

use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, Locale, Overrides, Value, Workbook};
use sheetrs_csv::Charset;
use sheetrs_csv::{
    Contents, FormulaCells, Options, SpecialNumbers, TextQuotes, WriteOptions, read, write,
};

type TestResult = Result<(), Box<dyn StdError>>;

/// The value of the first cell of the sheet `data` that is read from `text`.
fn field(text: &str, options: &Options) -> Result<Option<Value>, Box<dyn StdError>> {
    let workbook = read(format!("{text}\n").as_bytes(), "data", options)?;
    Ok(workbook
        .sheet("data")
        .and_then(|sheet| sheet.get(CellPos { row: 0, col: 0 }))
        .map(|view| view.to_cell().value))
}

fn serial(text: &str) -> Result<f64, Box<dyn StdError>> {
    match field(text, &Options::comma_separated())? {
        Some(Value::Number(number)) => Ok(number),
        other => Err(format!("{text}: {other:?}").into()),
    }
}

/// The year of the dates without one is a choice of the caller: with none the date is text.
#[test]
fn a_date_without_a_year_is_text_until_the_import_has_a_year() -> TestResult {
    let options = Options {
        separator: ';',
        special_numbers: SpecialNumbers::Detected,
        ..Options::comma_separated()
    };
    assert_eq!(field("1/2", &options)?, Some(Value::Text("1/2".into())));
    assert_eq!(field("Jan 5", &options)?, Some(Value::Text("Jan 5".into())));
    Ok(())
}

#[test]
fn dates_before_year_one_have_no_year_zero() -> TestResult {
    assert_eq!(serial("0001-01-01")? - serial("-0001-12-31")?, 1.0);
    Ok(())
}

/// The Gregorian rule on the astronomical year: the year before year 1 is a leap year.
#[test]
fn the_year_before_year_one_is_a_leap_year() -> TestResult {
    assert_eq!(serial("-0001-03-01")? - serial("-0001-02-29")?, 1.0);
    assert_eq!(serial("-0001-02-29")? - serial("-0001-02-28")?, 1.0);
    Ok(())
}

/// The Julian calendar counts 29 February of the years that the Gregorian one does not.
#[test]
fn the_julian_calendar_counts_the_leap_day_of_a_century_year() -> TestResult {
    assert_eq!(serial("1500-03-01")? - serial("1500-02-28")?, 2.0);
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
    let out = exported(&quoting_cells(), &WriteOptions::default())?;
    assert_eq!(
        String::from_utf8(out)?,
        "\"a,b\",\"say \"\"x\"\"\",\"l1\nl2\",plain,TRUE,Err:502\n"
    );
    Ok(())
}

fn quoting_cells() -> [((u32, u32), Value); 6] {
    [
        ((0, 0), Value::Text("a,b".into())),
        ((0, 1), Value::Text("say \"x\"".into())),
        ((0, 2), Value::Text("l1\nl2".into())),
        ((0, 3), Value::Text("plain".into())),
        ((0, 4), Value::Bool(true)),
        ((0, 5), Value::Error(ErrorKind::Other("Err:502".into()))),
    ]
}

#[test]
fn text_is_quoted_always_when_asked() -> TestResult {
    let always = WriteOptions {
        text_quotes: TextQuotes::Always,
        ..WriteOptions::default()
    };
    let out = String::from_utf8(exported(&quoting_cells(), &always)?)?;
    assert!(out.ends_with(",\"plain\",TRUE,\"Err:502\"\n"), "{out}");
    Ok(())
}

#[test]
fn text_is_not_quoted_without_a_text_delimiter() -> TestResult {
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
fn latin1_writes_a_question_mark_for_a_character_without_a_byte() -> TestResult {
    let cell = [((0, 0), Value::Text("a\u{20ac}\u{1f600}\u{f181}".into()))];
    let latin = WriteOptions {
        charset: Charset::Latin1,
        ..WriteOptions::default()
    };
    // U+20AC has no byte in ISO 8859-1, a character outside the plane of 16 bits is one `?`,
    // and U+F181 is the byte 0x81.
    assert_eq!(exported(&cell, &latin)?, b"a??\x81\n");
    Ok(())
}

#[test]
fn windows1252_writes_a_question_mark_for_a_character_without_a_byte() -> TestResult {
    let cell = [((0, 0), Value::Text("a\u{20ac}\u{1f600}\u{f181}".into()))];
    let windows = WriteOptions {
        charset: Charset::Windows1252,
        ..WriteOptions::default()
    };
    assert_eq!(exported(&cell, &windows)?, b"a\x80?\x81\n");
    Ok(())
}

#[test]
fn ascii_writes_a_question_mark_for_a_character_without_a_byte() -> TestResult {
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
fn utf16_starts_with_its_byte_order_mark() -> TestResult {
    let cell = [((0, 0), Value::Text("a".into()))];
    let utf16 = WriteOptions {
        charset: Charset::Utf16,
        ..WriteOptions::default()
    };
    assert_eq!(exported(&cell, &utf16)?, b"\xff\xfea\0\n\0");
    Ok(())
}

#[test]
fn utf8_starts_with_a_byte_order_mark_when_asked() -> TestResult {
    let cell = [((0, 0), Value::Text("a".into()))];
    let marked = WriteOptions {
        byte_order_mark: true,
        ..WriteOptions::default()
    };
    assert_eq!(exported(&cell, &marked)?, b"\xef\xbb\xbfa\n");
    Ok(())
}

#[test]
fn utf8_starts_without_a_byte_order_mark_by_default() -> TestResult {
    let cell = [((0, 0), Value::Text("a".into()))];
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

/// A cell at `(row, column)` with the number format that it takes.
type Placed<'a> = ((u32, u32), Cell, Option<&'a str>);

/// A workbook with the sheets `sheets`, each a list of cells.
fn workbook_of(sheets: &[(&str, &[Placed<'_>])]) -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    for (name, cells) in sheets {
        let styles: Vec<Option<u32>> = cells
            .iter()
            .map(|(_, _, format)| format.map(|code| book.style_for_format(code)))
            .collect();
        let mut sheet = book.sheet_builder(*name);
        for (((row, col), cell, _), style) in cells.iter().zip(styles) {
            let pos = CellPos {
                row: *row,
                col: *col,
            };
            sheet.set(pos, cell)?;
            if let Some(style) = style {
                sheet.set_cell_style(pos, style);
            }
        }
        sheet.finish();
    }
    Ok(book)
}

fn constant(value: Value) -> Cell {
    Cell {
        value,
        formula: None,
        stale: false,
    }
}

fn formula(text: &str, value: Value) -> Cell {
    Cell {
        value,
        formula: Some(Formula::Text(text.to_owned())),
        stale: false,
    }
}

fn written(
    book: &Workbook,
    sheet: usize,
    options: &WriteOptions,
) -> Result<String, Box<dyn StdError>> {
    let mut out = Vec::new();
    write(book, sheet, options, &mut out)?;
    Ok(String::from_utf8(out)?)
}

fn formulas_book() -> Result<Workbook, Box<dyn StdError>> {
    workbook_of(&[(
        "S1",
        &[
            ((0, 0), constant(Value::Number(4.0)), None),
            ((1, 0), formula("A1*2", Value::Number(8.0)), None),
            ((2, 0), formula("A1&\"x\"", Value::Text("4x".into())), None),
        ],
    )])
}

#[test]
fn a_formula_is_written_as_its_result() -> TestResult {
    let book = formulas_book()?;
    assert_eq!(written(&book, 0, &WriteOptions::default())?, "4\n8\n4x\n");
    Ok(())
}

#[test]
fn a_formula_is_written_as_its_text_when_asked() -> TestResult {
    let book = formulas_book()?;
    let formulas = WriteOptions {
        formula_cells: FormulaCells::Formulas,
        ..WriteOptions::default()
    };
    // The text of a formula that holds the delimiter is quoted, the delimiter doubled.
    assert_eq!(
        written(&book, 0, &formulas)?,
        "4\n=A1*2\n\"=A1&\"\"x\"\"\"\n"
    );
    Ok(())
}

#[test]
fn each_sheet_is_written_on_its_own() -> TestResult {
    let book = workbook_of(&[
        (
            "First",
            &[((0, 0), constant(Value::Text("a".into())), None)],
        ),
        (
            "Second",
            &[
                ((0, 1), constant(Value::Number(2.0)), None),
                ((1, 0), constant(Value::Bool(true)), None),
            ],
        ),
    ])?;
    let options = WriteOptions::default();
    assert_eq!(written(&book, 0, &options)?, "a\n");
    assert_eq!(written(&book, 1, &options)?, ",2\nTRUE,\n");
    Ok(())
}

fn decimal_comma_book() -> Result<Workbook, Box<dyn StdError>> {
    let mut book = workbook_of(&[(
        "S1",
        &[
            ((0, 0), constant(Value::Number(1.5)), None),
            ((1, 0), constant(Value::Number(-2.25)), None),
            ((2, 0), constant(Value::Number(3.0)), None),
        ],
    )])?;
    book.set_overrides(Overrides {
        locale: Some(Locale::from_tag("es-CO")?),
        ..Overrides::default()
    });
    Ok(book)
}

#[test]
fn a_decimal_comma_of_the_locale_is_quoted_by_the_comma_separator() -> TestResult {
    let book = decimal_comma_book()?;
    assert_eq!(
        written(&book, 0, &WriteOptions::default())?,
        "\"1,5\"\n\"-2,25\"\n3\n"
    );
    Ok(())
}

#[test]
fn general_numbers_take_the_decimal_point_of_the_locale() -> TestResult {
    let book = decimal_comma_book()?;
    let semicolon = WriteOptions {
        separator: ';',
        ..WriteOptions::default()
    };
    assert_eq!(written(&book, 0, &semicolon)?, "1,5\n-2,25\n3\n");
    Ok(())
}

fn formatted_book() -> Result<Workbook, Box<dyn StdError>> {
    workbook_of(&[(
        "S1",
        &[
            ((0, 0), constant(Value::Number(1234.5)), Some("#,##0.00")),
            ((1, 0), constant(Value::Number(0.25)), Some("0%")),
        ],
    )])
}

#[test]
fn the_contents_are_the_text_shown_by_default() -> TestResult {
    let book = formatted_book()?;
    assert_eq!(
        written(&book, 0, &WriteOptions::default())?,
        "\"1,234.50\"\n25%\n"
    );
    Ok(())
}

#[test]
fn the_contents_are_the_text_of_the_edit_line_when_asked() -> TestResult {
    let book = formatted_book()?;
    let as_edited = WriteOptions {
        contents: Contents::AsEdited,
        ..WriteOptions::default()
    };
    assert_eq!(written(&book, 0, &as_edited)?, "1234.5\n25%\n");
    Ok(())
}
