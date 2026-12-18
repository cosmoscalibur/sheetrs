use std::error::Error as StdError;

use sheetrs_core::{CellPos, MAX_COLS, Value};
use sheetrs_csv::{FormulaFields, Options, read};

type TestResult = Result<(), Box<dyn StdError>>;

fn cell(
    text: &str,
    options: &Options,
    row: u32,
    col: u32,
) -> Result<Option<Value>, Box<dyn StdError>> {
    let workbook = read(text.as_bytes(), "data", options)?;
    Ok(workbook
        .sheet("data")
        .and_then(|sheet| sheet.get(CellPos { row, col }))
        .map(|view| view.to_cell().value))
}

#[test]
fn the_sheet_takes_the_name_the_caller_gives() -> TestResult {
    let workbook = read("a\n".as_bytes(), "Prices", &Options::comma_separated())?;
    assert_eq!(
        workbook
            .sheets()
            .map(|sheet| sheet.name().to_owned())
            .collect::<Vec<_>>(),
        ["Prices"]
    );
    Ok(())
}

fn evaluated_formula_cell() -> Result<sheetrs_core::Cell, Box<dyn std::error::Error>> {
    let options = Options {
        formula_fields: FormulaFields::Evaluated,
        ..Options::comma_separated()
    };
    let workbook = read("=1+1\n".as_bytes(), "data", &options)?;
    Ok(workbook
        .sheet("data")
        .and_then(|sheet| sheet.get(CellPos { row: 0, col: 0 }))
        .map(|view| view.to_cell())
        .ok_or("cell")?)
}

#[test]
fn a_formula_field_is_a_text_by_default() -> TestResult {
    assert_eq!(
        cell("=1+1\n", &Options::comma_separated(), 0, 0)?,
        Some(Value::Text("=1+1".into()))
    );
    Ok(())
}

#[test]
fn a_formula_field_is_a_formula_when_the_option_asks() -> TestResult {
    let cell = evaluated_formula_cell()?;
    assert_eq!(
        cell.formula,
        Some(sheetrs_core::Formula::Text("=1+1".to_owned()))
    );
    Ok(())
}

#[test]
fn a_formula_field_that_the_option_asks_for_is_calculated_again() -> TestResult {
    assert!(evaluated_formula_cell()?.stale);
    Ok(())
}

#[test]
fn fields_past_the_last_column_are_dropped() -> TestResult {
    let row = (0..=MAX_COLS)
        .map(|number| number.to_string())
        .collect::<Vec<_>>()
        .join(",");
    let workbook = read(row.as_bytes(), "data", &Options::comma_separated())?;
    assert_eq!(
        workbook.sheet("data").map(|sheet| sheet.len()),
        Some(usize::try_from(MAX_COLS)?)
    );
    Ok(())
}

#[test]
fn an_input_that_cannot_be_read_is_reported() {
    struct Broken;
    impl std::io::Read for Broken {
        fn read(&mut self, _: &mut [u8]) -> std::io::Result<usize> {
            Err(std::io::Error::other("broken"))
        }
    }
    assert!(matches!(
        read(Broken, "data", &Options::comma_separated()),
        Err(sheetrs_csv::Error::Io(_))
    ));
}

#[test]
fn unclosed_quotes_are_read_in_linear_time() -> TestResult {
    // Each line opens a quote that no later quote closes; re-reading the rest of the text for
    // each of them would take minutes, where the linear reading takes a fraction of a second.
    let text = "\"x\n".repeat(300_000);
    let start = std::time::Instant::now();
    let workbook = read(text.as_bytes(), "data", &Options::comma_separated())?;
    assert!(start.elapsed() < std::time::Duration::from_secs(20));
    assert_eq!(
        workbook.sheet("data").map(|sheet| sheet.len()),
        Some(300_000)
    );
    Ok(())
}
