//! The number formats that the writer puts in a package are the ones that the reader gets back.

use std::error::Error as StdError;
use std::io::Cursor;

use sheetrs_core::{Cell, CellPos, Value, ValueRef, Workbook};

type TestResult = Result<(), Box<dyn StdError>>;

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");

/// The format codes of `number_format_observations.jsonl` with the text that the office shows for the
/// number 1234.5 in each.
fn observed_formats() -> Result<Vec<(String, String)>, Box<dyn StdError>> {
    let mut found = Vec::new();
    for line in std::fs::read_to_string(format!("{DATA}/number_format_observations.jsonl"))?.lines()
    {
        let value: serde_json::Value = serde_json::from_str(line)?;
        found.push((
            value["fmt"].as_str().ok_or("fmt")?.to_owned(),
            value["shown"].as_str().ok_or("shown")?.to_owned(),
        ));
    }
    Ok(found)
}

/// A workbook with a cell for each code, with the number format of the code, in rows of one column.
fn workbook_of(codes: &[String]) -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let styles: Vec<u32> = codes
        .iter()
        .map(|code| workbook.style_for_format(code))
        .collect();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, style) in (0..).zip(styles) {
        let pos = CellPos { row, col: 0 };
        sheet.set(
            pos,
            &Cell {
                value: Value::Number(1234.5),
                formula: None,
                stale: false,
            },
        )?;
        sheet.set_cell_style(pos, style);
    }
    sheet.finish();
    Ok(workbook)
}

/// Formats that the engine shows as the office does but that do not show so after the package is
/// written and read: the deliberate differences of `docs/specs/io/ods/styles.md`. The test fails when one of them comes back right, so that the list
/// leaves only what still differs.
const LOST_IN_THE_PACKAGE: [&str; 2] = ["MMMMM", "A/P"];

/// The format that the reader gets from the package shows the number as the office shows it in the
/// format that was written; the code itself can come back spelled another way (a quoted text, a
/// condition that a section implies). A format that the engine shows differently from the office
/// without a package is not this test's.
#[test]
fn the_formats_of_the_office_show_the_same_after_writing() -> TestResult {
    let formats = observed_formats()?;
    let codes: Vec<String> = formats.iter().map(|(code, _)| code.clone()).collect();
    let workbook = workbook_of(&codes)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let again = sheetrs_ods::read(Cursor::new(bytes.into_inner()))?;
    let locale = std::sync::Arc::new(sheetrs_core::Locale::en_us());
    let shown = |code: &str| sheetrs_formula::shown_text(code, &ValueRef::Number(1234.5), &locale);
    let mut differences = Vec::new();
    let mut compared = 0;
    for (row, (code, observed)) in (0..).zip(&formats) {
        if shown(code).as_deref() != Some(observed.as_str()) {
            continue;
        }
        compared += 1;
        let back = again.number_format_of(0, CellPos { row, col: 0 });
        let same = shown(back).as_deref() == Some(observed.as_str());
        let lost = LOST_IN_THE_PACKAGE.contains(&code.as_str());
        if same == lost {
            differences.push(format!(
                "{code:?} comes back as {back:?}, which shows {:?}; the office {observed:?}",
                shown(back)
            ));
        }
    }
    assert!(compared >= 130, "{compared} formats");
    assert!(
        differences.is_empty(),
        "{} differences:\n{}",
        differences.len(),
        differences.join("\n")
    );
    Ok(())
}

/// The code that the reader of a package gets for `code` after `write` writes a workbook whose
/// document is in the locale `tag`.
fn code_after(
    code: &str,
    tag: &str,
    write: fn(&Workbook) -> Result<String, Box<dyn StdError>>,
) -> Result<String, Box<dyn StdError>> {
    let mut workbook = workbook_of(&[code.to_owned()])?;
    let mut settings = workbook.settings().clone();
    settings.locale = Some(sheetrs_core::Locale::from_tag(tag)?);
    workbook.set_settings(settings);
    write(&workbook)
}

fn through_ods(workbook: &Workbook) -> Result<String, Box<dyn StdError>> {
    let mut written = Cursor::new(Vec::new());
    sheetrs_ods::write(workbook, &mut written)?;
    let read = sheetrs_ods::read(Cursor::new(written.into_inner()))?;
    Ok(read
        .number_format_of(0, CellPos { row: 0, col: 0 })
        .to_owned())
}

#[test]
fn a_document_in_spanish_writes_the_year_of_an_era_as_a_plain_year() -> TestResult {
    assert_eq!(code_after("E", "es-ES", through_ods)?, "YY");
    assert_eq!(code_after("E", "en-US", through_ods)?, "[~jewish]YY");
    Ok(())
}
