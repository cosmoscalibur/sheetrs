//! The reader against what the office made of the same files with its import filter, which
//! `csv_read_observations.jsonl` holds (`observe_csv_read.py` makes it from `csv_read_inputs.json`).

use std::error::Error as StdError;

use serde_json::Value;
use sheetrs_core::{CellPos, Locale};
use sheetrs_csv::{Charset, FormulaFields, Options, QuotedFields, Spaces, SpecialNumbers, read};
use sheetrs_testkit::case::CellValue;
use sheetrs_testkit::compare::matches;

type TestResult = Result<(), Box<dyn StdError>>;

const DATA: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/csv_read_observations.jsonl"
);

/// The language of the filter of every observation: English (United States).
const ENGLISH_UNITED_STATES: u64 = 1033;

fn options_of(filter: &Value, year: Option<i64>) -> Result<Options, Box<dyn StdError>> {
    let character = |key: &str| {
        let code = filter[key].as_u64().ok_or(format!("{key} is not a code"))?;
        Ok::<_, Box<dyn StdError>>(char::from_u32(u32::try_from(code)?))
    };
    let word = |key: &str| filter[key].as_str().ok_or(format!("{key} is not a word"));
    assert_eq!(filter["language"].as_u64(), Some(ENGLISH_UNITED_STATES));
    Ok(Options {
        separator: character("separator")?.ok_or("a separator")?,
        // The code 0 is no delimiter.
        delimiter: character("delimiter")?.filter(|delimiter| *delimiter != '\0'),
        quoted_fields: match word("quoted_fields")? {
            "text" => QuotedFields::Text,
            _ => QuotedFields::Detected,
        },
        special_numbers: match word("special_numbers")? {
            "detected" => SpecialNumbers::Detected,
            _ => SpecialNumbers::Text,
        },
        formula_fields: match word("formula_fields")? {
            "evaluated" => FormulaFields::Evaluated,
            _ => FormulaFields::Text,
        },
        spaces: match word("spaces")? {
            "trimmed" => Spaces::Trimmed,
            _ => Spaces::Kept,
        },
        current_year: year,
        charset: match filter["charset"].as_u64() {
            Some(12) => Charset::Latin1,
            Some(1) => Charset::Windows1252,
            Some(11) => Charset::Ascii,
            Some(65_535) => Charset::Utf16,
            _ => Charset::Utf8,
        },
        locale: Locale::en_us(),
    })
}

fn bytes_of(hex: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    (0..hex.len())
        .step_by(2)
        .map(|at| Ok(u8::from_str_radix(&hex[at..at + 2], 16)?))
        .collect()
}

/// Reads the files of the groups that `wanted` accepts and returns what differs from the office,
/// with the number of files that were compared.
fn differences(wanted: impl Fn(&str) -> bool) -> Result<(Vec<String>, usize), Box<dyn StdError>> {
    let mut found = Vec::new();
    let mut checked = 0;
    for line in std::fs::read_to_string(DATA)?.lines() {
        let line: Value = serde_json::from_str(line)?;
        let group = line["group"].as_str().ok_or("a group")?;
        if !wanted(group) {
            continue;
        }
        let name = format!("{group} {}", line["name"].as_str().ok_or("a name")?);
        let options = options_of(&line["filter"], line["year"].as_i64())?;
        let bytes = bytes_of(line["bytes"].as_str().ok_or("bytes")?)?;
        let expected: Vec<Vec<CellValue>> = serde_json::from_value(line["cells"].clone())?;
        let workbook = read(bytes.as_slice(), "data", &options)?;
        let sheet = workbook.sheet("data").ok_or("the sheet")?;
        // Every range starts at A1.
        for (row, cells) in (0..).zip(&expected) {
            for (col, cell) in (0..).zip(cells) {
                let ours = sheet.get(CellPos { row, col }).map(|view| view.to_cell());
                if !matches(cell, ours.as_ref(), true, false) {
                    found.push(format!(
                        "{name} at {row},{col}: office {cell:?}, read {ours:?}"
                    ));
                }
            }
        }
        checked += 1;
    }
    Ok((found, checked))
}

fn assert_all_as_the_office(wanted: impl Fn(&str) -> bool, at_least: usize) -> TestResult {
    let (found, checked) = differences(wanted)?;
    assert!(checked >= at_least, "{checked} files");
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn plain_numbers_and_texts_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(|group| group == "fields", 100)
}

#[test]
fn iso_dates_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(|group| group == "dates", 90)
}

#[test]
fn quotes_and_line_breaks_in_texts_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(|group| group == "texts", 60)
}

#[test]
fn quoted_fields_read_as_texts_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(|group| group == "quoted_text", 60)
}

#[test]
fn spaces_around_fields_are_trimmed_as_the_office_trims_them() -> TestResult {
    assert_all_as_the_office(|group| group == "trimmed", 160)
}

#[test]
fn formula_fields_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(|group| group == "formulas", 70)
}

#[test]
fn separators_and_delimiters_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(
        |group| {
            [
                "semicolon",
                "tab",
                "pipe_and_apostrophe",
                "no_delimiter",
                "space",
            ]
            .contains(&group)
        },
        300,
    )
}

/// Separators and delimiters that the text of the files itself uses: the same character for both,
/// a letter and a space.
#[test]
fn separators_and_delimiters_that_the_text_uses_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(
        |group| {
            [
                "same_quote",
                "same_comma",
                "letter_separator",
                "letter_delimiter",
                "space_delimiter",
                "space_both",
            ]
            .contains(&group)
        },
        6,
    )
}

#[test]
fn special_numbers_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(|group| group == "special", 360)
}

#[test]
fn special_numbers_with_the_detection_off_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(|group| group == "special_off", 360)
}

/// The same text in each character set that the filter reads, as the bytes of the set, and bytes
/// that are not valid UTF-8.
#[test]
fn character_sets_read_as_the_office_reads_them() -> TestResult {
    assert_all_as_the_office(
        |group| group.starts_with("charset_") || group == "bytes",
        15,
    )
}
