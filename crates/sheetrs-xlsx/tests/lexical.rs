//! The text of the cells of a worksheet that the reader takes as a number, a boolean, a shared
//! string index or an error, the functions that the office calculates again, and the spellings of
//! the `ref` of a shared or array formula, against what the office made of the same text
//! (`xlsx_lexical_observations.jsonl`, made by `observe_xlsx_lexical.py`).

use std::error::Error as StdError;
use std::fmt::Write as _;

use serde_json::Value;
use sheetrs_core::{CellPos, Formula};
use sheetrs_testkit::case::CellValue;
use sheetrs_testkit::compare::{formula_of, matches};

mod common;
use common::single_sheet_package_with;

type TestResult = Result<(), Box<dyn StdError>>;

const DATA: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/xlsx_lexical_observations.jsonl"
);

/// The formulas that the office makes of the boolean and error cells, which the reader gives them
/// too.
const FORMULAS_THE_OFFICE_MAKES_OF_BOOLEAN_AND_ERROR_CELLS: [&str; 9] = [
    "=TRUE()", "=FALSE()", "=#N/A", "=#DIV/0!", "=#VALUE!", "=#NUM!", "=#NULL!", "=#NAME?",
    "=#SPILL!",
];

/// The rows of the worksheet that holds `xml` as a line of `kind` says.
fn rows_of(kind: &str, xml: &str) -> String {
    match kind {
        "function" => format!(r#"<row r="1"><c r="A1"><f>{xml}</f><v>999</v></c></row>"#),
        "shared_ref" => format!(
            r#"<row r="1"><c r="A1"><f t="shared" ref="{xml}" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>9</v></c></row>"#
        ),
        "array_ref" => {
            format!(r#"<row r="1"><c r="A1"><f t="array" ref="{xml}">1+1</f><v>2</v></c></row>"#)
        }
        _ => {
            let attributes = match kind {
                "boolean" | "boolean_more" => r#" t="b""#,
                "index" | "index_more" => r#" t="s""#,
                "error" => r#" t="e""#,
                _ => "",
            };
            format!(r#"<row r="1"><c r="A1"{attributes}><v>{xml}</v></c></row>"#)
        }
    }
}

/// What the reader differs in from the office, for the lines of the kinds that `wanted` accepts,
/// and the number of lines compared.
fn differences(wanted: impl Fn(&str) -> bool) -> Result<(Vec<String>, usize), Box<dyn StdError>> {
    let mut found = Vec::new();
    let mut checked = 0;
    for line in std::fs::read_to_string(DATA)?.lines() {
        let line: Value = serde_json::from_str(line)?;
        let kind = line["kind"].as_str().ok_or("a kind")?;
        if !wanted(kind) {
            continue;
        }
        let xml = line["xml"].as_str().ok_or("xml")?;
        let table: String = line["strings"]
            .as_array()
            .ok_or("strings")?
            .iter()
            .filter_map(Value::as_str)
            .fold(String::new(), |mut table, text| {
                let _ = write!(table, "<si><t>{text}</t></si>");
                table
            });
        let package = single_sheet_package_with(
            &rows_of(kind, xml),
            (!table.is_empty()).then_some(&table),
            "",
        )?;
        let workbook = sheetrs_xlsx::read(package)?;
        let sheet = workbook.sheet("S1").ok_or("the sheet")?;
        let expected: Vec<Vec<CellValue>> = serde_json::from_value(line["cells"].clone())?;
        // Every range starts at A1.
        for (row, cells) in (0..).zip(&expected) {
            for (col, cell) in (0..).zip(cells) {
                let ours = sheet.get(CellPos { row, col }).map(|view| view.to_cell());
                // The office compiles the text of an error cell as a formula and the reader gives
                // the cell that formula: the name for the names above, and the text for any other.
                let implied = formula_of(cell).is_some_and(|text| {
                    FORMULAS_THE_OFFICE_MAKES_OF_BOOLEAN_AND_ERROR_CELLS.contains(&text.as_str())
                });
                let agrees = if implied {
                    let text = ours.as_ref().and_then(|ours| match &ours.formula {
                        Some(Formula::Text(text)) => Some(format!("={text}")),
                        _ => None,
                    });
                    text.as_ref() == formula_of(cell) && matches(cell, ours.as_ref(), false, false)
                } else {
                    matches(cell, ours.as_ref(), true, false)
                };
                if !agrees {
                    found.push(format!(
                        "{kind}[{xml}] at {row},{col}: office {cell:?}, read {ours:?}"
                    ));
                }
            }
        }
        checked += 1;
    }
    Ok((found, checked))
}

fn assert_as_the_office(wanted: impl Fn(&str) -> bool, at_least: usize) -> TestResult {
    let (found, checked) = differences(wanted)?;
    assert!(checked >= at_least, "{checked} lines");
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn stored_numbers_are_their_longest_decimal_prefix() -> TestResult {
    assert_as_the_office(|kind| kind.starts_with("number"), 60)
}

#[test]
fn boolean_cells_are_the_word_true_or_a_number_other_than_zero() -> TestResult {
    assert_as_the_office(|kind| kind.starts_with("boolean"), 30)
}

#[test]
fn shared_string_references_are_an_integer_prefix() -> TestResult {
    assert_as_the_office(|kind| kind.starts_with("index"), 24)
}

#[test]
fn error_cells_are_formulas_whatever_their_text() -> TestResult {
    assert_as_the_office(|kind| kind == "error", 28)
}

#[test]
fn functions_that_the_office_calculates_again_are_stale() -> TestResult {
    assert_as_the_office(|kind| kind == "function", 50)
}

#[test]
fn the_ref_of_a_shared_formula_is_read_as_the_office_reads_it() -> TestResult {
    assert_as_the_office(|kind| kind == "shared_ref", 140)
}

#[test]
fn the_ref_of_an_array_formula_is_read_as_the_office_reads_it() -> TestResult {
    assert_as_the_office(|kind| kind == "array_ref", 140)
}
