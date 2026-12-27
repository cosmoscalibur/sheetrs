//! The expressions of defined names are written as the oracle saved them.

use std::error::Error as StdError;
use std::fs;

use sheetrs_formula::{Context, Dialect, translate_name};

const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/name_observations.tsv"
);

/// An expression, and the text the oracle saved it as in XLSX and in ODS.
type Row = (String, String, String);

/// The cell that XLSX writes the references of a name from.
const A1: sheetrs_core::CellPos = sheetrs_core::CellPos { row: 0, col: 0 };

fn rows() -> Result<Vec<Row>, Box<dyn StdError>> {
    let mut rows = Vec::new();
    for line in fs::read_to_string(TABLE)?.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, xlsx, ods] = fields.as_slice() else {
            return Err(format!("not a row: {line:?}").into());
        };
        rows.push(((*input).to_owned(), (*xlsx).to_owned(), (*ods).to_owned()));
    }
    Ok(rows)
}

/// The names the workbook of the observations defines.
fn defined(count: usize) -> Vec<String> {
    (0..count).map(|index| format!("Nm_{index}")).collect()
}

/// The differences between the rows of the table and what `written` gives for each input, the text that the oracle
/// saved in XLSX and the one it saved in ODS; `written` gives the text to compare and a label, or `None` when it is no
/// concern of the row.
fn differences_of(
    written: impl Fn(
        &str,
        &str,
        &str,
        Context<'_>,
    ) -> Result<Option<(String, String)>, Box<dyn StdError>>,
) -> Result<Vec<String>, Box<dyn StdError>> {
    let rows = rows()?;
    let names = defined(rows.len());
    let names: Vec<&str> = names.iter().map(String::as_str).collect();
    let context = Context {
        names: &names,
        sheets: None,
    };
    let mut differences = Vec::new();
    for (input, xlsx, ods) in &rows {
        let loaded = sheetrs_formula::loaded_ooxml(input);
        if let Some((found, expected)) = written(&loaded, xlsx, ods, context)?
            && found != expected
        {
            differences.push(format!("{input:?}: oracle {expected:?}, written {found:?}"));
        }
    }
    Ok(differences)
}

fn assert_no_differences(differences: &[String]) {
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
}

#[test]
fn defined_names_are_translated_to_xlsx_as_the_oracle_saved_them() -> Result<(), Box<dyn StdError>>
{
    assert_no_differences(&differences_of(|input, xlsx, _, context| {
        let to_xlsx = translate_name(input, Dialect::Ooxml, Dialect::Ooxml, context);
        Ok(Some((to_xlsx.text, xlsx.to_owned())))
    })?);
    Ok(())
}

#[test]
fn defined_names_are_saved_as_xlsx_as_the_oracle_saved_them() -> Result<(), Box<dyn StdError>> {
    assert_no_differences(&differences_of(|input, xlsx, _, context| {
        Ok(Some((
            sheetrs_formula::saved_ooxml_name(input, A1, None, context).into_owned(),
            xlsx.to_owned(),
        )))
    })?);
    Ok(())
}

#[test]
fn defined_names_are_translated_to_ods_as_the_oracle_saved_them() -> Result<(), Box<dyn StdError>> {
    assert_no_differences(&differences_of(|input, _, ods, context| {
        let to_ods = translate_name(input, Dialect::Ooxml, Dialect::OpenFormula, context);
        let written = format!(
            "{}:{}",
            if to_ods.is_range {
                "range"
            } else {
                "expression"
            },
            to_ods.text
        );
        Ok(Some((written, ods.to_owned())))
    })?);
    Ok(())
}

/// And back from what ODS saved.
#[test]
fn defined_names_saved_in_ods_are_translated_back_to_what_xlsx_saved()
-> Result<(), Box<dyn StdError>> {
    assert_no_differences(&differences_of(|_, xlsx, ods, context| {
        let (_, saved) = ods.split_once(':').ok_or("not a name of ODS")?;
        let back = translate_name(saved, Dialect::OpenFormula, Dialect::Ooxml, context);
        Ok(Some((back.text, xlsx.to_owned())))
    })?);
    Ok(())
}

#[test]
fn saved_names_quote_sheets_and_write_one_cell_ranges_as_cells() {
    for (text, saved) in [
        ("S1!$A$1:$A$1", "'S1'!$A$1"),
        ("SUM(S1!$A$1:$A$1)", "SUM('S1'!$A$1)"),
        ("S1!$A$1:A1", "'S1'!$A$1:A1"),
    ] {
        assert_eq!(
            sheetrs_formula::saved_ooxml_name(text, A1, None, Context::default()),
            saved,
            "{text}"
        );
    }
}

#[test]
fn a_saved_name_that_is_not_read_keeps_its_text_and_closes_it() {
    assert_eq!(
        sheetrs_formula::saved_ooxml_name("SUM(1+", A1, None, Context::default()),
        "SUM(1+)"
    );
}

#[test]
fn saved_formulas_write_one_cell_ranges_as_cells() {
    for (text, saved) in [
        ("SUM(A1:A1)", "SUM(A1)"),
        ("SUM(a1:A1)", "SUM(A1)"),
        ("SUM($A$1:$A$1,A2:A2)", "SUM($A$1,A2)"),
        ("SUM(S1!A1:A1)", "SUM('S1'!A1)"),
    ] {
        assert_eq!(
            sheetrs_formula::saved_ooxml(text, Context::default()),
            saved,
            "{text}"
        );
    }
}

#[test]
fn saved_formulas_leave_the_ranges_of_more_than_one_cell_as_they_are() {
    for text in [
        "SUM($A$1:A1)",
        "SUM(A:A)+SUM(1:1)",
        "\"A1:A1\"&'S1'!B2",
        "SUM(A1:A10)",
    ] {
        assert_eq!(
            sheetrs_formula::saved_ooxml(text, Context::default()),
            text,
            "{text}"
        );
    }
}
