//! The table of observations of formulas is what the oracle observes now.

use std::error::Error as StdError;
use std::fs;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");
const INPUTS: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data/formula_inputs.txt");
const TABLE: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data/formula_observations.tsv");

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_table_of_formula_observations_is_current_over_the_oracle() -> Result<(), Box<dyn StdError>> {
    let inputs: Vec<String> = fs::read_to_string(INPUTS)?
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect();
    let observed =
        sheetrs_testkit::formulas::table(&sheetrs_testkit::formulas::observe(DIR, &inputs)?);
    let stored = fs::read_to_string(TABLE)?;
    let differences: Vec<String> = observed
        .lines()
        .zip(stored.lines())
        .filter(|(now, before)| now != before)
        .map(|(now, before)| format!("oracle {now:?}, table {before:?}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(observed.lines().count(), stored.lines().count());
    Ok(())
}

#[test]
fn every_input_has_a_line_in_the_table() -> Result<(), Box<dyn StdError>> {
    let inputs = fs::read_to_string(INPUTS)?;
    let table = fs::read_to_string(TABLE)?;
    let heads: Vec<&str> = table
        .lines()
        .map(|line| line.split('\t').next().unwrap_or_default())
        .collect();
    let wanted: Vec<&str> = inputs
        .lines()
        .filter(|line| !line.trim().is_empty())
        .collect();
    assert_eq!(heads, wanted);
    Ok(())
}

const EVAL_INPUTS: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data/eval_inputs.txt");
const EVAL_TABLE: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data/eval_observations.tsv");

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_table_of_operator_observations_is_current_over_the_oracle() -> Result<(), Box<dyn StdError>>
{
    let inputs: Vec<String> = fs::read_to_string(EVAL_INPUTS)?
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect();
    let observed =
        sheetrs_testkit::formulas::table(&sheetrs_testkit::formulas::observe(DIR, &inputs)?);
    let stored = fs::read_to_string(EVAL_TABLE)?;
    let differences: Vec<String> = observed
        .lines()
        .zip(stored.lines())
        .filter(|(now, before)| now.rsplit('\t').next() != before.rsplit('\t').next())
        .map(|(now, before)| format!("oracle {now:?}, table {before:?}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(observed.lines().count(), stored.lines().count());
    Ok(())
}

#[test]
fn every_operator_input_has_a_line_in_the_table() -> Result<(), Box<dyn StdError>> {
    let inputs = fs::read_to_string(EVAL_INPUTS)?;
    let table = fs::read_to_string(EVAL_TABLE)?;
    let heads: Vec<&str> = table
        .lines()
        .map(|line| line.split('\t').next().unwrap_or_default())
        .collect();
    let wanted: Vec<&str> = inputs
        .lines()
        .filter(|line| !line.trim().is_empty())
        .collect();
    assert_eq!(heads, wanted);
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn operators_calculate_alike_when_the_workbook_is_loaded_from_ods() -> Result<(), Box<dyn StdError>>
{
    let inputs: Vec<String> = fs::read_to_string(EVAL_INPUTS)?
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect();
    let from_xlsx = sheetrs_testkit::formulas::observe(DIR, &inputs)?;
    let from_ods = sheetrs_testkit::formulas::observe_from_ods(DIR, inputs.len())?;
    let differences: Vec<&str> = from_xlsx
        .iter()
        .zip(&from_ods)
        .filter(|(xlsx, ods)| &xlsx.value != *ods)
        .map(|(xlsx, _)| xlsx.input.as_str())
        .collect();
    // ODS keeps a number literal with 15 digits and a name that is a cell address is not the one
    // the formula names after it is saved, and the oracle reads `#REF!` after `:` as the error.
    assert_eq!(
        differences,
        ["123456789.123456789-123456789", "N1+1", "A1:#REF!"]
    );
    Ok(())
}

const CALL_INPUTS: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data/call_inputs.txt");
const CALL_TABLE: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data/call_observations.tsv");

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_table_of_function_observations_is_current_over_the_oracle() -> Result<(), Box<dyn StdError>>
{
    let inputs: Vec<String> = fs::read_to_string(CALL_INPUTS)?
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect();
    let observed =
        sheetrs_testkit::formulas::table(&sheetrs_testkit::formulas::observe(DIR, &inputs)?);
    let stored = fs::read_to_string(CALL_TABLE)?;
    let differences: Vec<String> = observed
        .lines()
        .zip(stored.lines())
        .filter(|(now, before)| now.rsplit('\t').next() != before.rsplit('\t').next())
        .map(|(now, before)| format!("oracle {now:?}, table {before:?}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(observed.lines().count(), stored.lines().count());
    Ok(())
}

#[test]
fn every_function_input_has_a_line_in_the_table() -> Result<(), Box<dyn StdError>> {
    let inputs = fs::read_to_string(CALL_INPUTS)?;
    let table = fs::read_to_string(CALL_TABLE)?;
    let heads: Vec<&str> = table
        .lines()
        .map(|line| line.split('\t').next().unwrap_or_default())
        .collect();
    let wanted: Vec<&str> = inputs
        .lines()
        .filter(|line| !line.trim().is_empty())
        .collect();
    assert_eq!(heads, wanted);
    Ok(())
}

const TEXT_INPUTS: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data/text_inputs.txt");
const TEXT_TABLE: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data/text_observations.tsv");

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_table_of_text_observations_is_current_over_the_oracle() -> Result<(), Box<dyn StdError>> {
    let inputs: Vec<String> = fs::read_to_string(TEXT_INPUTS)?
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect();
    let observed =
        sheetrs_testkit::formulas::table(&sheetrs_testkit::formulas::observe(DIR, &inputs)?);
    let stored = fs::read_to_string(TEXT_TABLE)?;
    let differences: Vec<String> = observed
        .lines()
        .zip(stored.lines())
        .filter(|(now, before)| now.rsplit('\t').next() != before.rsplit('\t').next())
        .map(|(now, before)| format!("oracle {now:?}, table {before:?}"))
        .collect();
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(observed.lines().count(), stored.lines().count());
    Ok(())
}

#[test]
fn every_text_input_has_a_line_in_the_table() -> Result<(), Box<dyn StdError>> {
    let inputs = fs::read_to_string(TEXT_INPUTS)?;
    let table = fs::read_to_string(TEXT_TABLE)?;
    let heads: Vec<&str> = table
        .lines()
        .map(|line| line.split('\t').next().unwrap_or_default())
        .collect();
    let wanted: Vec<&str> = inputs
        .lines()
        .filter(|line| !line.trim().is_empty())
        .collect();
    assert_eq!(heads, wanted);
    Ok(())
}
