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
