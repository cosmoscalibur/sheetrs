//! The table of observations of formulas is what the oracle observes now.

use std::error::Error as StdError;
use std::fs;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/data");

/// The tables of observations: the name of the file of inputs and of the table of each.
const TABLES: &[(&str, &str)] = &[
    ("formula_inputs.txt", "formula_observations.tsv"),
    ("eval_inputs.txt", "eval_observations.tsv"),
    ("call_inputs.txt", "call_observations.tsv"),
    ("text_inputs.txt", "text_observations.tsv"),
    ("lookup_inputs.txt", "lookup_observations.tsv"),
    ("criteria_inputs.txt", "criteria_observations.tsv"),
    ("date_inputs.txt", "date_observations.tsv"),
    ("date1904_inputs.txt", "date1904_observations.tsv"),
    ("format_inputs.txt", "format_observations.tsv"),
];

fn inputs_of(file: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    Ok(fs::read_to_string(format!("{DATA}/{file}"))?
        .lines()
        .filter(|line| !line.trim().is_empty())
        .map(str::to_owned)
        .collect())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn formula_data_is_what_the_oracle_reads() -> Result<(), Box<dyn StdError>> {
    let mut differences = Vec::new();
    for (inputs, table) in TABLES {
        let observed = sheetrs_testkit::formulas::table(&sheetrs_testkit::formulas::observe_in(
            DIR,
            &inputs_of(inputs)?,
            inputs.starts_with("date1904"),
        )?);
        let stored = fs::read_to_string(format!("{DATA}/{table}"))?;
        // The first table keeps the text saved in XLSX and ODS too; the others only the values.
        let compare_whole_line = *table == "formula_observations.tsv";
        for (now, before) in observed.lines().zip(stored.lines()) {
            let same = if compare_whole_line {
                now == before
            } else {
                now.rsplit('\t').next() == before.rsplit('\t').next()
            };
            if !same {
                differences.push(format!("{table}: oracle {now:?}, table {before:?}"));
            }
        }
        if observed.lines().count() != stored.lines().count() {
            differences.push(format!("{table}: the number of lines differs"));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn every_formula_input_has_the_value_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    for (inputs, table) in TABLES {
        let stored = fs::read_to_string(format!("{DATA}/{table}"))?;
        let heads: Vec<&str> = stored
            .lines()
            .map(|line| line.split('\t').next().unwrap_or_default())
            .collect();
        assert_eq!(heads, inputs_of(inputs)?, "{table}");
    }
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn operators_calculate_alike_ods() -> Result<(), Box<dyn StdError>> {
    let inputs = inputs_of("eval_inputs.txt")?;
    let from_xlsx = sheetrs_testkit::formulas::observe(DIR, &inputs)?;
    let from_ods = sheetrs_testkit::formulas::observe_from_ods(DIR, inputs.len())?;
    let differences: Vec<&str> = from_xlsx
        .iter()
        .zip(&from_ods)
        .filter(|(xlsx, ods)| &xlsx.value != *ods)
        .map(|(xlsx, _)| xlsx.input.as_str())
        .collect();
    // ODS keeps a number literal with 15 digits and a name that is a cell address is not the one
    // the formula names after it is saved, and the oracle reads a `#REF!` that no sheet goes
    // before as the error in ODS and as a name that is not found in XLSX.
    assert_eq!(
        differences,
        [
            "123456789.123456789-123456789",
            "N1+1",
            "A1:#REF!",
            "#REF!&\"x\"",
            "#ref!+1",
            "#REF!",
            "SUM(#REF!)",
            "(A1,#REF!)"
        ]
    );
    Ok(())
}
