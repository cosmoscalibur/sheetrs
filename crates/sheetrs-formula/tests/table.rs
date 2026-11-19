//! The printer writes formulas as the oracle saved them.

use std::error::Error as StdError;
use std::fs;

use sheetrs_formula::{Context, Dialect, parse, print};

const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/formula_observations.tsv"
);

/// Inputs whose text the oracle saves in a way that depends on something other than the text:
/// the arity of a function that is called with none, and the saving of text that is not a
/// formula in ODS.
const KNOWN: &[(&str, &str)] = &[
    ("MIN()", "xlsx"),
    ("SUM(1;2)", "ods"),
    ("A1:", "ods"),
    ("SUM(S1:'Hoja 2'!A1:A1)", "ods"),
];

/// The names the workbook of the observations defines.
const NAMES: &[&str] = &["N1", "rng"];

#[test]
fn formulas_are_written_as_the_oracle_saved_them() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(TABLE)?;
    let context = Context { names: NAMES };
    let mut differences = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, xlsx, ods, _value] = fields.as_slice() else {
            return Err(format!("not a row: {line:?}").into());
        };
        let (written_xlsx, written_ods) = match parse(input, Dialect::Ooxml, context) {
            Ok(expression) => (
                print(&expression, Dialect::Ooxml),
                format!("of:={}", print(&expression, Dialect::OpenFormula)),
            ),
            // A formula that cannot be read is saved as it was written.
            Err(_) => ((*input).to_owned(), format!("of:={input}")),
        };
        let known = |dialect: &str| KNOWN.contains(&(*input, dialect));
        if written_xlsx != *xlsx && !known("xlsx") {
            differences.push(format!(
                "xlsx {input:?}: oracle {xlsx:?}, written {written_xlsx:?}"
            ));
        }
        if written_ods != *ods && !known("ods") {
            differences.push(format!(
                "ods  {input:?}: oracle {ods:?}, written {written_ods:?}"
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn formulas_saved_in_ods_are_read_and_written_in_both_grammars() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(TABLE)?;
    let context = Context { names: NAMES };
    let mut differences = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, xlsx, ods, _value] = fields.as_slice() else {
            return Err(format!("not a row: {line:?}").into());
        };
        // Only the formulas that can be read were saved as formulas.
        if parse(input, Dialect::Ooxml, context).is_err()
            || KNOWN.iter().any(|(known, _)| known == input)
        {
            continue;
        }
        let Some(text) = ods.strip_prefix("of:=") else {
            differences.push(format!("{input:?}: no formula in ODS"));
            continue;
        };
        let in_ods = Context {
            names: &["_N1", "rng"],
        };
        match parse(text, Dialect::OpenFormula, in_ods) {
            Ok(expression) => {
                let (to_xlsx, to_ods) = (
                    print(&expression, Dialect::Ooxml),
                    print(&expression, Dialect::OpenFormula),
                );
                if to_xlsx != *xlsx {
                    differences.push(format!(
                        "to xlsx {ods:?}: oracle {xlsx:?}, written {to_xlsx:?}"
                    ));
                }
                if to_ods != text {
                    differences.push(format!("to ods  {ods:?}: written {to_ods:?}"));
                }
            }
            Err(_) => differences.push(format!("{ods:?} cannot be read")),
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}
