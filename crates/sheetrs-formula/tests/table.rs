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
/// formula in ODS, a parenthesis left open, which the oracle closes and the engine leaves as it
/// is (an incomplete formula is not repaired), and a run of sheets whose first end is not a sheet
/// of the workbook, which the oracle keeps as a name that is not found and the parser, which does
/// not know the sheets, reads as a run.
const KNOWN: &[(&str, &str)] = &[
    ("(1", "xlsx"),
    ("(1", "ods"),
    ("MIN()", "xlsx"),
    ("SUM(1;2)", "ods"),
    ("A1:", "ods"),
    ("SUM(S1:'Hoja 2'!A1:A1)", "ods"),
    ("rng:Sheet1!A1:B2", "xlsx"),
    ("rng:Sheet1!A1:B2", "ods"),
    ("N1:S1!A1", "xlsx"),
    ("N1:S1!A1", "ods"),
    ("SUM(rng:S1!A1:B2)", "xlsx"),
    ("SUM(rng:S1!A1:B2)", "ods"),
    ("nosuch:S1!A1", "xlsx"),
    ("nosuch:S1!A1", "ods"),
    ("S1:nosuch!A1", "xlsx"),
    ("S1:nosuch!A1", "ods"),
];

/// The names the workbook of the observations defines.
const NAMES: &[&str] = &["N1", "rng"];

#[test]
fn formulas_written() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(TABLE)?;
    let context = Context { names: NAMES };
    let mut differences = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, xlsx, ods, _value] = fields.as_slice() else {
            return Err(format!("not a row: {line:?}").into());
        };
        // The text as the reader of XLSX keeps it: a `#REF!` that is a name not found is `#ref!`.
        let loaded = sheetrs_formula::loaded_ooxml(input);
        let (written_xlsx, written_ods) = match parse(&loaded, Dialect::Ooxml, context) {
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
fn ods_formulas_both_grammars() -> Result<(), Box<dyn StdError>> {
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

const R1C1_TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/r1c1_observations.tsv"
);

/// The cell that `base` names, such as `D5`, as a position.
fn position(base: &str) -> Result<sheetrs_core::CellPos, Box<dyn StdError>> {
    let cell = sheetrs_core::CellRef::from_a1(base)?;
    Ok(sheetrs_core::CellPos {
        row: cell.row.index,
        col: cell.col.index,
    })
}

#[test]
fn references_a1_r1c1_round_trip() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(R1C1_TABLE)?;
    let mut differences = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [base, a1, r1c1, expected_back] = fields.as_slice() else {
            return Err(format!("not a row: {line:?}").into());
        };
        // The oracle reads a name, a sheet or a text that is not a reference in a way that is
        // not the one of a reference.
        if a1.contains('\'') || a1.starts_with('R') {
            continue;
        }
        let base = position(base)?;
        let context = Context::default();
        let expression = parse(a1, Dialect::Ooxml, context)?;
        let written = sheetrs_formula::print_at(&expression, Dialect::Ooxml, Some(base));
        if written != *r1c1 {
            differences.push(format!(
                "to r1c1 {a1:?}: oracle {r1c1:?}, written {written:?}"
            ));
        }
        let back = sheetrs_formula::parse_at(&written, Dialect::Ooxml, context, Some(base))?;
        let again = print(&back, Dialect::Ooxml);
        if again != *expected_back {
            differences.push(format!(
                "back {written:?}: expected {expected_back:?}, written {again:?}"
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn sheet_references_r1c1_round_trip() -> Result<(), Box<dyn StdError>> {
    let base = position("D5")?;
    let context = Context::default();
    for a1 in ["'Hoja 2'!A1", "S1!$A$1:B2", "S1:S3!C4", "SUM(S1!A:A,1)"] {
        let expression = parse(a1, Dialect::Ooxml, context).map_err(|e| format!("a1 {a1}: {e}"))?;
        let written = sheetrs_formula::print_at(&expression, Dialect::Ooxml, Some(base));
        let back = sheetrs_formula::parse_at(&written, Dialect::Ooxml, context, Some(base))
            .map_err(|e| format!("r1c1 {written}: {e}"))?;
        assert_eq!(
            print(&back, Dialect::Ooxml),
            print(&expression, Dialect::Ooxml),
            "{written}"
        );
    }
    // A shift that leaves the sheet is not read as a reference.
    assert!(sheetrs_formula::parse_at("R[-10]C", Dialect::Ooxml, context, Some(base)).is_err());
    Ok(())
}
