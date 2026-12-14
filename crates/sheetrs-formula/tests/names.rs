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

#[test]
fn defined_names_are_written_as_the_oracle_saved_them() -> Result<(), Box<dyn StdError>> {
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
        let input = &*loaded;
        let to_xlsx = translate_name(input, Dialect::Ooxml, Dialect::Ooxml, context);
        if to_xlsx.text != *xlsx {
            differences.push(format!(
                "xlsx {input:?}: oracle {xlsx:?}, written {:?}",
                to_xlsx.text
            ));
        }
        let saved = sheetrs_formula::saved_ooxml_name(input, context);
        if saved != *xlsx {
            differences.push(format!(
                "saved {input:?}: oracle {xlsx:?}, written {saved:?}"
            ));
        }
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
        if written != *ods {
            differences.push(format!(
                "ods  {input:?}: oracle {ods:?}, written {written:?}"
            ));
        }
        // And back from what ODS saved.
        let (_, saved) = ods.split_once(':').ok_or("not a name of ODS")?;
        let back = translate_name(saved, Dialect::OpenFormula, Dialect::Ooxml, context);
        if back.text != *xlsx {
            differences.push(format!(
                "from ods {ods:?}: oracle {xlsx:?}, written {:?}",
                back.text
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn saved_names_quote_sheets_and_write_one_cell_ranges_as_cells() {
    for (text, saved) in [
        ("S1!$A$1:$A$1", "'S1'!$A$1"),
        ("SUM(S1!$A$1:$A$1)", "SUM('S1'!$A$1)"),
        ("S1!$A$1:A1", "'S1'!$A$1:A1"),
        ("SUM(", "SUM("),
    ] {
        assert_eq!(
            sheetrs_formula::saved_ooxml_name(text, Context::default()),
            saved,
            "{text}"
        );
    }
}

#[test]
fn saved_formulas_write_one_cell_ranges_as_cells() {
    for (text, saved) in [
        ("SUM(A1:A1)", "SUM(A1)"),
        ("SUM(a1:A1)", "SUM(A1)"),
        ("SUM($A$1:$A$1,A2:A2)", "SUM($A$1,A2)"),
        ("SUM(S1!A1:A1)", "SUM('S1'!A1)"),
        ("SUM($A$1:A1)", "SUM($A$1:A1)"),
        ("SUM(A:A)+SUM(1:1)", "SUM(A:A)+SUM(1:1)"),
        ("\"A1:A1\"&S1!B2", "\"A1:A1\"&S1!B2"),
        ("SUM(A1:A10)", "SUM(A1:A10)"),
    ] {
        assert_eq!(
            sheetrs_formula::saved_ooxml(text, Context::default()),
            saved,
            "{text}"
        );
    }
}
