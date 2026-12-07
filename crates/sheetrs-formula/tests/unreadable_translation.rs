//! A formula whose text cannot be read is written in the other format as the oracle writes it: the
//! table of `observe_unreadable.py` has, for each text, what the oracle saved in an XLSX file and in an
//! ODS file after it loaded the text.

use std::error::Error as StdError;
use std::fs;

use sheetrs_formula::{Context, Dialect, translate};

const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/unreadable_observations.tsv"
);

#[test]
fn unreadable_formulas_are_written_as_the_oracle_writes_them() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(TABLE)?;
    let sheets = ["S1", "S2"];
    let context = Context {
        names: &[],
        sheets: Some(&sheets),
    };
    let mut differences = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [format, _, written, _, _, _, _, _, saved_xlsx, saved_ods] = fields[..] else {
            return Err(format!("a line of ten fields: {line}").into());
        };
        let (from, to, expected, text) = if format == "xlsx" {
            (
                Dialect::Ooxml,
                Dialect::OpenFormula,
                saved_ods,
                written.to_owned(),
            )
        } else {
            (
                Dialect::OpenFormula,
                Dialect::Ooxml,
                saved_xlsx,
                format!("of:={written}"),
            )
        };
        let shown = translate(&text, from, to, context)?;
        let shown = shown.strip_prefix("of:=").unwrap_or(&shown);
        let expected = expected.strip_prefix("of:=").unwrap_or(expected);
        if shown != expected {
            differences.push(format!(
                "{format} {written:?}: oracle {expected:?}, written {shown:?}"
            ));
        }
    }
    assert!(
        differences.is_empty(),
        "{} differ:\n{}",
        differences.len(),
        differences.join("\n")
    );
    Ok(())
}
