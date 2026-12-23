//! The functions that split, convert and encode a text calculate what the oracle calculated.

use std::error::Error as StdError;

use sheetrs_core::{Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_more_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_more_observations.tsv"
);

#[test]
fn functions_that_split_convert_and_encode_a_text_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "text_more")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The oracle holds texts of up to 268435455 UTF-16 units, gives `Err:513` past that, also to a
/// concatenation, and `Err:502` to a count that does not fit 32 bits.
#[test]
fn a_text_longer_than_those_of_the_office_is_an_overflow() -> Result<(), Box<dyn StdError>> {
    let workbook = Workbook::new();
    for (formula, expected) in [
        (r#"LEN(REPT("a",100000001))"#, "100000001"),
        (r#"LEN(REPT("a",268435456))"#, "Err:513"),
        (r#"LEN(REPT("\u{1F600}",134217728))"#, "Err:513"),
        (r#"LEN(REPT("a",200000000)&REPT("a",100000000))"#, "Err:513"),
        (r#"LEN(REPT("",2147483647))"#, "0"),
        (r#"LEN(REPT("",2147483648))"#, "Err:502"),
    ] {
        let parsed = parse(formula, Dialect::Ooxml, Context::default())?;
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: sheetrs_core::CellPos { row: 0, col: 0 },
            now: 45_000.0,
            resolver: None,
        };
        let shown = match evaluate(&parsed, &site) {
            Value::Number(number) => number.to_string(),
            Value::Error(kind) => kind.as_text().to_owned(),
            other => format!("{other:?}"),
        };
        assert_eq!(shown, expected, "{formula}");
    }
    Ok(())
}
