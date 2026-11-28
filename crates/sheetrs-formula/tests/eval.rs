//! The tree interpreter calculates what the oracle calculated for the operators.

use sheetrs_core::{CellPos, FormulaGrammar, NamedExpression, Value, Workbook};
use std::error::Error as StdError;

mod common;
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/eval_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/eval_observations.tsv"
);

/// What the table holds for these inputs and the interpreter does not calculate alike, with the
/// stage that closes each; see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // Dates, times, currency and thousands separators read from a text: M2.
    r#""1/2"+1"#,
    r#""$1"+1"#,
    r#""1:30"+1"#,
    r#""2020-01-01"+1"#,
    r#""1,000"+1"#,
    r#""(1)"+1"#,
    r#""-$1"+1"#,
    r#""$-1"+1"#,
    r#""1$"+1"#,
    // The order of texts with accents follows the collation of the locale: M2.
    r#""é"<"f""#,
    r#""ä"="a""#,
    // A difference between one and two times 2^-48 of the operand is zero for operands near a
    // power of ten and is kept for others: M2.
    "1+4E-15-1",
    "1+4E-15=1",
];

/// The inputs the parser does not read; the oracle gives them an error of its own (`Err:5xx`),
/// which M2 reproduces.
/// The inputs with a number of more than 15 digits, which ODS cannot keep.
const ODS_DIFFERS: &[&str] = &[
    "123456789.123456789-123456789",
    "9007199254740993&\"\"",
    "123456789012345678&\"\"",
    "12345678901234567&\"\"",
    "1.23456789012345678&\"\"",
    "2^53+1&\"\"",
];

const UNPARSED: &[&str] = &[
    "1+",
    "1+*2",
    "(1",
    ")",
    "1 2",
    "1,2",
    "\"a",
    "#REF! A1",
    "A1 #REF!",
    "A1:#REF!",
    "*1",
    "SUM(1,*2)",
    "(*1)",
    ":A1",
    "A1::B1",
    "1<>*2",
    "<1",
    "*1+",
    "(1+)",
    "SUM(1+)",
    "SUM(1+,2)",
    "1^*2",
    "/1",
    "(1+-)",
    "(-)",
];

#[test]
fn operators_calculate() -> Result<(), Box<dyn StdError>> {
    let mut ods_differs = ODS_DIFFERS.to_vec();
    // ODS writes a name that is a cell address with `_`, so the oracle too calculates these
    // differently when it loads the file: see
    // `operators_calculate_alike_ods` in the testkit.
    ods_differs.extend(["N1+1", "N1&\"x\""]);
    // A `#REF!` alone is the error when `LibreOffice` reads it from ODS.
    ods_differs.extend(["#REF! A1", "A1 #REF!", "A1:#REF!"]);
    let found = common::differences(INPUTS, TABLE, KNOWN, &[], UNPARSED, &ods_differs)?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn name_cycles_long_chains() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    let define = |workbook: &mut Workbook, name: &str, expression: &str| {
        workbook.define_name(NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: expression.to_owned(),
            hidden: false,
        });
    };
    define(&mut workbook, "loop", "loop+loop");
    define(&mut workbook, "n0", "1");
    for number in 1..=40 {
        define(
            &mut workbook,
            &format!("n{number}"),
            &format!("n{}+1", number - 1),
        );
    }
    let names: Vec<String> = workbook.names().iter().map(|n| n.name.clone()).collect();
    let names: Vec<&str> = names.iter().map(String::as_str).collect();
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 0 },
        now: common::NOW,
        resolver: None,
    };
    let value = |text: &str| -> Result<Value, Box<dyn StdError>> {
        Ok(evaluate(
            &parse(
                text,
                Dialect::Ooxml,
                Context {
                    names: &names,
                    sheets: None,
                },
            )
            .map_err(|e| e.to_string())?,
            &site,
        ))
    };
    assert_eq!(
        value("loop")?,
        Value::Error(sheetrs_core::ErrorKind::Other("Err:522".into()))
    );
    assert_eq!(value("n40")?, Value::Number(41.0));
    Ok(())
}

#[test]
fn unknown_function_error_kinds() -> Result<(), Box<dyn StdError>> {
    let value = |grammar: FormulaGrammar, dialect: Dialect, text: &str| {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("S1").finish();
        workbook.set_formula_grammar(grammar);
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: CellPos { row: 0, col: 0 },
            now: common::NOW,
            resolver: None,
        };
        let expression = parse(
            text,
            dialect,
            Context {
                names: &[],
                sheets: None,
            },
        )
        .map_err(|e| e.to_string())?;
        Ok::<Value, Box<dyn StdError>>(evaluate(&expression, &site))
    };
    assert_eq!(
        value(FormulaGrammar::Ooxml, Dialect::Ooxml, "_xludf.UNIQUE(1)")?,
        Value::Error(sheetrs_core::ErrorKind::Other("#ADDIN?".into()))
    );
    assert_eq!(
        value(
            FormulaGrammar::OpenFormula,
            Dialect::OpenFormula,
            "FOOBAR(1)"
        )?,
        Value::Error(sheetrs_core::ErrorKind::Name)
    );
    Ok(())
}
