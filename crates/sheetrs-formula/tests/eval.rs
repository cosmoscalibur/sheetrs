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

/// Dates, times and currency read from a text; see `docs/specs/formulas/values.md`.
const DATES_AND_CURRENCY_READ_FROM_A_TEXT: &[&str] = &[r#""1/2"+1"#, r#""$-1"+1"#, r#""1$"+1"#];

/// The inputs with a number of more than 15 digits, which ODS cannot keep.
const NUMBERS_OF_MORE_THAN_15_DIGITS_IN_ODS: &[&str] =
    &["123456789.123456789-123456789", "9007199254740993&\"\""];

/// The inputs the parser does not read; the oracle gives them an error of its own (`Err:5xx`),
/// which the engine reproduces.
const TEXTS_THE_PARSER_REJECTS: &[&str] = &[
    "1+",
    "1+*2",
    "(1",
    ")",
    "1,2",
    "\"a",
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

/// ODS writes a name that is a cell address with `_`, so the oracle too calculates these
/// differently when it loads the file: see `operators_calculate_alike_ods` in the testkit.
const NAMES_THAT_ARE_CELL_ADDRESSES_IN_ODS: &[&str] = &["N1+1", "N1&\"x\""];
/// A `#REF!` alone is the error when `LibreOffice` reads it from ODS.
const BARE_REF_ERROR_IN_ODS: &[&str] = &["1 2", "#REF! A1", "A1 #REF!"];

#[test]
fn operators_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let in_ods = [
        NUMBERS_OF_MORE_THAN_15_DIGITS_IN_ODS,
        NAMES_THAT_ARE_CELL_ADDRESSES_IN_ODS,
        BARE_REF_ERROR_IN_ODS,
    ]
    .concat();
    let found = common::differences(
        INPUTS,
        TABLE,
        DATES_AND_CURRENCY_READ_FROM_A_TEXT,
        &[],
        TEXTS_THE_PARSER_REJECTS,
        &in_ods,
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

#[test]
fn name_cycles_are_errors_and_long_chains_of_names_calculate() -> Result<(), Box<dyn StdError>> {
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
fn the_error_of_an_unknown_function_depends_on_the_grammar_and_the_dialect()
-> Result<(), Box<dyn StdError>> {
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
