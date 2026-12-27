//! The tree interpreter calculates what the oracle calculated for the operators.

use sheetrs_core::{Cell, CellPos, FormulaGrammar, NamedExpression, Value, Workbook};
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

#[test]
fn operators_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "eval")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// A workbook with the names `loop`, which reads itself, and `n0` to `n40`, each of which adds 1 to the
/// one before it.
fn workbook_with_chained_names() -> Workbook {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    let define = |workbook: &mut Workbook, name: &str, expression: &str| {
        workbook.define_name(NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: expression.to_owned(),
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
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
    workbook
}

/// The value of the formula `text` over the names of [`workbook_with_chained_names`].
fn value_over_names(text: &str) -> Result<Value, Box<dyn StdError>> {
    let workbook = workbook_with_chained_names();
    let names: Vec<String> = workbook.names().iter().map(|n| n.name.clone()).collect();
    let names: Vec<&str> = names.iter().map(String::as_str).collect();
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 0 },
        now: common::NOW,
        resolver: None,
    };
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
}

#[test]
fn a_name_that_reads_itself_is_err_522() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_over_names("loop")?,
        Value::Error(sheetrs_core::ErrorKind::Other("Err:522".into()))
    );
    Ok(())
}

#[test]
fn a_long_chain_of_names_calculates() -> Result<(), Box<dyn StdError>> {
    assert_eq!(value_over_names("n40")?, Value::Number(41.0));
    Ok(())
}

/// The value of the formula `text` in a workbook of a grammar, read in a dialect.
fn value_in_grammar(
    grammar: FormulaGrammar,
    dialect: Dialect,
    text: &str,
) -> Result<Value, Box<dyn StdError>> {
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
    Ok(evaluate(&expression, &site))
}

#[test]
fn a_user_defined_function_that_does_not_exist_is_addin_in_the_ooxml_grammar()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_in_grammar(FormulaGrammar::Ooxml, Dialect::Ooxml, "_xludf.UNIQUE(1)")?,
        Value::Error(sheetrs_core::ErrorKind::Other("#ADDIN?".into()))
    );
    Ok(())
}

#[test]
fn a_function_that_does_not_exist_is_name_in_the_open_formula_grammar()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_in_grammar(
            FormulaGrammar::OpenFormula,
            Dialect::OpenFormula,
            "FOOBAR(1)"
        )?,
        Value::Error(sheetrs_core::ErrorKind::Name)
    );
    Ok(())
}

#[test]
fn a_reference_of_a_name_that_is_not_absolute_moves_with_the_cell_that_uses_it() {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..3 {
        let cell = Cell {
            value: Value::Number(f64::from(row + 1) * 10.0),
            formula: None,
            stale: false,
        };
        sheet.set(CellPos { row, col: 0 }, &cell).expect("cell");
    }
    sheet.finish();
    workbook.define_name(NamedExpression {
        name: "here".to_owned(),
        scope: None,
        expression: "S1!$A1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let names = ["here"];
    let context = Context {
        names: &names,
        sheets: Some(&["S1"]),
    };
    let expression = parse("here", Dialect::Ooxml, context).expect("formula");
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 2, col: 4 },
        now: 0.0,
        resolver: None,
    };
    assert_eq!(evaluate(&expression, &site), Value::Number(30.0));
}
#[test]
fn a_relative_reference_of_a_name_is_written_from_its_base_cell() {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..3 {
        let cell = Cell {
            value: Value::Number(f64::from(row + 1) * 10.0),
            formula: None,
            stale: false,
        };
        sheet.set(CellPos { row, col: 0 }, &cell).expect("cell");
    }
    sheet.finish();
    // From `B2` the reference is to the cell of the column `A` of its row.
    workbook.define_name(NamedExpression {
        name: "here".to_owned(),
        scope: None,
        expression: "S1!$A2".to_owned(),
        base: CellPos { row: 1, col: 1 },
        base_sheet: 0,
        hidden: false,
    });
    let context = Context {
        names: &["here"],
        sheets: Some(&["S1"]),
    };
    let expression = parse("here", Dialect::Ooxml, context).expect("formula");
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 2, col: 4 },
        now: 0.0,
        resolver: None,
    };
    assert_eq!(evaluate(&expression, &site), Value::Number(30.0));
}
