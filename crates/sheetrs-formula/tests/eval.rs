//! The tree interpreter calculates what the oracle calculated for the operators.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{Cell, CellPos, NamedExpression, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/eval_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/eval_observations.tsv"
);

/// The column of the formulas in the workbook of the oracle.
const FORMULA_COLUMN: u32 = 3;

/// What the table holds for these inputs and the interpreter does not calculate alike, with the
/// stage that closes each; see `docs/specs/formulas/values.md`.
const KNOWN: &[&str] = &[
    // Dates, times, currency and thousands separators read from a text: M4.
    r#""1/2"+1"#,
    r#""$1"+1"#,
    r#""1:30"+1"#,
    r#""2020-01-01"+1"#,
    r#""1,000"+1"#,
    r#""(1)"+1"#,
    r#""-$1"+1"#,
    r#""$-1"+1"#,
    r#""1$"+1"#,
    // The order of texts with accents follows the collation of the locale: M4.
    r#""é"<"f""#,
    r#""ä"="a""#,
    // A difference between one and two times 2^-48 of the operand is zero for operands near a
    // power of ten and is kept for others: M2.4.
    "1+4E-15-1",
    "1+4E-15=1",
];

/// The inputs the parser does not read; the oracle gives them an error of its own (`Err:5xx`),
/// which M2.6 reproduces.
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
    "1+", "1+*2", ")", "1 2", "1,2", "\"a", "#REF! A1", "A1 #REF!", "A1:#REF!",
];

fn workbook() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..3_u32 {
        for (column, base) in [(0_u32, 1.0), (1, 4.0)] {
            sheet.set(
                CellPos { row, col: column },
                &Cell {
                    value: Value::Number(base + f64::from(row)),
                    formula: None,
                    stale: false,
                },
            )?;
        }
    }
    // `D5` holds the formula `--1` in the workbook of the oracle; the cell holds its result.
    sheet.set(
        CellPos {
            row: 4,
            col: FORMULA_COLUMN,
        },
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    sheet.finish();
    workbook.sheet_builder("Hoja 2").finish();
    workbook.define_name(NamedExpression {
        name: "N1".to_owned(),
        scope: None,
        expression: "S1!$B$3".to_owned(),
        hidden: false,
    });
    Ok(workbook)
}

/// What the oracle reports for a boolean is a number, so a boolean matches `n:0` and `n:1`.
fn same(value: &Value, observed: &str) -> bool {
    let number = |text: &str| text.parse::<f64>().ok();
    match (value, observed.split_once(':')) {
        (Value::Number(n), Some(("n", text))) => number(text)
            .and_then(|o| n.partial_cmp(&o))
            .is_some_and(std::cmp::Ordering::is_eq),
        (Value::Bool(flag), Some(("n", text))) => number(text) == Some(f64::from(u8::from(*flag))),
        (Value::Text(t), Some(("s", text))) => &**t == text,
        (Value::Error(kind), Some(("e", rest))) => rest
            .split_once(':')
            .is_some_and(|(_, e)| e == kind.as_text()),
        _ => false,
    }
}

#[test]
fn operators_calculate_as_the_oracle_does() -> Result<(), Box<dyn StdError>> {
    let workbook = workbook()?;
    let table = fs::read_to_string(TABLE)?;
    let inputs = fs::read_to_string(INPUTS)?;
    let names = ["N1"];
    let mut differences = Vec::new();
    let mut unparsed = Vec::new();
    for (index, (input, line)) in inputs.lines().zip(table.lines()).enumerate() {
        let observed = line.rsplit('\t').next().unwrap_or_default();
        let Ok(expression) = parse(input, Dialect::Ooxml, Context { names: &names }) else {
            unparsed.push(input);
            continue;
        };
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            // The formulas of the oracle are in column D, one in each row, from the first.
            cell: CellPos {
                row: u32::try_from(index)?,
                col: FORMULA_COLUMN,
            },
        };
        let value = evaluate(&expression, &site);
        if KNOWN.contains(&input) {
            continue;
        }
        // The same formula in the grammar of ODS is calculated alike.
        if ODS_DIFFERS.contains(&input) || input.starts_with("N1") {
            // ODS writes a number with 15 digits, and a name that is a cell address with `_`,
            // so the oracle too calculates these differently when it loads the file: see
            // `operators_calculate_alike_when_the_workbook_is_loaded_from_ods` in the testkit.
        } else {
            let ods = sheetrs_formula::print(&expression, Dialect::OpenFormula);
            match parse(&ods, Dialect::OpenFormula, Context { names: &names }) {
                Ok(again) if evaluate(&again, &site) == value => {}
                other => differences.push(format!(
                    "{input:?} in ODS as {ods:?}: {value:?}, then {:?}",
                    other.map(|e| evaluate(&e, &site))
                )),
            }
        }
        if !same(&value, observed) {
            differences.push(format!(
                "{input:?}: oracle {observed}, calculated {value:?}"
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    assert_eq!(unparsed, UNPARSED);
    Ok(())
}

#[test]
fn names_that_refer_to_themselves_are_a_cycle_and_long_chains_are_not()
-> Result<(), Box<dyn StdError>> {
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
    };
    let value = |text: &str| -> Result<Value, Box<dyn StdError>> {
        Ok(evaluate(
            &parse(text, Dialect::Ooxml, Context { names: &names }).map_err(|e| e.to_string())?,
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
