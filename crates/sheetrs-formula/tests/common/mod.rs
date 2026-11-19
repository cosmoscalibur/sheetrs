//! What the tests of the evaluator share: the workbook of the oracle and the comparison with what
//! it observed.

use std::error::Error as StdError;

use sheetrs_core::{Cell, CellPos, NamedExpression, Value, Workbook};

/// The column of the formulas in the workbook of the oracle.
pub const FORMULA_COLUMN: u32 = 3;

pub fn workbook() -> Result<Workbook, Box<dyn StdError>> {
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
    // `F1:G3` hold a text, a text that is a number, a boolean, an error, a number and a negative
    // number, as in the workbook of the oracle.
    for (row, column, value) in [
        (0, 5, Value::Text("a".into())),
        (1, 5, Value::Text("12".into())),
        (2, 5, Value::Bool(true)),
        (0, 6, Value::Error(sheetrs_core::ErrorKind::DivZero)),
        (1, 6, Value::Number(2.5)),
        (2, 6, Value::Number(-7.0)),
    ] {
        sheet.set(
            CellPos { row, col: column },
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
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
pub fn same(value: &Value, observed: &str) -> bool {
    let number = |text: &str| text.parse::<f64>().ok();
    match (value, observed.split_once(':')) {
        (Value::Number(n), Some(("n", text))) => number(text).is_some_and(|o| {
            n.partial_cmp(&o).is_some_and(std::cmp::Ordering::is_eq)
                && n.is_sign_negative() == o.is_sign_negative()
        }),
        (Value::Bool(flag), Some(("n", text))) => number(text) == Some(f64::from(u8::from(*flag))),
        (Value::Text(t), Some(("s", text))) => &**t == text,
        (Value::Error(kind), Some(("e", rest))) => rest
            .split_once(':')
            .is_some_and(|(_, e)| e == kind.as_text()),
        _ => false,
    }
}
