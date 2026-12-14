//! What a cell that holds a type other than the one a formula expects gives, for the operators and
//! the functions that read it: a text, a number written as a text, an error and an empty cell, as the
//! oracle gives it (`operators_and_functions_over_cells_of_every_type_match_the_oracle` in `oracle_sums` compares the same inputs with the oracle).
//! The default setting of the conversion of texts to numbers applies (see `conversion`).

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, Value, Workbook};

type TestResult = Result<(), Box<dyn std::error::Error>>;

/// The formulas, in columns `C` to `I`, over `A1` and `A2` (`A2` holds 5). The condition of `IF` is
/// `A1=""` because the oracle's table gives `1` for a text that is not a number, which `IF(A1,..)`
/// does not (it is `#VALUE!`).
const FORMULAS: [&str; 7] = [
    "A1+1",
    "SUM(A1:A2)",
    "IF(A1=\"\",2,1)",
    "A1&\"x\"",
    "ISNUMBER(A1)",
    "COUNT(A1:A2)",
    "ISERROR(A1)",
];

fn constant(value: Value) -> Cell {
    Cell {
        value,
        formula: None,
        stale: false,
    }
}

fn formula(text: &str) -> Cell {
    Cell {
        value: Value::Empty,
        formula: Some(Formula::Text(text.to_owned())),
        stale: true,
    }
}

fn n(number: f64) -> Value {
    Value::Number(number)
}

fn t(text: &str) -> Value {
    Value::Text(text.into())
}

fn e(kind: ErrorKind) -> Value {
    Value::Error(kind)
}

fn results(a1: Option<Cell>) -> Result<Vec<Value>, Box<dyn std::error::Error>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    if let Some(cell) = a1 {
        sheet.set(CellPos { row: 0, col: 0 }, &cell)?;
    }
    sheet.set(CellPos { row: 1, col: 0 }, &constant(n(5.0)))?;
    for (column, text) in FORMULAS.iter().enumerate() {
        sheet.set(
            CellPos {
                row: 0,
                col: u32::try_from(column + 2)?,
            },
            &formula(text),
        )?;
    }
    sheet.finish();
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: true,
        },
    )?;
    let view = workbook.sheets().next().ok_or("no sheet")?;
    (2..)
        .take(FORMULAS.len())
        .map(|col| {
            Ok(view
                .get(CellPos { row: 0, col })
                .ok_or("no cell")?
                .to_cell()
                .value)
        })
        .collect()
}

#[test]
fn an_input_of_each_type_gives_the_results_of_its_readers() -> TestResult {
    let (na, div) = (ErrorKind::Na, ErrorKind::DivZero);
    let cases = [
        // A number; `A2` is 5 as well, so `COUNT` is 2.
        (
            Some(constant(n(10.0))),
            [
                n(11.0),
                n(15.0),
                n(1.0),
                t("10x"),
                Value::Bool(true),
                n(2.0),
                Value::Bool(false),
            ],
        ),
        // A text that is not a number: `Err:519` is `#VALUE!` for the operator and the text of a
        // range is left out of the sum and the count.
        (
            Some(constant(t("abc"))),
            [
                e(ErrorKind::Value),
                n(5.0),
                n(1.0),
                t("abcx"),
                Value::Bool(false),
                n(1.0),
                Value::Bool(false),
            ],
        ),
        // A number written as a text is converted by the operator and left out by the functions of a range.
        (
            Some(constant(t("5"))),
            [
                n(6.0),
                n(5.0),
                n(1.0),
                t("5x"),
                Value::Bool(false),
                n(1.0),
                Value::Bool(false),
            ],
        ),
        // `Err:32767` is `#N/A`.
        (
            Some(formula("NA()")),
            [
                e(na.clone()),
                e(na.clone()),
                e(na.clone()),
                e(na.clone()),
                Value::Bool(false),
                n(1.0),
                Value::Bool(true),
            ],
        ),
        // `Err:532` is `#DIV/0!`.
        (
            Some(formula("1/0")),
            [
                e(div.clone()),
                e(div.clone()),
                e(div.clone()),
                e(div),
                Value::Bool(false),
                n(1.0),
                Value::Bool(true),
            ],
        ),
        // An empty cell is 0 for the operator, "" for the join and for the condition.
        (
            None,
            [
                n(1.0),
                n(5.0),
                n(2.0),
                t("x"),
                Value::Bool(false),
                n(1.0),
                Value::Bool(false),
            ],
        ),
    ];
    for (a1, expected) in cases {
        let label = format!("{a1:?}");
        assert_eq!(results(a1)?, expected, "{label}");
    }
    Ok(())
}
