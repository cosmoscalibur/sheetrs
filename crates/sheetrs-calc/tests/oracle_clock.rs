//! The calls of `NOW` and `TODAY` read the clock apart, in the oracle and in the engine: two calls inside one cell give
//! two instants, a microsecond or more apart, and a comparison of the two takes them as equal.
//!
//! `observe_clock.py` made the same measurement on a document that it saves and loads as XLSX and as ODS, with the
//! results of the formulas cached as -999 so that a load calculates them: the differences between the two calls are
//! whole microseconds (`NOW()-NOW()` is -4.6e-11 days or less in magnitude, 4 microseconds), the two calls that a formula
//! of 300000 rows separates are about 30 ms apart, and the two comparisons are `TRUE`.

use std::collections::BTreeMap;
use std::io::Cursor;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, Value};
use sheetrs_testkit::case::{Case, CellInput, CellValue, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{Book, Content, package};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// A second, in days.
const SECOND: f64 = 1.0 / 86_400.0;

/// The formulas of column `A`, with their text in the grammar of XLSX and in the one of the oracle.
const FORMULAS: [(&str, &str); 5] = [
    ("NOW()-NOW()", "=NOW()-NOW()"),
    ("NOW()=NOW()", "=NOW()=NOW()"),
    ("TODAY()=TODAY()", "=TODAY()=TODAY()"),
    (
        "NOW()-(SUMPRODUCT(ROW($F$1:$F$300000)^2)*0+NOW())",
        "=NOW()-(SUMPRODUCT(ROW($F$1:$F$300000)^2)*0+NOW())",
    ),
    ("TODAY()-TODAY()", "=TODAY()-TODAY()"),
];

/// What the five formulas gave, as numbers (a comparison is 1 for `TRUE`).
fn check(values: &[f64], who: &str) {
    assert!(
        values[0].abs() < SECOND,
        "{who}: NOW()-NOW() is {}",
        values[0]
    );
    assert_eq!(values[1], 1.0, "{who}: NOW()=NOW()");
    assert_eq!(values[2], 1.0, "{who}: TODAY()=TODAY()");
    assert!(
        values[3] < 0.0 && values[3] > -10.0 * SECOND,
        "{who}: the call after the slow formula is later: {}",
        values[3]
    );
    assert_eq!(values[4], 0.0, "{who}: TODAY()-TODAY()");
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn calls_of_now_read_the_clock_apart() -> TestResult {
    // The oracle calculates the formulas as it creates them, and again as it loads the same formulas from XLSX.
    let created = Case {
        name: "clock_created".to_owned(),
        sheets: vec![SheetSpec {
            name: "S1".to_owned(),
            cells: FORMULAS
                .iter()
                .enumerate()
                .map(|(row, (_, text))| {
                    (format!("A{}", row + 1), CellInput::Text((*text).to_owned()))
                })
                .collect(),
        }],
        ops: Vec::new(),
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A5".to_owned(),
        }],
    };
    let cells: Vec<(String, Content<'static>)> = FORMULAS
        .iter()
        .enumerate()
        .map(|(row, (text, _))| (format!("A{}", row + 1), Content::Formula(text)))
        .collect();
    let view: Vec<(&str, Content<'static>)> = cells
        .iter()
        .map(|(address, content)| (address.as_str(), *content))
        .collect();
    let bytes = package(&Book {
        generator: Some("Microsoft Excel"),
        sheets: &[("S1", &view)],
        names: &[],
    })?;
    let path = format!("{DIR}/clock.xlsx");
    std::fs::write(&path, &bytes)?;
    let loaded = Case {
        name: "clock_loaded".to_owned(),
        sheets: vec![SheetSpec {
            name: "Dummy".to_owned(),
            cells: BTreeMap::new(),
        }],
        ops: vec![Op::Open { path, filter: None }, Op::RecalculateHard],
        reads: vec![Read {
            sheet: "S1".to_owned(),
            range: "A1:A5".to_owned(),
        }],
    };
    for observed in oracle::run(&[created, loaded])?.into_observed()? {
        let values: Vec<f64> = observed.reads[0]
            .cells
            .iter()
            .map(|line| match &line[0] {
                CellValue::Number { v, .. } => Ok(*v),
                other => Err(format!("{}: {other:?}", observed.name)),
            })
            .collect::<Result<_, _>>()?;
        check(&values, &observed.name);
    }

    let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Utc,
            all: true,
        },
    )?;
    let values: Vec<f64> = (0..5)
        .map(|row| {
            let cell = workbook
                .sheet("S1")
                .and_then(|view| view.get(CellPos { row, col: 0 }))
                .map(|view| view.to_cell());
            match cell.map(|cell| cell.value) {
                Some(Value::Number(number)) => Ok(number),
                Some(Value::Bool(flag)) => Ok(f64::from(u8::from(flag))),
                other => Err(format!("A{}: {other:?}", row + 1)),
            }
        })
        .collect::<Result<_, _>>()?;
    check(&values, "engine");
    Ok(())
}
