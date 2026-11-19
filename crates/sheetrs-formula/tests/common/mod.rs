//! What the tests of the evaluator share: the workbook of the oracle and the comparison with what
//! it observed.

use std::error::Error as StdError;

use std::fs;

use sheetrs_core::{Cell, CellPos, DateSystem, NamedExpression, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

/// The moment of the calculations of the tests, as a serial date.
pub const NOW: f64 = 46_000.5;

/// The column of the formulas in the workbook of the oracle.
pub const FORMULA_COLUMN: u32 = 3;

/// The value that a line of a table of the oracle stands for.
fn observed_value(observed: &str) -> Value {
    match observed.split_once(':') {
        Some(("n", text)) => text.parse().map_or(Value::Empty, Value::Number),
        Some(("s", text)) => Value::Text(text.replace("\\n", "\n").into()),
        Some(("e", rest)) => Value::Error(sheetrs_core::ErrorKind::from_text(
            rest.split_once(':').map_or(rest, |(_, text)| text),
        )),
        _ => Value::Empty,
    }
}

/// The workbook of the oracle, with `formulas` (input and observation) in column `D`.
pub fn workbook(
    formulas: &[(&str, &str)],
    system: DateSystem,
) -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.set_date_system(system);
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
    // The data of the workbook of the oracle beyond `A1:B3`.
    for (row, cells) in sheetrs_testkit::formulas::DATA.iter().enumerate() {
        for (letter, cell) in *cells {
            let (kind, content) = cell.split_once(':').unwrap_or_default();
            let value = match kind {
                "s" => Value::Text(content.into()),
                "e" => Value::Error(sheetrs_core::ErrorKind::from_text(content)),
                "b" => Value::Bool(content == "1"),
                _ => Value::Number(content.parse()?),
            };
            let column = u32::from(letter.as_bytes()[0] - b'A');
            sheet.set(
                CellPos {
                    row: u32::try_from(row)?,
                    col: column,
                },
                &Cell {
                    value,
                    formula: None,
                    stale: false,
                },
            )?;
        }
    }
    // The formulas of the table are in column `D`, one in each row, with the value the oracle
    // calculated for them.
    for (row, (input, observed)) in formulas.iter().enumerate() {
        sheet.set(
            CellPos {
                row: u32::try_from(row)?,
                col: FORMULA_COLUMN,
            },
            &Cell {
                value: observed_value(observed),
                formula: Some(sheetrs_core::Formula::Text((*input).to_owned())),
                stale: false,
            },
        )?;
    }
    sheet.finish();
    let mut second = workbook.sheet_builder("Hoja 2");
    for (column, number) in [(0, 7.0), (1, 8.0)] {
        second.set(
            CellPos {
                row: 0,
                col: column,
            },
            &Cell {
                value: Value::Number(number),
                formula: None,
                stale: false,
            },
        )?;
    }
    second.finish();
    for name in sheetrs_testkit::formulas::EXTRA_SHEETS {
        workbook.sheet_builder(*name).finish();
    }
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

/// Calculates every input of a table of the oracle where the oracle did, in the grammar of XLSX and
/// of ODS, and lists the inputs whose value is not the observed one. `known` are skipped, so are
/// the calls of the functions in `known_calls` (`TEXT(`), the inputs that the parser does not read
/// are exactly `unread`, and `ods_differs` are not read again in ODS.
pub fn differences(
    inputs: &str,
    table: &str,
    known: &[&str],
    known_calls: &[&str],
    unread: &[&str],
    ods_differs: &[&str],
) -> Result<Vec<String>, Box<dyn StdError>> {
    differences_in(
        DateSystem::Date1900,
        inputs,
        table,
        known,
        known_calls,
        unread,
        ods_differs,
    )
}

/// [`differences`] on a workbook in a date system.
pub fn differences_in(
    system: DateSystem,
    inputs: &str,
    table: &str,
    known: &[&str],
    known_calls: &[&str],
    unread: &[&str],
    ods_differs: &[&str],
) -> Result<Vec<String>, Box<dyn StdError>> {
    let table = fs::read_to_string(table)?;
    let inputs = fs::read_to_string(inputs)?;
    let inputs: Vec<&str> = inputs.lines().filter(|l| !l.trim().is_empty()).collect();
    let observations: Vec<&str> = table
        .lines()
        .map(|line| line.rsplit('\t').next().unwrap_or_default())
        .collect();
    let pairs: Vec<(&str, &str)> = inputs
        .iter()
        .copied()
        .zip(observations.iter().copied())
        .collect();
    let workbook = workbook(&pairs, system)?;
    let names = ["N1"];
    let mut differences = Vec::new();
    let mut not_read = Vec::new();
    for (index, (input, observed)) in pairs.iter().copied().enumerate() {
        if known.contains(&input) || known_calls.iter().any(|call| input.starts_with(call)) {
            continue;
        }
        let Ok(expression) = parse(input, Dialect::Ooxml, Context { names: &names }) else {
            not_read.push(input);
            continue;
        };
        let site = Site {
            workbook: &workbook,
            sheet: 0,
            cell: CellPos {
                row: u32::try_from(index)?,
                col: FORMULA_COLUMN,
            },
            now: NOW,
        };
        let value = evaluate(&expression, &site);
        let ods = sheetrs_formula::print(&expression, Dialect::OpenFormula);
        match parse(&ods, Dialect::OpenFormula, Context { names: &names }) {
            Ok(again) if evaluate(&again, &site) == value => {}
            _ if ods_differs.contains(&input) => {}
            _ => differences.push(format!("{input:?} in ODS as {ods:?} differs")),
        }
        if !same(&value, observed) {
            differences.push(format!(
                "{input:?}: oracle {observed}, calculated {value:?}"
            ));
        }
    }
    if not_read != unread {
        differences.push(format!("not read: {not_read:?}, expected {unread:?}"));
    }
    Ok(differences)
}
