//! `MULTIPLE.OPERATIONS` (`TABLE` in XLSX): the replacement of cells through chains and pairs of cells, and the
//! errors of ranges and loops. `multiple_operations_give_the_values_of_the_oracle` in `oracle_sums.rs` is the comparison with the oracle.

use std::error::Error as StdError;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{Cell, CellPos, ErrorKind, Formula, Value, Workbook};

fn cell(value: Value, formula: Option<&str>) -> Cell {
    Cell {
        value,
        formula: formula.map(|text| Formula::Text(text.to_owned())),
        stale: formula.is_some(),
    }
}

/// Calculates the formulas `(at, text)` over the numbers `(at, number)` and gives the value of `at` for each of
/// the formulas of the last list.
fn calculate(
    numbers: &[(&str, f64)],
    formulas: &[(&str, &str)],
) -> Result<Vec<Value>, Box<dyn StdError>> {
    let position = |at: &str| -> Result<CellPos, Box<dyn StdError>> {
        let column = u32::from(at.as_bytes()[0] - b'A');
        Ok(CellPos {
            row: at[1..].parse::<u32>()? - 1,
            col: column,
        })
    };
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (at, number) in numbers {
        sheet.set(position(at)?, &cell(Value::Number(*number), None))?;
    }
    for (at, text) in formulas {
        sheet.set(position(at)?, &cell(Value::Number(0.0), Some(text)))?;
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
    formulas
        .iter()
        .map(|(at, _)| Ok(view.get(position(at)?).ok_or("no cell")?.to_cell().value))
        .collect()
}

#[test]
fn replacements_reach_through_chains_and_pairs() -> Result<(), Box<dyn StdError>> {
    let values = calculate(
        &[
            ("A1", 3.0),
            ("R1", 10.0),
            ("R2", 7.0),
            ("R3", 5.0),
            ("A3", 1.0),
            ("A4", 2.0),
        ],
        &[
            ("B1", "A1*2"),
            ("A2", "A1+1"),
            ("B2", "A2*3"),
            ("B3", "A3+A4*10"),
            ("C1", "TABLE(B1,A1,R1)"),
            ("C2", "TABLE(B2,A1,R1)"),
            ("C3", "TABLE(B3,A3,R3,A4,R2)"),
            ("D3", "TABLE(B3,A3,R3,A3,R2)"),
            ("E3", "TABLE(B3,A3,R3)"),
        ],
    )?;
    let numbers: Vec<Value> = [20.0, 33.0, 75.0, 25.0, 25.0].map(Value::Number).into();
    assert_eq!(values[4..], numbers[..]);
    Ok(())
}

#[test]
fn replacements_over_ranges_bad_arguments_and_loops_give_err_504() -> Result<(), Box<dyn StdError>>
{
    let parameter = Value::Error(ErrorKind::Other("Err:504".into()));
    let values = calculate(
        &[("A1", 3.0), ("A2", 2.0), ("R1", 10.0)],
        &[
            ("B1", "A1*2"),
            ("B2", "SUM(A2:A3)"),
            ("B3", "SUM(A1:A2)"),
            ("C1", "TABLE(B1,A1)"),
            ("C2", "TABLE(B2,A2,R1)"),
            ("C3", "TABLE(B3,R2,R1)"),
            ("C4", "TABLE(B1,A1,R1+1)"),
            ("C5", "TABLE(B1,A1,B1)"),
        ],
    )?;
    assert_eq!(values[3], parameter);
    // A range that holds the cell that is replaced, and any range that holds the first cell of the sheet (a call of
    // one pair keeps it as its second cell to replace).
    assert_eq!(values[4], parameter);
    assert_eq!(values[5], parameter);
    assert_eq!(values[6], parameter);
    assert_eq!(values[7], Value::Error(ErrorKind::Other("Err:522".into())));
    Ok(())
}
