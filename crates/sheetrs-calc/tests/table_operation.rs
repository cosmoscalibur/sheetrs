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

/// The values of the calls of `TABLE` over the replacements of a chain of cells and of pairs of cells:
/// `C1`, `C2`, `C3`, `D3` and `E3`.
fn replacements() -> Result<Vec<Value>, Box<dyn StdError>> {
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
    Ok(values[4..].to_vec())
}

#[test]
fn a_replacement_gives_the_formula_the_value_of_the_cell_that_replaces()
-> Result<(), Box<dyn StdError>> {
    assert_eq!(replacements()?[0], Value::Number(20.0));
    Ok(())
}

#[test]
fn a_replacement_reaches_the_formula_through_a_chain_of_cells() -> Result<(), Box<dyn StdError>> {
    assert_eq!(replacements()?[1], Value::Number(33.0));
    Ok(())
}

#[test]
fn two_pairs_replace_two_cells() -> Result<(), Box<dyn StdError>> {
    assert_eq!(replacements()?[2], Value::Number(75.0));
    Ok(())
}

#[test]
fn a_cell_that_two_pairs_replace_takes_the_first_replacement() -> Result<(), Box<dyn StdError>> {
    assert_eq!(replacements()?[3], Value::Number(25.0));
    Ok(())
}

#[test]
fn a_call_with_one_pair_replaces_the_cell_of_the_pair() -> Result<(), Box<dyn StdError>> {
    assert_eq!(replacements()?[4], Value::Number(25.0));
    Ok(())
}

/// The values of the calls of `TABLE` that are errors, `C1` to `C5`.
fn failing_calls() -> Result<Vec<Value>, Box<dyn StdError>> {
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
    Ok(values[3..].to_vec())
}

fn parameter_error() -> Value {
    Value::Error(ErrorKind::Other("Err:504".into()))
}

#[test]
fn a_pair_without_its_replacement_is_err_504() -> Result<(), Box<dyn StdError>> {
    assert_eq!(failing_calls()?[0], parameter_error());
    Ok(())
}

#[test]
fn a_range_that_holds_the_cell_that_is_replaced_is_err_504() -> Result<(), Box<dyn StdError>> {
    assert_eq!(failing_calls()?[1], parameter_error());
    Ok(())
}

/// Any range that holds the first cell of the sheet: a call of one pair keeps it as its second cell to replace.
#[test]
fn a_range_that_holds_the_first_cell_of_the_sheet_is_err_504() -> Result<(), Box<dyn StdError>> {
    assert_eq!(failing_calls()?[2], parameter_error());
    Ok(())
}

#[test]
fn a_replacement_that_is_not_a_cell_is_err_504() -> Result<(), Box<dyn StdError>> {
    assert_eq!(failing_calls()?[3], parameter_error());
    Ok(())
}

#[test]
fn a_replacement_by_the_formula_cell_is_a_loop_err_522() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        failing_calls()?[4],
        Value::Error(ErrorKind::Other("Err:522".into()))
    );
    Ok(())
}
